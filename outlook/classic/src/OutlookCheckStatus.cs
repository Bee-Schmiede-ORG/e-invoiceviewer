using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Pipes;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Security.Cryptography;
using System.Security.Principal;
using System.Threading;
using System.Threading.Tasks;

namespace EInvoiceViewer.OutlookClassic {
    // Shared only by the Outlook bridge and the standalone viewer. No mail body,
    // address, filename or report details leave the viewer through this channel.
    internal static class OutlookCheckStatus {
        internal const byte Valid=1, Invalid=2, Technical=3, NotChecked=4, Restricted=5;
        // Installed older versions also use this exact duplicate guard for historical notes.
        internal const string Marker="[BEE-SCHMIEDE E-Rechnungsprüfvermerk]";
        internal static string PipeName(Guid id) {return "BeeSchmiede.Outlook.Check."+id.ToString("N");}
        internal static string Fingerprint(Stream input) {
            using(var sha=SHA256.Create()) return Convert.ToBase64String(sha.ComputeHash(input));
        }
        internal static string Label(byte status) {
            switch(status) {
                case Valid: return "E-Rechnung: gültig nach geprüftem Profil";
                case Restricted: return "Anhang: eingeschränktes Profil erfüllt (kein EN-16931-Vollprofil)";
                case Invalid: return "E-Rechnung: ungültig";
                case Technical: return "E-Rechnung: technisch nicht prüfbar";
                default: return "E-Rechnung: noch nicht geprüft";
            }
        }
        internal static string MailLabel(byte status,int candidateCount) {
            if(candidateCount>1) {
                switch(status) {
                    case Valid: return "Mindestens eine E-Rechnung formal gültig";
                    case Restricted: return "Mindestens ein Anhang erfüllt ein eingeschränktes Profil";
                    case Invalid: return "Mindestens ein Rechnungsanhang ungültig";
                    case Technical: return "Mindestens ein Rechnungsanhang technisch nicht prüfbar";
                }
            }
            return Label(status);
        }
        internal static string Note(byte status) {
            if(status!=Valid && status!=Invalid && status!=Technical && status!=Restricted) return null;
            return Marker+"\r\n"+ProductInfo.Title+" · Anhang: "+Label(status)+
                ". Formale Prüfung; keine Aussage zu Echtheit, Zahlung oder rechtlicher Freigabe.\r\n\r\n";
        }
        internal static byte Aggregate(IEnumerable<byte> results) {
            bool invalid=false, technical=false, restricted=false;
            foreach(byte result in results) {
                if(result==Valid) return Valid;
                invalid|=result==Invalid;
                technical|=result==Technical;
                restricted|=result==Restricted;
            }
            return invalid ? Invalid : restricted ? Restricted : technical ? Technical : NotChecked;
        }
        internal static void Publish(Guid? token, byte status, byte[] original) {
            if(!token.HasValue || original==null) return;
            try {
                using(var data=new MemoryStream(original,false))
                using(var pipe=new NamedPipeClientStream(".",PipeName(token.Value),PipeDirection.InOut,PipeOptions.Asynchronous)) {
                    byte[] fingerprint=Convert.FromBase64String(Fingerprint(data));
                    pipe.Connect(200);
                    pipe.WriteByte(status);
                    pipe.Write(fingerprint,0,fingerprint.Length);
                    // Hold our client handle open until the server has queried its PID
                    // and accepted the bounded result. Even if Outlook exits, never
                    // wait on this local optional UI bridge indefinitely.
                    byte[] reply=new byte[1];
                    var receipt=pipe.ReadAsync(reply,0,reply.Length);
                    if(!receipt.Wait(450) || receipt.Result!=1 || reply[0]!=1)
                        Diagnostics.Write("Outlook status acknowledgement unavailable");
                }
            } catch(Exception error) {Diagnostics.Write("Outlook status unavailable",error);}
        }
    }

    internal sealed class OutlookStatusPipe : IDisposable {
        [DllImport("kernel32.dll",SetLastError=true)]
        private static extern bool GetNamedPipeClientProcessId(Microsoft.Win32.SafeHandles.SafePipeHandle pipe,out uint id);
        private readonly NamedPipeServerStream pipe;
        private int processId;
        private int disposed;
        internal Guid Token {get; private set;}
        internal OutlookStatusPipe(Action<string,byte> received) {
            Token=Guid.NewGuid();
            var security=new PipeSecurity();
            using(var identity=WindowsIdentity.GetCurrent()) {
                security.SetAccessRuleProtection(true,false);
                security.AddAccessRule(new PipeAccessRule(identity.User,PipeAccessRights.FullControl,AccessControlType.Allow));
            }
            pipe=new NamedPipeServerStream(OutlookCheckStatus.PipeName(Token),PipeDirection.InOut,1,
                PipeTransmissionMode.Byte,PipeOptions.Asynchronous,128,128,security);
            Task.Run(()=>Read(received));
        }
        internal void Expect(int id) {Volatile.Write(ref processId,id);}
        private void Read(Action<string,byte> received) {
            try {
                var response=new byte[33];
                while(Volatile.Read(ref disposed)==0) {
                    pipe.WaitForConnection();
                    try {
                        uint client;
                        int expected=Volatile.Read(ref processId);
                        if(expected==0 || !GetNamedPipeClientProcessId(pipe.SafePipeHandle,out client) || client!=(uint)expected) continue;
                        for(int offset=0;offset<response.Length;) {
                            int count=pipe.Read(response,offset,response.Length-offset);
                            if(count==0) break;
                            offset+=count;
                            if(offset==response.Length && response[0]>=1 && response[0]<=OutlookCheckStatus.Restricted) {
                                received(Convert.ToBase64String(response,1,32),response[0]);
                                try {pipe.WriteByte(1);} catch(IOException) {}
                            }
                        }
                    } finally {pipe.Disconnect();}
                }
            } catch(ObjectDisposedException) {}
              catch(IOException error) {Diagnostics.Write("Outlook status pipe closed",error);}
              catch(InvalidOperationException error) {Diagnostics.Write("Outlook status pipe unavailable",error);}
        }
        public void Dispose() {
            if(Interlocked.Exchange(ref disposed,1)==0) pipe.Dispose();
        }
    }
}
