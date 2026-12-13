using System;
using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace EInvoiceViewer.OutlookClassic {
    // Resource containment only: this is not a privilege or network sandbox.
    internal static partial class BoundedPdfWorker {
        private const int PdfLimit=20*1024*1024;
        private const int XmlLimit=2*1024*1024;
        private const int TextLimit=128*1024;
        internal const string Failed="Die PDF-Verarbeitung wurde abgebrochen (Dateifehler oder Ressourcenlimit).";
        private const string Unavailable="Die geschützte PDF-Verarbeitung ist auf diesem PC nicht verfügbar.";
        private const string Timeout="Die PDF-Verarbeitung wurde wegen Zeitüberschreitung abgebrochen.";
        internal const string NoXml="Normales PDF oder kein unterstütztes eingebettetes Rechnungs-XML gefunden.";
        private const uint WaitTimeout=258;
        private const uint CreateSuspended=0x4, CreateNoWindow=0x08000000;
        private const uint JobKillOnClose=0x2000, JobMemory=0x200, JobActiveProcess=0x8;
        private const int JobExtendedLimits=9;

        internal static byte[] ExtractXml(byte[] bytes) { return Request(bytes,"--pdf-extract-xml",XmlLimit); }
        internal static string ReadVisibleText(byte[] bytes) { return Encoding.UTF8.GetString(Request(bytes,"--pdf-read-text",TextLimit)); }
        private static byte[] Request(byte[] bytes,string command,int outputLimit) {
            if(bytes==null || bytes.Length<8 || bytes.Length>PdfLimit || Encoding.ASCII.GetString(bytes,0,5)!="%PDF-")
                throw new InvalidDataException("Beschädigtes, unbekanntes oder zu großes PDF.");
            string folder=Path.Combine(Path.GetTempPath(),"beeschmiede-pdf-"+Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(folder);
            try {
                string input=Path.Combine(folder,"input.pdf"), output=Path.Combine(folder,"result");
                File.WriteAllBytes(input,bytes);
                Run(command+" "+Quote(input)+" "+Quote(output));
                var info=new FileInfo(output);
                if(!info.Exists || info.Length>outputLimit) throw new InvalidDataException(Failed);
                return File.ReadAllBytes(output);
            } finally {
                try { Directory.Delete(folder,true); } catch(IOException) {} catch(UnauthorizedAccessException) {}
            }
        }

        internal static bool TryRun(string[] args,out int code) {
            code=1;
            if(args.Length==0 || (args[0]!="--pdf-extract-xml" && args[0]!="--pdf-read-text")) return false;
            if(args.Length!=3) return true;
            try {
                var info=new FileInfo(args[1]);
                if(!info.Exists || info.Length<8 || info.Length>PdfLimit) return true;
                var bytes=File.ReadAllBytes(args[1]);
                if(args[0]=="--pdf-extract-xml") {
                    byte[] xml=HybridInvoice.Extract(bytes);
                    using(var output=new FileStream(args[2],FileMode.CreateNew,FileAccess.Write,FileShare.None))
                        output.Write(xml,0,xml.Length);
                } else {
                    string value=HybridCompare.ReadVisibleTextCore(bytes);
                    using(var output=new StreamWriter(new FileStream(args[2],FileMode.CreateNew,FileAccess.Write,FileShare.None),new UTF8Encoding(false)))
                        output.Write(value);
                }
                code=0;
            } catch(InvalidDataException ex) {
                if(ex.Message==NoXml) code=3;
                else if(ex.Message=="Das PDF enthält mehrere mögliche Rechnungs-XMLs.") code=4;
                else if(ex.Message=="Das eingebettete Rechnungs-XML ist leer oder zu groß.") code=5;
                else if(ex.Message=="Zu viele eingebettete PDF-Dateien.") code=6;
            } catch(Exception) {}
            return true;
        }

        internal static string Quote(string path) {
            if(String.IsNullOrEmpty(path) || path.IndexOf('"')>=0 || path.EndsWith(@"\",StringComparison.Ordinal))
                throw new InvalidDataException("Ungültiger lokaler Dateipfad.");
            return "\""+path+"\"";
        }

        internal static void Run(string arguments) {
            RunProcess(typeof(BoundedPdfWorker).Assembly.Location,arguments,15000);
        }

        internal static void RunProcess(string exe,string arguments,uint timeoutMs) {
            var job=CreateJobObject(IntPtr.Zero,null);
            if(job==IntPtr.Zero) throw NativeFailure();
            ProcessInformation process=new ProcessInformation();
            bool exited=false;
            try {
                var limits=new ExtendedLimits();
                limits.Basic.LimitFlags=JobKillOnClose|JobMemory|JobActiveProcess;
                limits.Basic.ActiveProcessLimit=1;
                limits.JobMemoryLimit=new UIntPtr(384u*1024u*1024u);
                if(!SetInformationJobObject(job,JobExtendedLimits,ref limits,(uint)Marshal.SizeOf(typeof(ExtendedLimits))))
                    throw NativeFailure();
                var start=new StartupInfo {Size=(uint)Marshal.SizeOf(typeof(StartupInfo))};
                if(!CreateProcess(exe,new StringBuilder(Quote(exe)+" "+arguments),IntPtr.Zero,IntPtr.Zero,false,
                    CreateSuspended|CreateNoWindow,IntPtr.Zero,Path.GetDirectoryName(exe),ref start,out process))
                    throw NativeFailure();
                // Assign before running any code; do not fall back without containment.
                if(!AssignProcessToJobObject(job,process.Process) || ResumeThread(process.Thread)==UInt32.MaxValue)
                    throw NativeFailure();
                uint wait=WaitForSingleObject(process.Process,timeoutMs);
                if(wait==WaitTimeout) throw new InvalidDataException(Timeout);
                if(wait!=0) throw NativeFailure();
                exited=true;
                uint code;
                if(!GetExitCodeProcess(process.Process,out code)) throw NativeFailure();
                switch(code) {
                    case 0: return;
                    case 3: throw new InvalidDataException(NoXml);
                    case 4: throw new InvalidDataException("Das PDF enthält mehrere mögliche Rechnungs-XMLs.");
                    case 5: throw new InvalidDataException("Das eingebettete Rechnungs-XML ist leer oder zu groß.");
                    case 6: throw new InvalidDataException("Zu viele eingebettete PDF-Dateien.");
                    default: throw new InvalidDataException(Failed);
                }
            } finally {
                if(process.Process!=IntPtr.Zero && !exited) {
                    TerminateProcess(process.Process,1);
                    CloseHandle(job); // Kill-on-close also covers failed waits.
                    job=IntPtr.Zero;
                    WaitForSingleObject(process.Process,3000);
                }
                if(process.Thread!=IntPtr.Zero) CloseHandle(process.Thread);
                if(process.Process!=IntPtr.Zero) CloseHandle(process.Process);
                if(job!=IntPtr.Zero) CloseHandle(job);
            }
        }

        private static InvalidDataException NativeFailure() {
            return new InvalidDataException(Unavailable,new Win32Exception(Marshal.GetLastWin32Error()));
        }
        [StructLayout(LayoutKind.Sequential)] private struct BasicLimits {
            public long PerProcessUserTimeLimit,PerJobUserTimeLimit;
            public uint LimitFlags;
            public UIntPtr MinimumWorkingSetSize,MaximumWorkingSetSize;
            public uint ActiveProcessLimit;
            public UIntPtr Affinity;
            public uint PriorityClass,SchedulingClass;
        }
        [StructLayout(LayoutKind.Sequential)] private struct IoCounters {
            public ulong ReadOperations,WriteOperations,OtherOperations,ReadBytes,WriteBytes,OtherBytes;
        }
        [StructLayout(LayoutKind.Sequential)] private struct ExtendedLimits {
            public BasicLimits Basic;
            public IoCounters Io;
            public UIntPtr ProcessMemoryLimit,JobMemoryLimit,PeakProcessMemoryUsed,PeakJobMemoryUsed;
        }
        [StructLayout(LayoutKind.Sequential,CharSet=CharSet.Unicode)] private struct StartupInfo {
            public uint Size;
            public string Reserved,Desktop,Title;
            public uint X,Y,XSize,YSize,XCountChars,YCountChars,FillAttribute,Flags;
            public ushort ShowWindow,ReservedSize;
            public IntPtr ReservedBytes,StdInput,StdOutput,StdError;
        }
        [StructLayout(LayoutKind.Sequential)] private struct ProcessInformation {
            public IntPtr Process,Thread;
            public uint ProcessId,ThreadId;
        }
        [DllImport("kernel32.dll",CharSet=CharSet.Unicode,SetLastError=true)]
        private static extern IntPtr CreateJobObject(IntPtr attributes,string name);
        [DllImport("kernel32.dll",SetLastError=true)]
        private static extern bool SetInformationJobObject(IntPtr job,int category,ref ExtendedLimits limits,uint size);
        [DllImport("kernel32.dll",CharSet=CharSet.Unicode,SetLastError=true)]
        private static extern bool CreateProcess(string app,StringBuilder cmd,IntPtr procAttr,IntPtr threadAttr,
            bool inherit,uint flags,IntPtr env,string cwd,ref StartupInfo startup,out ProcessInformation process);
        [DllImport("kernel32.dll",SetLastError=true)] private static extern bool AssignProcessToJobObject(IntPtr job,IntPtr process);
        [DllImport("kernel32.dll",SetLastError=true)] private static extern uint ResumeThread(IntPtr thread);
        [DllImport("kernel32.dll",SetLastError=true)] private static extern uint WaitForSingleObject(IntPtr handle,uint milliseconds);
        [DllImport("kernel32.dll",SetLastError=true)] private static extern bool GetExitCodeProcess(IntPtr process,out uint code);
        [DllImport("kernel32.dll",SetLastError=true)] private static extern bool TerminateProcess(IntPtr process,uint code);
        [DllImport("kernel32.dll")] private static extern bool CloseHandle(IntPtr handle);
    }
}
