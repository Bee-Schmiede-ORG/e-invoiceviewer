using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Pipes;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;

namespace EInvoiceViewer.OutlookClassic {
    internal static partial class BoundedPdfWorker {
        private const uint JavaDeadline=35000;
        private const int JavaOutputLimit=1024*1024;
        private const uint ExtendedStartup=0x00080000,UnicodeEnvironment=0x00000400,UseStdHandles=0x00000100;
        private const int HandleList=0x00020002;

        // Only a fixed, locally configured Java executable. A Job bounds resources;
        // it does not claim privilege or operating-system network isolation.
        internal static int RunJava(string java,string arguments,string workingDirectory,out string stdout,out string stderr) {
            stdout=stderr=null;
            string cwd=RequireLocalPath(workingDirectory);
            java=RequireLocalPath(java);
            if(!String.Equals(Path.GetFileName(java),"java.exe",StringComparison.OrdinalIgnoreCase) || !File.Exists(java) || !Directory.Exists(cwd))
                throw new InvalidDataException("Der lokale Java-Prüfprozess ist nicht verfügbar.");

            // Do not inherit JAVA_TOOL_OPTIONS, JDK_JAVA_OPTIONS, _JAVA_OPTIONS, CLASSPATH,
            // proxy settings, PATH or handles unrelated to these three explicit pipes.
            var clean=new SortedDictionary<string,string>(StringComparer.OrdinalIgnoreCase);
            foreach(string k in new[]{"SystemRoot","windir"}) {
                string v=Environment.GetEnvironmentVariable(k);
                if(!String.IsNullOrEmpty(v)) clean[k]=v;
            }
            clean["TEMP"]=cwd; clean["TMP"]=cwd;
            var env=new StringBuilder();
            foreach(var pair in clean) env.Append(pair.Key).Append('=').Append(pair.Value).Append('\0');
            env.Append('\0');

            using(var output=new AnonymousPipeServerStream(PipeDirection.In,HandleInheritability.Inheritable))
            using(var errors=new AnonymousPipeServerStream(PipeDirection.In,HandleInheritability.Inheritable))
            using(var input=new AnonymousPipeServerStream(PipeDirection.Out,HandleInheritability.Inheritable)) {
                IntPtr job=IntPtr.Zero,envPtr=IntPtr.Zero,attributes=IntPtr.Zero,handles=IntPtr.Zero;
                ProcessInformation process=new ProcessInformation();
                bool initialized=false,exited=false;
                try {
                    job=CreateJobObject(IntPtr.Zero,null);
                    if(job==IntPtr.Zero) throw NativeFailure();
                    var limits=new ExtendedLimits();
                    limits.Basic.LimitFlags=JobKillOnClose|JobMemory|JobActiveProcess;
                    limits.Basic.ActiveProcessLimit=1;
                    limits.JobMemoryLimit=new UIntPtr(512u*1024u*1024u);
                    if(!SetInformationJobObject(job,JobExtendedLimits,ref limits,(uint)Marshal.SizeOf(typeof(ExtendedLimits)))) throw NativeFailure();

                    IntPtr attrSize=IntPtr.Zero;
                    InitAttributes(IntPtr.Zero,1,0,ref attrSize);
                    if(attrSize==IntPtr.Zero) throw NativeFailure();
                    attributes=Marshal.AllocHGlobal(attrSize);
                    if(!InitAttributes(attributes,1,0,ref attrSize)) throw NativeFailure();
                    initialized=true;
                    handles=Marshal.AllocHGlobal(3*IntPtr.Size);
                    IntPtr inHandle=input.ClientSafePipeHandle.DangerousGetHandle();
                    IntPtr outHandle=output.ClientSafePipeHandle.DangerousGetHandle();
                    IntPtr errHandle=errors.ClientSafePipeHandle.DangerousGetHandle();
                    Marshal.WriteIntPtr(handles,0,inHandle);
                    Marshal.WriteIntPtr(handles,IntPtr.Size,outHandle);
                    Marshal.WriteIntPtr(handles,2*IntPtr.Size,errHandle);
                    if(!UpdateAttribute(attributes,0,new IntPtr(HandleList),handles,new IntPtr(3*IntPtr.Size),IntPtr.Zero,IntPtr.Zero))
                        throw NativeFailure();
                    envPtr=Marshal.StringToHGlobalUni(env.ToString());
                    var startup=new ExtendedStartupInfo {Attributes=attributes};
                    startup.Basic.Size=(uint)Marshal.SizeOf(typeof(ExtendedStartupInfo));
                    startup.Basic.Flags=UseStdHandles;
                    startup.Basic.StdInput=inHandle; startup.Basic.StdOutput=outHandle; startup.Basic.StdError=errHandle;
                    if(!CreateProcessExtended(java,new StringBuilder(Quote(java)+" "+arguments),IntPtr.Zero,IntPtr.Zero,true,
                        CreateSuspended|CreateNoWindow|ExtendedStartup|UnicodeEnvironment,envPtr,cwd,ref startup,out process))
                        throw NativeFailure();

                    output.DisposeLocalCopyOfClientHandle();
                    errors.DisposeLocalCopyOfClientHandle();
                    input.DisposeLocalCopyOfClientHandle();
                    input.Dispose(); // EOF on child stdin; no prompts or host input.
                    Task<string> outTask=Task.Run(()=>ReadJavaOutput(output));
                    Task<string> errTask=Task.Run(()=>ReadJavaOutput(errors));
                    if(!AssignProcessToJobObject(job,process.Process) || ResumeThread(process.Thread)==UInt32.MaxValue)
                        throw NativeFailure();

                    var clock=Stopwatch.StartNew();
                    while(true) {
                        if(outTask.IsFaulted || errTask.IsFaulted)
                            throw new InvalidDataException("Ausgabe des lokalen Hybridprüfers wurde begrenzt.");
                        if(clock.ElapsedMilliseconds>=JavaDeadline)
                            throw new InvalidDataException("Zeitlimit für die lokale Hybridprüfung überschritten.");
                        uint result=WaitForSingleObject(process.Process,50);
                        if(result==0) break;
                        if(result!=WaitTimeout) throw NativeFailure();
                    }
                    exited=true;
                    int remaining=(int)Math.Max(0,JavaDeadline-clock.ElapsedMilliseconds);
                    try {
                        if(!Task.WaitAll(new Task[]{outTask,errTask},remaining))
                            throw new InvalidDataException("Die Ausgabe des Hybridprüfers ist unvollständig.");
                    } catch(AggregateException) {throw new InvalidDataException("Die Ausgabe des Hybridprüfers ist ungültig oder zu groß.");}
                    uint code;
                    if(!GetExitCodeProcess(process.Process,out code)) throw NativeFailure();
                    stdout=outTask.Result;stderr=errTask.Result;
                    return unchecked((int)code);
                } finally {
                    if(process.Process!=IntPtr.Zero && !exited) {
                        TerminateProcess(process.Process,1);
                        if(job!=IntPtr.Zero) {CloseHandle(job);job=IntPtr.Zero;}
                        WaitForSingleObject(process.Process,3000);
                    }
                    if(process.Thread!=IntPtr.Zero) CloseHandle(process.Thread);
                    if(process.Process!=IntPtr.Zero) CloseHandle(process.Process);
                    if(job!=IntPtr.Zero) CloseHandle(job);
                    if(initialized) DeleteAttributes(attributes);
                    if(attributes!=IntPtr.Zero) Marshal.FreeHGlobal(attributes);
                    if(handles!=IntPtr.Zero) Marshal.FreeHGlobal(handles);
                    if(envPtr!=IntPtr.Zero) Marshal.FreeHGlobal(envPtr);
                }
            }
        }

        private static string ReadJavaOutput(Stream pipe) {
            using(var output=new MemoryStream()) {
                var chunk=new byte[4096];
                int n;
                while((n=pipe.Read(chunk,0,chunk.Length))!=0) {
                    if(output.Length+n>JavaOutputLimit) throw new InvalidDataException("Die Ausgabe des Hybridprüfers ist zu groß.");
                    output.Write(chunk,0,n);
                }
                return new UTF8Encoding(false,true).GetString(output.ToArray());
            }
        }
        private static string RequireLocalPath(string path) {
            if(String.IsNullOrWhiteSpace(path) || !Path.IsPathRooted(path) || path.StartsWith(@"\\",StringComparison.Ordinal))
                throw new InvalidDataException("Der Hybridprüfer benötigt lokale Dateipfade.");
            string full=Path.GetFullPath(path);
            if(new DriveInfo(Path.GetPathRoot(full)).DriveType!=DriveType.Fixed)
                throw new InvalidDataException("Der Hybridprüfer benötigt ein lokales Laufwerk.");
            return full;
        }

        [StructLayout(LayoutKind.Sequential)] private struct ExtendedStartupInfo {
            public StartupInfo Basic;
            public IntPtr Attributes;
        }
        [DllImport("kernel32.dll",EntryPoint="InitializeProcThreadAttributeList",SetLastError=true)]
        private static extern bool InitAttributes(IntPtr list,int count,int flags,ref IntPtr size);
        [DllImport("kernel32.dll",EntryPoint="UpdateProcThreadAttribute",SetLastError=true)]
        private static extern bool UpdateAttribute(IntPtr list,uint flags,IntPtr attribute,IntPtr value,IntPtr valueSize,IntPtr previous,IntPtr returnSize);
        [DllImport("kernel32.dll",EntryPoint="DeleteProcThreadAttributeList")]
        private static extern void DeleteAttributes(IntPtr list);
        [DllImport("kernel32.dll",EntryPoint="CreateProcessW",CharSet=CharSet.Unicode,SetLastError=true)]
        private static extern bool CreateProcessExtended(string app,StringBuilder cmd,IntPtr procAttr,IntPtr threadAttr,
            bool inherit,uint flags,IntPtr environment,string cwd,ref ExtendedStartupInfo startup,out ProcessInformation process);
    }
}
