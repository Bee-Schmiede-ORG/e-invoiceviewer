using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;

internal static class BoundedPdfWorkerTests {
    [StructLayout(LayoutKind.Sequential)] private struct BasicLimits {
        public long ProcessTime,JobTime;
        public uint Flags;
        public UIntPtr MinWorking,MaxWorking;
        public uint ActiveProcesses;
        public UIntPtr Affinity;
        public uint Priority,Scheduling;
    }
    [StructLayout(LayoutKind.Sequential)] private struct IoCounters {
        public ulong ReadOperations,WriteOperations,OtherOperations,ReadBytes,WriteBytes,OtherBytes;
    }
    [StructLayout(LayoutKind.Sequential)] private struct ExtendedLimits {
        public BasicLimits Basic;
        public IoCounters Io;
        public UIntPtr ProcessMemory,JobMemory,PeakProcessMemory,PeakJobMemory;
    }
    [DllImport("kernel32.dll",SetLastError=true)] private static extern bool QueryInformationJobObject(
        IntPtr job,int category,out ExtendedLimits info,uint size,IntPtr returned);
    private static void Assert(bool condition,string message) {
        if(!condition) throw new InvalidOperationException(message);
    }
    private static int Main(string[] args) {
        if(args.Length==2 && (args[0]=="--probe" || args[0]=="--wait")) {
            ExtendedLimits limits;
            if(!QueryInformationJobObject(IntPtr.Zero,9,out limits,
                (uint)Marshal.SizeOf(typeof(ExtendedLimits)),IntPtr.Zero)) return 16;
            if((limits.Basic.Flags&0x2208)!=0x2208 || limits.Basic.ActiveProcesses!=1 ||
                limits.JobMemory.ToUInt64()!=384UL*1024*1024) return 17;
            File.WriteAllText(args[1],Process.GetCurrentProcess().Id.ToString(CultureInfo.InvariantCulture));
            if(args[0]=="--wait") Thread.Sleep(15000);
            return 0;
        }
        var viewer=Assembly.LoadFrom(args[0]);
        var method=viewer.GetType("EInvoiceViewer.OutlookClassic.BoundedPdfWorker",true)
            .GetMethod("RunProcess",BindingFlags.Static|BindingFlags.NonPublic);
        string self=Assembly.GetExecutingAssembly().Location;
        string witness=Path.Combine(Path.GetTempPath(),Guid.NewGuid().ToString("N")+".txt");
        try {
            method.Invoke(null,new object[]{self,"--probe \""+witness+"\"",5000u});
            Assert(File.Exists(witness),"Job limits were not observed from inside the worker.");
            File.Delete(witness);
            var timer=Stopwatch.StartNew();
            try {
                method.Invoke(null,new object[]{self,"--wait \""+witness+"\"",2500u});
                throw new InvalidOperationException("The delay probe did not time out.");
            } catch(TargetInvocationException ex) {
                if(!(ex.InnerException is InvalidDataException) ||
                   !ex.InnerException.Message.Contains("Zeitüberschreitung")) throw;
            }
            Assert(timer.ElapsedMilliseconds<8000,"Worker did not stop promptly.");
            Assert(File.Exists(witness),"Timeout did not exercise a running worker.");
            int pid=Int32.Parse(File.ReadAllText(witness),CultureInfo.InvariantCulture);
            try {
                using(var child=Process.GetProcessById(pid)) Assert(child.HasExited,"Child is still running.");
            } catch(ArgumentException) {} // Process has already disappeared.
            Console.WriteLine("PDF worker: configured job limits and enforced deadline passed.");
            return 0;
        } finally { File.Delete(witness); }
    }
}
