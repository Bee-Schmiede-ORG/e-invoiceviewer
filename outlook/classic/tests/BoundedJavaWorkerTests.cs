using System;
using System.IO;
using System.Reflection;
using System.Text;

internal static class BoundedJavaWorkerTests {
    private static int Main(string[] argv) {
        string work=Path.Combine(Path.GetTempPath(),"bee-java-ci-"+Guid.NewGuid().ToString("N"));
        try {
            string javaHome=Environment.GetEnvironmentVariable("JAVA_HOME_17_X64");
            if(String.IsNullOrEmpty(javaHome)) javaHome=Environment.GetEnvironmentVariable("JAVA_HOME");
            if(String.IsNullOrEmpty(javaHome)) throw new InvalidOperationException("JDK on Windows test runner missing.");
            string java=Path.Combine(javaHome,"bin","java.exe");
            Directory.CreateDirectory(work);
            string source=Path.Combine(work,"JavaPipeProbe.java");
            File.WriteAllText(source,
                "class JavaPipeProbe { public static void main(String[] args) throws Exception { "+
                "if (System.getProperty(\"beeschmiede.inherited\") != null || System.in.read() != -1) System.exit(2); "+
                "if (args.length == 1) { byte[] chunk=new byte[16384]; for (int i=0;i<70;i++) System.out.write(chunk); } "+
                "else { System.out.println(\"bounded-stdout\"); System.err.println(\"bounded-stderr\"); } }}",
                new UTF8Encoding(false));
            var app=Assembly.LoadFrom(argv[0]);
            var worker=app.GetType("EInvoiceViewer.OutlookClassic.BoundedPdfWorker",true);
            var run=worker.GetMethod("RunJava",BindingFlags.Static|BindingFlags.NonPublic);
            Environment.SetEnvironmentVariable("JAVA_TOOL_OPTIONS","-Dbeeschmiede.inherited=true");
            string flags="-Xmx96m -Dfile.encoding=UTF-8 \""+source+"\"";
            object[] input={java,flags,work,null,null};
            if((int)run.Invoke(null,input)!=0 || ((string)input[3]).Trim()!="bounded-stdout" ||
               ((string)input[4]).Trim()!="bounded-stderr")
                throw new Exception("Clean environment / output / closed stdin checks failed.");
            try {
                input=new object[]{java,flags+" overflow",work,null,null};
                run.Invoke(null,input);
                throw new Exception("Bounded runner accepted output beyond 1 MiB.");
            } catch(TargetInvocationException ex) {
                if(!(ex.InnerException is InvalidDataException)) throw;
            }
            Console.WriteLine("Bounded Windows Java passed: clean environment, closed stdin, captured streams, retained output limit.");
            return 0;
        } catch(Exception error) {Console.Error.WriteLine(error);return 1;}
        finally { if(Directory.Exists(work)) Directory.Delete(work,true); }
    }
}
