using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Threading;
using EInvoiceViewer.OutlookClassic;

internal static class OutlookCheckStatusTests {
    private static void Check(bool condition,string failure) {if(!condition) throw new Exception(failure);}
    public static int Main() {
        try {
            Check(OutlookCheckStatus.Aggregate(new byte[0])==OutlookCheckStatus.NotChecked,"no check is not valid");
            Check(OutlookCheckStatus.Aggregate(new[]{OutlookCheckStatus.Technical,OutlookCheckStatus.NotChecked})==OutlookCheckStatus.Technical,"unavailable is not valid");
            Check(OutlookCheckStatus.Aggregate(new[]{OutlookCheckStatus.Invalid,OutlookCheckStatus.Technical})==OutlookCheckStatus.Invalid,"invalid reported");
            Check(OutlookCheckStatus.Aggregate(new[]{OutlookCheckStatus.Invalid,OutlookCheckStatus.Valid})==OutlookCheckStatus.Valid,"at least one valid attachment");
            foreach(byte result in new[]{OutlookCheckStatus.Valid,OutlookCheckStatus.Invalid,OutlookCheckStatus.Technical})
                Check(OutlookCheckStatus.MailLabel(result,2).StartsWith("Mindestens",StringComparison.Ordinal) &&
                      !OutlookCheckStatus.MailLabel(result,1).StartsWith("Mindestens",StringComparison.Ordinal),
                      "multiple candidates never imply every attachment was checked");
            Check(OutlookCheckStatus.Note(OutlookCheckStatus.NotChecked)==null,"no note without result");
            Check(OutlookCheckStatus.Note(OutlookCheckStatus.Valid).StartsWith(OutlookCheckStatus.Marker+"\r\n",StringComparison.Ordinal),"identifiable prefix");
            byte[] attachment=new byte[]{1,2,3}, changedSameSize=new byte[]{1,2,4};
            string expected, different;
            using(var sample=new MemoryStream(attachment)) expected=OutlookCheckStatus.Fingerprint(sample);
            using(var sample=new MemoryStream(changedSameSize)) different=OutlookCheckStatus.Fingerprint(sample);
            Check(expected!=different,"modified attachment does not share fingerprint");
            using(var completed=new ManualResetEvent(false))
            using(var process=Process.GetCurrentProcess()) {
                string hash=null;
                byte status=0;
                using(var pipe=new OutlookStatusPipe((received,response)=>{hash=received;status=response;completed.Set();})) {
                    pipe.Expect(Int32.MaxValue);
                    OutlookCheckStatus.Publish(pipe.Token,OutlookCheckStatus.Valid,attachment);
                    Check(!completed.WaitOne(450),"wrong sender PID must not set valid");
                    pipe.Expect(process.Id);
                    OutlookCheckStatus.Publish(pipe.Token,OutlookCheckStatus.Invalid,attachment);
                    Check(completed.WaitOne(3000),"local status did not arrive");
                    Check(status==OutlookCheckStatus.Invalid && hash==expected,"same bytes and explicit outcome");
                }
            }
            Console.WriteLine("Outlook status aggregation and PID-bound pipe passed: "+(IntPtr.Size==8?"x64":"x86"));
            return 0;
        } catch(Exception error) {Console.Error.WriteLine(error);return 1;}
    }
}
