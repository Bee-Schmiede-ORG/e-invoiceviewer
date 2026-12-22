using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace EInvoiceViewer.OutlookClassic {
    internal static class ValidationReportExport {
        internal const string ReportPdfSuffix="_Pruefbericht.pdf";
        internal const string VisualizationPdfSuffix="_Datenvisualisierung.pdf";
        internal const string EmbeddedXmlSuffix="_ZUGFeRD.xml";
        private const int DefaultMaxBaseLength=100;
        private const int MaxWindowsPathLength=245;

        private static readonly System.Text.RegularExpressions.Regex ReservedDevicePattern=
            new System.Text.RegularExpressions.Regex(@"^(CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³]|CONIN\$|CONOUT\$)(?:\.|$)",
                System.Text.RegularExpressions.RegexOptions.IgnoreCase|System.Text.RegularExpressions.RegexOptions.CultureInvariant);

        internal static string OriginalExtension(string invoiceName,bool isHybrid) {
            if(isHybrid || (!String.IsNullOrEmpty(invoiceName) && invoiceName.EndsWith(".pdf",StringComparison.OrdinalIgnoreCase)))
                return ".pdf";
            if(!String.IsNullOrEmpty(invoiceName) && invoiceName.EndsWith(".p7m",StringComparison.OrdinalIgnoreCase))
                return ".p7m";
            return ".xml";
        }

        internal static string BuildBaseFileName(string[] metadata,string fallbackName,int maxLength=DefaultMaxBaseLength) {
            return BuildBaseFileNameForPattern(metadata,fallbackName,0,maxLength);
        }

        internal static string BuildBaseFileNameForPattern(string[] metadata,string fallbackName,int pattern,int maxLength=DefaultMaxBaseLength) {
            if(maxLength<8) maxLength=8;
            var parts=new List<string>(3);
            if(pattern!=2) {
                string seller=metadata!=null && metadata.Length>0 ? SanitizeSegment(metadata[0]) : "";
                string number=metadata!=null && metadata.Length>1 ? SanitizeSegment(metadata[1]) : "";
                string date=metadata!=null && metadata.Length>2 ? FormatDateSegment(metadata[2]) : "";
                if(pattern==0 && date.Length>0) parts.Add(date);
                if(seller.Length>0) parts.Add(seller);
                if(number.Length>0) parts.Add(number);
            }

            string stem=parts.Count>0 ? String.Join("_",parts.ToArray()) : SanitizeFallback(fallbackName);
            if(stem.Length==0) stem="Rechnung";
            return ClampAndProtect(stem,maxLength);
        }

        internal static void BuildTargetPaths(string folder,string baseName,string originalExtension,out string originalPath,out string reportPath) {
            if(String.IsNullOrWhiteSpace(folder))
                throw new ArgumentException("Zielordner fehlt.",nameof(folder));
            if(String.IsNullOrWhiteSpace(baseName)) baseName="Rechnung";
            if(String.IsNullOrWhiteSpace(originalExtension)) originalExtension=".xml";

            string ext=originalExtension.StartsWith(".",StringComparison.Ordinal) ? originalExtension : "."+originalExtension;
            int longerSuffix=Math.Max(ext.Length,ReportPdfSuffix.Length);
            int maxBaseForFolder=MaxWindowsPathLength-folder.TrimEnd(Path.DirectorySeparatorChar,Path.AltDirectorySeparatorChar).Length-1-longerSuffix;
            if(maxBaseForFolder<8)
                throw new PathTooLongException("Der gewählte Zielordnerpfad ist für die Dateinamen zu lang.");

            string safeBase=ClampAndProtect(baseName,Math.Min(DefaultMaxBaseLength,maxBaseForFolder));
            originalPath=Path.Combine(folder,safeBase+ext);
            reportPath=Path.Combine(folder,safeBase+ReportPdfSuffix);
        }

        internal static void AvailableTargetPaths(string folder,string baseName,string originalExtension,out string originalPath,out string reportPath) {
            BuildTargetPaths(folder,baseName,originalExtension,out originalPath,out reportPath);
            if(!PathOccupied(originalPath) && !PathOccupied(reportPath)) return;

            string ext=String.IsNullOrWhiteSpace(originalExtension) ? ".xml" :
                (originalExtension.StartsWith(".",StringComparison.Ordinal) ? originalExtension : "."+originalExtension);
            int longerSuffix=Math.Max(ext.Length,ReportPdfSuffix.Length);
            int maxBaseForFolder=Math.Min(DefaultMaxBaseLength,
                MaxWindowsPathLength-folder.TrimEnd(Path.DirectorySeparatorChar,Path.AltDirectorySeparatorChar).Length-1-longerSuffix);
            string safeBase=ClampAndProtect(String.IsNullOrWhiteSpace(baseName)?"Rechnung":baseName,maxBaseForFolder);
            for(int i=2;i<=1000;i++) {
                string suffix=" ("+i.ToString(CultureInfo.InvariantCulture)+")";
                int stemLimit=maxBaseForFolder-suffix.Length;
                if(stemLimit<1) break;
                string stem=ClampAndProtect(safeBase,stemLimit);
                string candidateOriginal=Path.Combine(folder,stem+suffix+ext);
                string candidateReport=Path.Combine(folder,stem+suffix+ReportPdfSuffix);
                if(!PathOccupied(candidateOriginal) && !PathOccupied(candidateReport)) {
                    originalPath=candidateOriginal;
                    reportPath=candidateReport;
                    return;
                }
            }
            string fallbackSuffix="-"+Guid.NewGuid().ToString("N").Substring(0,8);
            int fallbackLimit=Math.Max(1,maxBaseForFolder-fallbackSuffix.Length);
            string fallbackStem=ClampAndProtect(safeBase,fallbackLimit);
            originalPath=Path.Combine(folder,fallbackStem+fallbackSuffix+ext);
            reportPath=Path.Combine(folder,fallbackStem+fallbackSuffix+ReportPdfSuffix);
        }

        internal static void AvailableBundlePaths(string folder,string baseName,string originalExtension,
            bool includeReportPdf,bool includeVisualizationPdf,bool includeEmbeddedXml,
            out string originalPath,out string reportPath,out string visualizationPath,out string embeddedXmlPath) {
            if(String.IsNullOrWhiteSpace(folder))
                throw new ArgumentException("Zielordner fehlt.",nameof(folder));
            if(String.IsNullOrWhiteSpace(baseName)) baseName="Rechnung";
            if(String.IsNullOrWhiteSpace(originalExtension)) originalExtension=".xml";

            string ext=originalExtension.StartsWith(".",StringComparison.Ordinal) ? originalExtension : "."+originalExtension;
            int longerSuffix=ext.Length;
            if(includeReportPdf && ReportPdfSuffix.Length>longerSuffix) longerSuffix=ReportPdfSuffix.Length;
            if(includeVisualizationPdf && VisualizationPdfSuffix.Length>longerSuffix) longerSuffix=VisualizationPdfSuffix.Length;
            if(includeEmbeddedXml && EmbeddedXmlSuffix.Length>longerSuffix) longerSuffix=EmbeddedXmlSuffix.Length;

            int maxBaseForFolder=MaxWindowsPathLength-folder.TrimEnd(Path.DirectorySeparatorChar,Path.AltDirectorySeparatorChar).Length-1-longerSuffix;
            if(maxBaseForFolder<8)
                throw new PathTooLongException("Der gewählte Zielordnerpfad ist für die Dateinamen zu lang.");

            int stemCap=Math.Min(DefaultMaxBaseLength,maxBaseForFolder);
            string safeBase=ClampAndProtect(baseName,stemCap);
            originalPath=Path.Combine(folder,safeBase+ext);
            reportPath=includeReportPdf ? Path.Combine(folder,safeBase+ReportPdfSuffix) : null;
            visualizationPath=includeVisualizationPdf ? Path.Combine(folder,safeBase+VisualizationPdfSuffix) : null;
            embeddedXmlPath=includeEmbeddedXml ? Path.Combine(folder,safeBase+EmbeddedXmlSuffix) : null;

            if(!AnyPathOccupied(originalPath,reportPath,visualizationPath,embeddedXmlPath)) return;

            for(int i=2;i<=1000;i++) {
                string suffix=" ("+i.ToString(CultureInfo.InvariantCulture)+")";
                int stemLimit=stemCap-suffix.Length;
                if(stemLimit<1) break;
                string stem=ClampAndProtect(safeBase,stemLimit)+suffix;
                string candOriginal=Path.Combine(folder,stem+ext);
                string candReport=includeReportPdf ? Path.Combine(folder,stem+ReportPdfSuffix) : null;
                string candViz=includeVisualizationPdf ? Path.Combine(folder,stem+VisualizationPdfSuffix) : null;
                string candXml=includeEmbeddedXml ? Path.Combine(folder,stem+EmbeddedXmlSuffix) : null;
                if(!AnyPathOccupied(candOriginal,candReport,candViz,candXml)) {
                    originalPath=candOriginal;
                    reportPath=candReport;
                    visualizationPath=candViz;
                    embeddedXmlPath=candXml;
                    return;
                }
            }
            string fallbackSuffix="-"+Guid.NewGuid().ToString("N").Substring(0,8);
            int fallbackLimit=Math.Max(1,stemCap-fallbackSuffix.Length);
            string fallbackStem=ClampAndProtect(safeBase,fallbackLimit)+fallbackSuffix;
            originalPath=Path.Combine(folder,fallbackStem+ext);
            reportPath=includeReportPdf ? Path.Combine(folder,fallbackStem+ReportPdfSuffix) : null;
            visualizationPath=includeVisualizationPdf ? Path.Combine(folder,fallbackStem+VisualizationPdfSuffix) : null;
            embeddedXmlPath=includeEmbeddedXml ? Path.Combine(folder,fallbackStem+EmbeddedXmlSuffix) : null;
        }

        private static bool AnyPathOccupied(string p1,string p2,string p3,string p4) {
            return (p1!=null && PathOccupied(p1)) ||
                (p2!=null && PathOccupied(p2)) ||
                (p3!=null && PathOccupied(p3)) ||
                (p4!=null && PathOccupied(p4));
        }

        private static bool PathOccupied(string path) {
            return File.Exists(path) || Directory.Exists(path);
        }

        internal static void SavePair(string originalPath,string reportPath,byte[] originalBytes,Action<string> writeReportPdf) {
            if(originalBytes==null || originalBytes.Length==0)
                throw new InvalidOperationException("Originaldaten der Rechnung sind nicht vorhanden.");
            if(writeReportPdf==null)
                throw new ArgumentNullException(nameof(writeReportPdf));
            if(File.Exists(originalPath) || File.Exists(reportPath))
                throw new IOException("Mindestens eine Zieldatei existiert bereits.");

            string folder=Path.GetDirectoryName(Path.GetFullPath(originalPath));
            if(!String.Equals(folder,Path.GetDirectoryName(Path.GetFullPath(reportPath)),StringComparison.OrdinalIgnoreCase))
                throw new IOException("Original und Bericht benötigen denselben Zielordner.");
            string stage=CreateStage(folder);
            string stagedOriginal=Path.Combine(stage,"original");
            string stagedReport=Path.Combine(stage,"bericht.pdf");
            try {
                using(var stream=new FileStream(stagedOriginal,FileMode.CreateNew,FileAccess.Write,FileShare.None))
                    stream.Write(originalBytes,0,originalBytes.Length);
                writeReportPdf(stagedReport);
                if(!File.Exists(stagedReport) || new FileInfo(stagedReport).Length==0)
                    throw new IOException("Der PDF-Prüfbericht wurde nicht vollständig geschrieben.");
                // Never delete a published name on failure: another writer may own it.
                File.Move(stagedReport,reportPath);
                try { File.Move(stagedOriginal,originalPath); }
                catch(IOException error) {
                    throw new IOException("Prüfbericht gespeichert; Original konnte nicht gespeichert werden. Vorhandene Dateien wurden nicht überschrieben.",error);
                }
            } finally {
                try { File.Delete(stagedReport); File.Delete(stagedOriginal); Directory.Delete(stage); }
                catch(IOException) {} catch(UnauthorizedAccessException) {}
            }
        }

        private static string CreateStage(string folder) {
            string stage=Path.Combine(folder,".bs-"+Guid.NewGuid().ToString("N").Substring(0,12));
            Directory.CreateDirectory(stage);
            if((File.GetAttributes(stage)&FileAttributes.ReparsePoint)!=0)
                throw new IOException("Der Zwischenordner ist umgeleitet.");
            return stage;
        }

        internal static void SavePdfWithoutOverwrite(string target,Action<string> render) {
            if(File.Exists(target)) throw new IOException("Der gewählte PDF-Dateiname existiert bereits.");
            string stage=CreateStage(Path.GetDirectoryName(Path.GetFullPath(target)));
            var pdf=Path.Combine(stage,"bericht.pdf");
            try {
                render(pdf);
                if(!File.Exists(pdf) || new FileInfo(pdf).Length==0)
                    throw new IOException("Der PDF-Prüfbericht wurde nicht vollständig geschrieben.");
                File.Move(pdf,target);
            } finally {
                try { File.Delete(pdf); Directory.Delete(stage); } catch(IOException) {} catch(UnauthorizedAccessException) {}
            }
        }

        internal static void SaveBytesWithoutOverwrite(string target,byte[] bytes) {
            if(String.IsNullOrWhiteSpace(target))
                throw new ArgumentException("Zielpfad fehlt.",nameof(target));
            if(bytes==null || bytes.Length==0)
                throw new InvalidOperationException("Dateidaten sind nicht vorhanden.");
            string fullTarget=Path.GetFullPath(target);
            if(PathOccupied(fullTarget))
                throw new IOException("Der gewählte Dateiname existiert bereits.");
            string stage=CreateStage(Path.GetDirectoryName(fullTarget));
            string staged=Path.Combine(stage,"payload.bin");
            try {
                using(var stream=new FileStream(staged,FileMode.CreateNew,FileAccess.Write,FileShare.None))
                    stream.Write(bytes,0,bytes.Length);
                if(!File.Exists(staged) || new FileInfo(staged).Length!=bytes.Length)
                    throw new IOException("Die Datei wurde nicht vollständig geschrieben.");
                if(PathOccupied(fullTarget))
                    throw new IOException("Der gewählte Dateiname existiert bereits.");
                File.Move(staged,fullTarget);
            } finally {
                try { File.Delete(staged); Directory.Delete(stage); } catch(IOException) {} catch(UnauthorizedAccessException) {}
            }
        }

        private static string FormatDateSegment(string raw) {
            if(String.IsNullOrWhiteSpace(raw)) return "";
            string trimmed=raw.Trim();
            DateTime parsed;
            if(DateTime.TryParseExact(trimmed,new[]{"dd.MM.yyyy","yyyy-MM-dd","yyyyMMdd"},CultureInfo.InvariantCulture,DateTimeStyles.None,out parsed))
                return parsed.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture);
            return SanitizeSegment(trimmed);
        }

        private static string SanitizeFallback(string fallbackName) {
            if(String.IsNullOrWhiteSpace(fallbackName)) return "";
            string leaf=fallbackName;
            int slash=leaf.LastIndexOfAny(new[]{'/','\\'});
            if(slash>=0) leaf=leaf.Substring(slash+1);
            int dot=leaf.LastIndexOf('.');
            if(dot>0) leaf=leaf.Substring(0,dot);
            string clean=SanitizeSegment(leaf);
            return clean.Equals("Anhang",StringComparison.OrdinalIgnoreCase) ? "" : clean;
        }

        private static string SanitizeSegment(string raw) {
            if(String.IsNullOrWhiteSpace(raw)) return "";
            var invalid=new HashSet<char>(Path.GetInvalidFileNameChars());
            foreach(char c in "<>:\"/\\|?*") invalid.Add(c);

            var sb=new StringBuilder(raw.Length);
            bool prevUnderscore=false;
            bool prevSpace=false;
            foreach(char ch in raw) {
                if(invalid.Contains(ch) || Char.IsControl(ch) || Char.GetUnicodeCategory(ch)==UnicodeCategory.Format) {
                    if(!prevUnderscore) {
                        sb.Append('_');
                        prevUnderscore=true;
                        prevSpace=false;
                    }
                    continue;
                }
                if(Char.IsWhiteSpace(ch)) {
                    if(!prevSpace && !prevUnderscore && sb.Length>0) {
                        sb.Append(' ');
                        prevSpace=true;
                    }
                    continue;
                }
                sb.Append(ch);
                prevUnderscore=ch=='_';
                prevSpace=false;
            }
            string clean=sb.ToString();
            while(clean.Contains("..")) clean=clean.Replace("..","_");
            clean=clean.Trim(' ','.','_');
            return clean=="." ? "" : clean;
        }

        private static string ClampAndProtect(string stem,int maxLength) {
            if(stem.Length>maxLength) stem=stem.Substring(0,maxLength);
            if(stem.Length>0 && Char.IsHighSurrogate(stem[stem.Length-1])) stem=stem.Substring(0,stem.Length-1);
            stem=stem.Trim(' ','.','_');
            if(stem.Length==0 || stem==".") stem="Rechnung";

            if(IsReservedWindowsName(stem)) {
                string prefixed="_"+stem;
                if(prefixed.Length>maxLength) prefixed=prefixed.Substring(0,maxLength);
                if(prefixed.Length>0 && Char.IsHighSurrogate(prefixed[prefixed.Length-1])) prefixed=prefixed.Substring(0,prefixed.Length-1);
                prefixed=prefixed.TrimEnd(' ','.','_');
                stem=prefixed.Length>0 && !IsReservedWindowsName(prefixed) ? prefixed : "Rechnung";
            }
            return stem;
        }

        private static bool IsReservedWindowsName(string name) {
            return !String.IsNullOrEmpty(name) && ReservedDevicePattern.IsMatch(name);
        }
    }
}
