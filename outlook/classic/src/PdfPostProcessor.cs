using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security;
using System.Text;
using System.Text.RegularExpressions;
using PdfSharp.Drawing;
using PdfSharp.Fonts;
using PdfSharp.Pdf;
using PdfSharp.Pdf.Advanced;
using PdfSharp.Pdf.IO;

namespace EInvoiceViewer.OutlookClassic {
    internal sealed class PdfAttachmentInput {
        internal string FileName { get; set; }
        internal string SourcePath { get; set; }
        internal byte[] Bytes { get; set; }
        internal string MimeType { get; set; }
    }

    internal static class PdfPostProcessor {
        internal const int MaxEmbeddedFiles = 32;
        internal const int MaxSingleFileBytes = 20 * 1024 * 1024;
        internal const long MaxTotalBytes = 64L * 1024 * 1024;
        private const string RegularFontKey = "belegvisier-sans-regular";
        private const string BoldFontKey = "belegvisier-sans-bold";
        private const string MonoFontKey = "belegvisier-mono-regular";

        private static readonly object FontLock = new object();
        private static bool _fontResolverInitialized;

        private sealed class WindowsTrueTypeFontResolver : IFontResolver {
            private static string ResolveFile(string[] candidates) {
                string winDir = Environment.GetFolderPath(Environment.SpecialFolder.Windows);
                string fontsDir = String.IsNullOrEmpty(winDir) ? "" : Path.Combine(winDir, "Fonts");
                for (int i = 0; i < candidates.Length; i++) {
                    string full = Path.Combine(fontsDir, candidates[i]);
                    if (File.Exists(full)) return full;
                }
                return null;
            }

            public byte[] GetFont(string faceName) {
                string path = null;
                if (faceName == BoldFontKey) {
                    path = ResolveFile(new string[] { "arialbd.ttf", "segoeuib.ttf", "calibrib.ttf", "tahomabd.ttf" });
                } else if (faceName == MonoFontKey) {
                    path = ResolveFile(new string[] { "consola.ttf", "cour.ttf", "arial.ttf" });
                } else {
                    path = ResolveFile(new string[] { "arial.ttf", "segoeui.ttf", "calibri.ttf", "tahoma.ttf" });
                }
                if (String.IsNullOrEmpty(path)) {
                    throw new FileNotFoundException("Keine geeignete lokale TrueType-Schrift für PDF/A-2b gefunden.");
                }
                return File.ReadAllBytes(path);
            }

            public FontResolverInfo ResolveTypeface(string familyName, bool isBold, bool isItalic) {
                string fam = familyName ?? "";
                if (fam.IndexOf("Consolas", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    fam.IndexOf("Courier", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    fam.IndexOf("Mono", StringComparison.OrdinalIgnoreCase) >= 0) {
                    return new FontResolverInfo(MonoFontKey, false, false);
                }
                if (isBold) {
                    return new FontResolverInfo(BoldFontKey, false, false);
                }
                return new FontResolverInfo(RegularFontKey, false, false);
            }
        }

        private static void EnsureFontResolver() {
            lock (FontLock) {
                if (_fontResolverInitialized) return;
                if (GlobalFontSettings.FontResolver == null) {
                    GlobalFontSettings.FontResolver = new WindowsTrueTypeFontResolver();
                }
                _fontResolverInitialized = true;
            }
        }

        internal static void EmbedAttachmentsToFile(string sourcePdfPath, string targetPdfPath, IList<PdfAttachmentInput> attachments) {
            if (String.IsNullOrWhiteSpace(sourcePdfPath))
                throw new ArgumentException("Quell-PDF-Pfad fehlt.", "sourcePdfPath");
            if (String.IsNullOrWhiteSpace(targetPdfPath))
                throw new ArgumentException("Ziel-PDF-Pfad fehlt.", "targetPdfPath");
            if (sourcePdfPath.StartsWith(@"\\", StringComparison.Ordinal) || targetPdfPath.StartsWith(@"\\", StringComparison.Ordinal))
                throw new IOException("Netzwerkpfade sind hier nicht zulässig.");

            string fullSource = Path.GetFullPath(sourcePdfPath);
            string fullTarget = Path.GetFullPath(targetPdfPath);
            WorkflowConfigStore.EnsureDirectoryChainSafe(Path.GetDirectoryName(fullSource), false);
            WorkflowConfigStore.EnsureDirectoryChainSafe(Path.GetDirectoryName(fullTarget), false);
            if (!File.Exists(fullSource))
                throw new FileNotFoundException("Die Quell-PDF-Datei wurde nicht gefunden.", fullSource);
            WorkflowConfigStore.EnsureNotReparsePoint(fullSource);
            if (File.Exists(fullTarget) || Directory.Exists(fullTarget))
                throw new IOException("Die gewählte Zieldatei existiert bereits.");

            var prepared = PrepareAttachments(attachments);

            string targetDir = Path.GetDirectoryName(fullTarget);
            string stage = Path.Combine(targetDir, ".bs-pdfemb-" + Guid.NewGuid().ToString("N").Substring(0, 12));
            string stagedPdf = Path.Combine(stage, "embedded.pdf");
            Directory.CreateDirectory(stage);
            WorkflowConfigStore.EnsureNotReparsePoint(stage);
            try {
                using (PdfDocument document = PdfReader.Open(fullSource, PdfDocumentOpenMode.Modify)) {
                    if (prepared.Count > 0) {
                        AttachEmbeddedFiles(document, prepared);
                    }
                    document.Save(stagedPdf);
                }
                VerifyPdfHeader(stagedPdf);
                if (File.Exists(fullTarget) || Directory.Exists(fullTarget))
                    throw new IOException("Die gewählte Zieldatei existiert bereits.");
                File.Move(stagedPdf, fullTarget);
            } finally {
                try { if (File.Exists(stagedPdf)) File.Delete(stagedPdf); } catch (IOException) { } catch (UnauthorizedAccessException) { }
                try { if (Directory.Exists(stage)) Directory.Delete(stage, false); } catch (IOException) { } catch (UnauthorizedAccessException) { }
            }
        }

        private sealed class PreparedAttachment {
            internal string DisplayName;
            internal string MimeType;
            internal byte[] Bytes;
        }

        private static List<PreparedAttachment> PrepareAttachments(IList<PdfAttachmentInput> attachments) {
            var result = new List<PreparedAttachment>();
            if (attachments == null || attachments.Count == 0) return result;
            if (attachments.Count > MaxEmbeddedFiles) {
                throw new InvalidDataException("Maximal " + MaxEmbeddedFiles.ToString(CultureInfo.InvariantCulture) + " Anlagen dürfen eingebettet werden.");
            }

            long totalBytes = 0;
            var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            for (int i = 0; i < attachments.Count; i++) {
                PdfAttachmentInput input = attachments[i];
                if (input == null) continue;

                byte[] bytes;
                if (input.Bytes != null) {
                    if (input.Bytes.Length > MaxSingleFileBytes) {
                        throw new InvalidDataException("Eine Anlage überschreitet das Größenlimit von 20 MiB.");
                    }
                    bytes = input.Bytes;
                } else {
                    if (String.IsNullOrWhiteSpace(input.SourcePath)) continue;
                    if (input.SourcePath.StartsWith(@"\\", StringComparison.Ordinal))
                        throw new IOException("Netzwerkpfade sind für PDF-Anlagen nicht zulässig.");
                    string fullPath = Path.GetFullPath(input.SourcePath);
                    WorkflowConfigStore.EnsureDirectoryChainSafe(Path.GetDirectoryName(fullPath), false);
                    WorkflowConfigStore.EnsureNotReparsePoint(fullPath);
                    bytes = WorkflowConfigStore.ReadBoundedBytes(fullPath, MaxSingleFileBytes);
                }

                totalBytes += bytes.Length;
                if (totalBytes > MaxTotalBytes) {
                    throw new InvalidDataException("Die Anlagen überschreiten das Gesamtlimit von 64 MiB.");
                }

                string rawName = !String.IsNullOrWhiteSpace(input.FileName)
                    ? input.FileName
                    : (!String.IsNullOrWhiteSpace(input.SourcePath) ? Path.GetFileName(input.SourcePath) : "Anlage_" + (i + 1).ToString(CultureInfo.InvariantCulture));
                string safeName = MakeUniqueAttachmentName(SanitizeAttachmentFileName(rawName, i + 1), usedNames);
                string mime = !String.IsNullOrWhiteSpace(input.MimeType) ? input.MimeType.Trim() : GuessMimeType(safeName);

                result.Add(new PreparedAttachment {
                    DisplayName = safeName,
                    MimeType = mime,
                    Bytes = bytes
                });
            }

            result.Sort(delegate(PreparedAttachment a, PreparedAttachment b) {
                return String.CompareOrdinal(a.DisplayName, b.DisplayName);
            });
            return result;
        }

        private static void AttachEmbeddedFiles(PdfDocument document, List<PreparedAttachment> items) {
            PdfDictionary namesDict = document.Internals.Catalog.Elements.GetDictionary("/Names");
            if (namesDict == null) {
                namesDict = new PdfDictionary(document);
                document.Internals.Catalog.Elements["/Names"] = namesDict;
            }

            PdfDictionary embeddedFilesDict = new PdfDictionary(document);
            PdfArray namesArray = new PdfArray(document);
            string pdfNow = FormatPdfDate(DateTimeOffset.Now);

            for (int i = 0; i < items.Count; i++) {
                PreparedAttachment item = items[i];

                var efStream = new PdfDictionary(document);
                efStream.Elements.SetName("/Type", "/EmbeddedFile");
                efStream.Elements.SetName("/Subtype", EncodePdfMimeSubtype(item.MimeType));
                var paramsDict = new PdfDictionary(document);
                paramsDict.Elements.SetInteger("/Size", item.Bytes.Length);
                paramsDict.Elements.SetString("/CreationDate", pdfNow);
                paramsDict.Elements.SetString("/ModDate", pdfNow);
                efStream.Elements["/Params"] = paramsDict;
                efStream.CreateStream(item.Bytes);
                document.Internals.AddObject(efStream);

                var efDict = new PdfDictionary(document);
                efDict.Elements["/F"] = efStream.Reference;
                efDict.Elements["/UF"] = efStream.Reference;

                var fileSpec = new PdfDictionary(document);
                fileSpec.Elements.SetName("/Type", "/Filespec");
                fileSpec.Elements["/F"] = new PdfString(item.DisplayName);
                fileSpec.Elements["/UF"] = new PdfString(item.DisplayName, PdfStringEncoding.Unicode);
                fileSpec.Elements["/EF"] = efDict;
                document.Internals.AddObject(fileSpec);

                namesArray.Elements.Add(new PdfString(item.DisplayName, PdfStringEncoding.Unicode));
                namesArray.Elements.Add(fileSpec.Reference);
            }

            embeddedFilesDict.Elements["/Names"] = namesArray;
            document.Internals.AddObject(embeddedFilesDict);
            namesDict.Elements["/EmbeddedFiles"] = embeddedFilesDict.Reference;
        }

        internal static void WriteValidationReportPdfA2b(
            string targetPath,
            CheckReport report,
            IList<KeyValuePair<string, string>> metadata,
            IList<ValidationAreaSummary> overview,
            bool isHybrid) {
            if (String.IsNullOrWhiteSpace(targetPath))
                throw new ArgumentException("Zielpfad für PDF/A-2b fehlt.", "targetPath");
            EnsureFontResolver();

            ValidationReportExport.SavePdfWithoutOverwrite(targetPath, delegate(string stagedPath) {
                BuildValidationReportPdfA2b(stagedPath, report, metadata, overview, isHybrid);
            });
        }

        private static void BuildValidationReportPdfA2b(
            string outputPath,
            CheckReport report,
            IList<KeyValuePair<string, string>> metadata,
            IList<ValidationAreaSummary> overview,
            bool isHybrid) {
            DateTimeOffset now = DateTimeOffset.Now;
            string title = "Validierungsbericht · " + ProductInfo.Title;
            string creator = ProductInfo.Title + " " + ProductInfo.Version + " (" + ProductInfo.Publisher + ")";
            string producer = "PDFsharp 6.2.4 / " + ProductInfo.Title + " " + ProductInfo.Version;

            using (var doc = new PdfDocument()) {
                doc.Version = 17;
                doc.Info.Title = title;
                doc.Info.Author = ProductInfo.Publisher;
                doc.Info.Creator = creator;
                doc.Info.CreationDate = now.LocalDateTime;
                doc.Info.ModificationDate = now.LocalDateTime;
                doc.Info.Elements.SetString("/Producer", producer);
                doc.Info.Elements.SetString("/CreationDate", FormatPdfDate(now));
                doc.Info.Elements.SetString("/ModDate", FormatPdfDate(now));

                AttachPdfA2bOutputIntent(doc);

                // Ensure language metadata exists (PDF/A-2b)
                if (doc.Internals.Catalog != null) {
                    doc.Language = "de-DE";
                }

                // Opaque DeviceRGB palette (BEE-SCHMIEDE Papier/Tinte/Messing, no transparency)
                XColor colInk = XColor.FromArgb(255, 25, 27, 31);
                XColor colMuted = XColor.FromArgb(255, 88, 82, 71);
                XColor colBrass = XColor.FromArgb(255, 184, 134, 43);
                XColor colBrassSoft = XColor.FromArgb(255, 241, 226, 189);
                XColor colPaper = XColor.FromArgb(255, 249, 246, 238);
                XColor colLine = XColor.FromArgb(255, 200, 191, 171);
                XColor colWhite = XColor.FromArgb(255, 255, 255, 255);
                XColor colValidBg = XColor.FromArgb(255, 225, 243, 231);
                XColor colValidFg = XColor.FromArgb(255, 20, 70, 38);
                XColor colInvalidBg = XColor.FromArgb(255, 252, 232, 230);
                XColor colInvalidFg = XColor.FromArgb(255, 109, 26, 18);
                XColor colPendingBg = XColor.FromArgb(255, 245, 239, 222);

                var opts = new XPdfFontOptions(PdfFontEncoding.Unicode);
                var fBrand = new XFont("Arial", 8.5, XFontStyleEx.Bold, opts);
                var fTitle = new XFont("Arial", 17, XFontStyleEx.Bold, opts);
                var fSection = new XFont("Arial", 10, XFontStyleEx.Bold, opts);
                var fBody = new XFont("Arial", 8.8, XFontStyleEx.Regular, opts);
                var fBodyBold = new XFont("Arial", 8.8, XFontStyleEx.Bold, opts);
                var fSmall = new XFont("Arial", 7.6, XFontStyleEx.Regular, opts);
                var fMono = new XFont("Consolas", 7.6, XFontStyleEx.Regular, opts);

                const double margin = 38;
                const double footerH = 26;
                double y = margin;
                PdfPage page = doc.AddPage();
                page.Size = PdfSharp.PageSize.A4;
                double contentW = page.Width.Point - 2 * margin;
                double maxY = page.Height.Point - margin - footerH;
                XGraphics gfx = XGraphics.FromPdfPage(page);
                try {
                    Action newPage = delegate {
                        gfx.Dispose();
                        page = doc.AddPage();
                        page.Size = PdfSharp.PageSize.A4;
                        gfx = XGraphics.FromPdfPage(page);
                        y = margin;
                    };
                    Action<double> ensureSpace = delegate(double needed) {
                        if (y + needed > maxY) {
                            newPage();
                        }
                    };

                    // Header box
                    double headerH = 56;
                    gfx.DrawRectangle(new XPen(colLine, 0.7), new XSolidBrush(colPaper), margin, y, contentW, headerH);
                    gfx.DrawRectangle(new XSolidBrush(colBrass), margin, y, contentW, 4);
                    gfx.DrawString(ProductInfo.Publisher + " · " + ProductInfo.Title, fBrand, new XSolidBrush(colMuted),
                        new XRect(margin + 12, y + 10, contentW - 24, 14), XStringFormats.TopLeft);
                    gfx.DrawString("Validierungsbericht (PDF/A-2b)", fTitle, new XSolidBrush(colInk),
                        new XRect(margin + 12, y + 22, contentW - 24, 24), XStringFormats.TopLeft);
                    string profile = report != null && !String.IsNullOrWhiteSpace(report.Profile) ? report.Profile : "Nicht angegeben";
                    gfx.DrawString(TruncateForDraw(profile, 110), fSmall, new XSolidBrush(colMuted),
                        new XRect(margin + 12, y + 43, contentW - 24, 12), XStringFormats.TopLeft);
                    y += headerH + 10;

                    // Status banner
                    XColor stBg = colPendingBg;
                    XColor stFg = colInk;
                    string stText = "Nicht geprüft";
                    if (report != null) {
                        stText = report.SummaryWithCounts;
                        if (report.Status == CheckStatus.Valid) { stBg = colValidBg; stFg = colValidFg; }
                        else if (report.Status == CheckStatus.Invalid) { stBg = colInvalidBg; stFg = colInvalidFg; }
                    }
                    gfx.DrawRectangle(new XPen(colLine, 0.6), new XSolidBrush(stBg), margin, y, contentW, 24);
                    gfx.DrawRectangle(new XSolidBrush(stFg), margin, y, 4, 24);
                    gfx.DrawString(TruncateForDraw(stText, 120), fSection, new XSolidBrush(stFg),
                        new XRect(margin + 12, y + 5, contentW - 20, 16), XStringFormats.TopLeft);
                    y += 32;

                    // Metadata section
                    if (metadata != null && metadata.Count > 0) {
                        DrawSectionHeader(gfx, margin, y, contentW, "Basisinformationen", fSection, colBrassSoft, colInk, colLine);
                        y += 20;
                        double keyW = 148;
                        double valW = contentW - keyW;
                        for (int i = 0; i < metadata.Count; i++) {
                            var entry = metadata[i];
                            if (String.IsNullOrWhiteSpace(entry.Key)) continue;
                            bool isSha = entry.Key.IndexOf("SHA-256", StringComparison.OrdinalIgnoreCase) >= 0;
                            XFont valFont = isSha ? fMono : fBody;
                            List<string> valLines = WrapText(gfx, entry.Value ?? "", valFont, valW - 12);
                            if (valLines.Count == 0) valLines.Add("");
                            double rowH = Math.Max(15, valLines.Count * 11 + 5);
                            ensureSpace(rowH);
                            XColor rowBg = (i % 2 == 0) ? colWhite : colPaper;
                            gfx.DrawRectangle(new XPen(colLine, 0.4), new XSolidBrush(rowBg), margin, y, contentW, rowH);
                            gfx.DrawString(TruncateForDraw(entry.Key, 40), fBodyBold, new XSolidBrush(colInk),
                                new XRect(margin + 6, y + 3, keyW - 10, rowH - 4), XStringFormats.TopLeft);
                            for (int ln = 0; ln < valLines.Count; ln++) {
                                gfx.DrawString(valLines[ln], valFont, new XSolidBrush(colInk),
                                    new XRect(margin + keyW + 6, y + 3 + ln * 11, valW - 12, 12), XStringFormats.TopLeft);
                            }
                            y += rowH;
                        }
                        y += 10;
                    }

                    // Overview section
                    IList<ValidationAreaSummary> areas = overview;
                    if (areas == null && report != null) areas = ValidationOverview.Create(report, isHybrid);
                    if (areas != null && areas.Count > 0) {
                        ensureSpace(44);
                        DrawSectionHeader(gfx, margin, y, contentW,
                            report != null && report.FindingsTruncated ? "Prüfübersicht (Befunde gekürzt)" : "Prüfübersicht",
                            fSection, colBrassSoft, colInk, colLine);
                        y += 20;
                        double[] colW = new double[] { contentW * 0.34, contentW * 0.33, contentW * 0.11, contentW * 0.11, contentW * 0.11 };
                        string[] headers = new string[] { "Prüfbereich", "Status", "Fehler", "Warn.", "Hinw." };
                        gfx.DrawRectangle(new XPen(colLine, 0.5), new XSolidBrush(colPaper), margin, y, contentW, 17);
                        double cx = margin;
                        for (int c = 0; c < headers.Length; c++) {
                            gfx.DrawString(headers[c], fBodyBold, new XSolidBrush(colInk),
                                new XRect(cx + 4, y + 3, colW[c] - 8, 13), c >= 2 ? XStringFormats.TopCenter : XStringFormats.TopLeft);
                            cx += colW[c];
                        }
                        y += 17;
                        for (int i = 0; i < areas.Count; i++) {
                            ValidationAreaSummary area = areas[i];
                            if (area == null) continue;
                            ensureSpace(17);
                            XColor rowBg = (i % 2 == 0) ? colWhite : colPaper;
                            gfx.DrawRectangle(new XPen(colLine, 0.4), new XSolidBrush(rowBg), margin, y, contentW, 17);
                            cx = margin;
                            gfx.DrawString(TruncateForDraw(area.Name ?? "", 42), fBody, new XSolidBrush(colInk),
                                new XRect(cx + 4, y + 3, colW[0] - 8, 13), XStringFormats.TopLeft);
                            cx += colW[0];
                            gfx.DrawString(TruncateForDraw(area.StatusText ?? "", 42), fBodyBold, new XSolidBrush(
                                area.Status == ValidationAreaStatus.Passed ? colValidFg :
                                (area.Status == ValidationAreaStatus.Failed ? colInvalidFg : colInk)),
                                new XRect(cx + 4, y + 3, colW[1] - 8, 13), XStringFormats.TopLeft);
                            cx += colW[1];
                            gfx.DrawString(area.Errors.ToString(CultureInfo.InvariantCulture), fBody, new XSolidBrush(colInk),
                                new XRect(cx + 2, y + 3, colW[2] - 4, 13), XStringFormats.TopCenter);
                            cx += colW[2];
                            gfx.DrawString(area.Warnings.ToString(CultureInfo.InvariantCulture), fBody, new XSolidBrush(colInk),
                                new XRect(cx + 2, y + 3, colW[3] - 4, 13), XStringFormats.TopCenter);
                            cx += colW[3];
                            gfx.DrawString(area.Hints.ToString(CultureInfo.InvariantCulture), fBody, new XSolidBrush(colInk),
                                new XRect(cx + 2, y + 3, colW[4] - 4, 13), XStringFormats.TopCenter);
                            y += 17;
                        }
                        y += 10;
                    }

                    // Findings / details section
                    ensureSpace(40);
                    string detailsTitle = report != null && !String.IsNullOrEmpty(report.Counts) ? "Prüfdetails · " + report.Counts : "Prüfdetails";
                    DrawSectionHeader(gfx, margin, y, contentW, detailsTitle, fSection, colBrassSoft, colInk, colLine);
                    y += 20;

                    if (report != null && report.Findings != null && report.Findings.Count > 0) {
                        bool isRestricted = isHybrid && HybridXmlResult.IsRestrictedReport(report);
                        bool isHybridXRechnung = isHybrid && ValidationOverview.IsHybridXRechnung(report);
                        for (int i = 0; i < report.Findings.Count; i++) {
                            ValidationFinding f = report.Findings[i];
                            if (f == null) continue;
                            string area = ValidationOverview.AreaForFinding(f, isHybrid, isRestricted, isHybridXRechnung);
                            string head = f.GermanLevel + " · " + area + " · " + (String.IsNullOrWhiteSpace(f.Rule) ? "ohne Regelnummer" : f.Rule);
                            string bodyText = String.IsNullOrEmpty(f.Explanation) ? (f.Message ?? "") : f.Explanation + " — Original: " + (f.Message ?? "");
                            if (!String.IsNullOrWhiteSpace(f.Location)) bodyText += " [Fundstelle: " + f.Location + "]";
                            List<string> lines = WrapText(gfx, bodyText, fSmall, contentW - 14);
                            double rowH = 14 + Math.Max(1, lines.Count) * 10 + 5;
                            ensureSpace(rowH);
                            XColor rowBg = (i % 2 == 0) ? colWhite : colPaper;
                            gfx.DrawRectangle(new XPen(colLine, 0.4), new XSolidBrush(rowBg), margin, y, contentW, rowH);
                            XColor headCol = f.GermanLevel == "Fehler" ? colInvalidFg : colInk;
                            gfx.DrawString(TruncateForDraw(head, 120), fBodyBold, new XSolidBrush(headCol),
                                new XRect(margin + 6, y + 3, contentW - 12, 12), XStringFormats.TopLeft);
                            for (int ln = 0; ln < lines.Count; ln++) {
                                gfx.DrawString(lines[ln], fSmall, new XSolidBrush(colInk),
                                    new XRect(margin + 6, y + 15 + ln * 10, contentW - 12, 11), XStringFormats.TopLeft);
                            }
                            y += rowH;
                        }
                    } else {
                        string fallback = report != null ? (report.Details ?? "") : "Keine Prüfdetails verfügbar.";
                        if (report != null && !String.IsNullOrEmpty(report.NextStep))
                            fallback += "\n\nNächster Schritt: " + report.NextStep;
                        List<string> lines = WrapText(gfx, fallback, fBody, contentW - 12);
                        for (int ln = 0; ln < lines.Count; ln++) {
                            ensureSpace(12);
                            gfx.DrawString(lines[ln], fBody, new XSolidBrush(colInk),
                                new XRect(margin + 6, y, contentW - 12, 12), XStringFormats.TopLeft);
                            y += 12;
                        }
                    }

                    // Legal notice
                    y += 10;
                    List<string> noticeLines = WrapText(gfx, "Rechtlicher Hinweis: " + CheckReport.Notice, fSmall, contentW - 18);
                    double noticeH = noticeLines.Count * 10 + 10;
                    ensureSpace(noticeH);
                    gfx.DrawRectangle(new XPen(colLine, 0.6), new XSolidBrush(colPaper), margin, y, contentW, noticeH);
                    gfx.DrawRectangle(new XSolidBrush(colBrass), margin, y, 3, noticeH);
                    for (int ln = 0; ln < noticeLines.Count; ln++) {
                        gfx.DrawString(noticeLines[ln], fSmall, new XSolidBrush(colInk),
                            new XRect(margin + 10, y + 5 + ln * 10, contentW - 16, 11), XStringFormats.TopLeft);
                    }
                } finally {
                    gfx.Dispose();
                }

                // Stamp page numbers across all pages
                int pageCount = doc.PageCount;
                for (int p = 0; p < pageCount; p++) {
                    PdfPage pg = doc.Pages[p];
                    using (XGraphics fg = XGraphics.FromPdfPage(pg)) {
                        string foot = ProductInfo.Title + " " + ProductInfo.Version + " · PDF/A-2b · Seite " +
                            (p + 1).ToString(CultureInfo.InvariantCulture) + " von " + pageCount.ToString(CultureInfo.InvariantCulture);
                        fg.DrawString(foot, fSmall, new XSolidBrush(colMuted),
                            new XRect(margin, pg.Height.Point - margin - 14, pg.Width.Point - 2 * margin, 12), XStringFormats.TopRight);
                    }
                }

                using (var ms = new MemoryStream()) {
                    doc.Save(ms, false);
                    byte[] pdfBytes = InjectPdfA2bXmpAndRebuildXref(ms.ToArray());
                    File.WriteAllBytes(outputPath, pdfBytes);
                }
            }
        }

        private static byte[] InjectPdfA2bXmpAndRebuildXref(byte[] pdfBytes) {
            Encoding latin1 = Encoding.GetEncoding(28591);
            string text = latin1.GetString(pdfBytes);

            // Locate classic xref table via startxref at end of file.
            int startXrefIdx = text.LastIndexOf("startxref", StringComparison.Ordinal);
            if (startXrefIdx < 0) {
                throw new InvalidDataException("PDF-XRef-Verweis (startxref) nicht gefunden.");
            }
            Match sxMatch = Regex.Match(text.Substring(startXrefIdx), @"startxref\s+(\d+)\s+%%EOF");
            if (!sxMatch.Success) {
                throw new InvalidDataException("PDF-XRef-Offset konnte nicht gelesen werden.");
            }
            int xrefOffset = Int32.Parse(sxMatch.Groups[1].Value, CultureInfo.InvariantCulture);

            // Parse active /Metadata object number from /Type/Catalog.
            Match metaRefMatch = Regex.Match(text, @"/Type\s*/Catalog\b[^>]*?/Metadata\s+(\d+)\s+0\s+R");
            if (!metaRefMatch.Success) {
                throw new InvalidDataException("PDF-Metadatenreferenz (/Metadata) nicht gefunden.");
            }
            int metaObjNum = Int32.Parse(metaRefMatch.Groups[1].Value, CultureInfo.InvariantCulture);

            // Parse classic xref entries (10-digit offset, 5-digit gen, 'n'/'f').
            var offsets = new Dictionary<int, int>();
            int cursor = text.IndexOf('\n', xrefOffset);
            if (cursor < 0) throw new InvalidDataException("Ungültige PDF-XRef-Tabelle.");
            cursor++; // skip "xref\n"
            int trailerPos = text.IndexOf("trailer", cursor, StringComparison.Ordinal);
            if (trailerPos < 0) throw new InvalidDataException("PDF-Trailer nicht gefunden.");

            var xrefLines = new List<string>();
            int lineStart = cursor;
            int currentObj = 0;
            while (lineStart < trailerPos) {
                int lineEnd = text.IndexOf('\n', lineStart);
                if (lineEnd < 0 || lineEnd > trailerPos) lineEnd = trailerPos;
                string line = text.Substring(lineStart, lineEnd - lineStart).Trim('\r', '\n');
                if (line.Length > 0) {
                    Match subHeader = Regex.Match(line, @"^(\d+)\s+(\d+)$");
                    if (subHeader.Success) {
                        currentObj = Int32.Parse(subHeader.Groups[1].Value, CultureInfo.InvariantCulture);
                    } else {
                        Match entry = Regex.Match(line, @"^(\d{10})\s+(\d{5})\s+([nf])\s*$");
                        if (entry.Success) {
                            if (entry.Groups[3].Value == "n") {
                                offsets[currentObj] = Int32.Parse(entry.Groups[1].Value, CultureInfo.InvariantCulture);
                            }
                            currentObj++;
                        }
                    }
                    xrefLines.Add(line);
                }
                lineStart = lineEnd + 1;
            }

            int metaObjStart;
            if (!offsets.TryGetValue(metaObjNum, out metaObjStart)) {
                throw new InvalidDataException("PDF-Metadatenobjekt nicht in XRef-Tabelle gefunden.");
            }
            int metaObjEnd = text.IndexOf("endobj", metaObjStart, StringComparison.Ordinal);
            if (metaObjEnd < 0) throw new InvalidDataException("PDF-Metadatenobjekt unvollständig.");
            metaObjEnd += "endobj".Length;

            string oldMetaObj = text.Substring(metaObjStart, metaObjEnd - metaObjStart);
            int rdfCloseIdx = oldMetaObj.LastIndexOf("</rdf:RDF>", StringComparison.Ordinal);
            if (rdfCloseIdx < 0) {
                throw new InvalidDataException("XMP-Block (</rdf:RDF>) im aktiven Metadatenobjekt nicht gefunden.");
            }

            const string pdfaFragment =
                "      <rdf:Description rdf:about=\"\" xmlns:pdfaid=\"http://www.aiim.org/pdfa/ns/id/\">\n" +
                "        <pdfaid:part>2</pdfaid:part>\n" +
                "        <pdfaid:conformance>B</pdfaid:conformance>\n" +
                "      </rdf:Description>\n    ";
            string newMetaObj = oldMetaObj.Substring(0, rdfCloseIdx) + pdfaFragment + oldMetaObj.Substring(rdfCloseIdx);

            // Update /Length strictly by the exact inserted ASCII byte count.
            Match lenMatch = Regex.Match(newMetaObj, @"/Length\s+(\d+)");
            if (!lenMatch.Success) {
                throw new InvalidDataException("Stream-Länge (/Length) im Metadatenobjekt nicht gefunden.");
            }
            int oldStreamLen = Int32.Parse(lenMatch.Groups[1].Value, CultureInfo.InvariantCulture);
            int newStreamLen = oldStreamLen + pdfaFragment.Length;
            newMetaObj = newMetaObj.Substring(0, lenMatch.Groups[1].Index) +
                newStreamLen.ToString(CultureInfo.InvariantCulture) +
                newMetaObj.Substring(lenMatch.Groups[1].Index + lenMatch.Groups[1].Length);

            int delta = newMetaObj.Length - oldMetaObj.Length;

            // Rebuild xref table with exact shifted byte offsets (fixed 20-byte entries).
            var newXref = new StringBuilder();
            newXref.Append("xref\n");
            currentObj = 0;
            bool isFirstEntry = true;
            for (int i = 0; i < xrefLines.Count; i++) {
                string line = xrefLines[i];
                Match subHeader = Regex.Match(line, @"^(\d+)\s+(\d+)$");
                if (subHeader.Success) {
                    currentObj = Int32.Parse(subHeader.Groups[1].Value, CultureInfo.InvariantCulture);
                    newXref.Append(line).Append('\n');
                    isFirstEntry = false;
                } else {
                    Match entry = Regex.Match(line, @"^(\d{10})\s+(\d{5})\s+([nf])\s*$");
                    if (entry.Success && !isFirstEntry) {
                        int off = Int32.Parse(entry.Groups[1].Value, CultureInfo.InvariantCulture);
                        string gen = entry.Groups[2].Value;
                        string flag = entry.Groups[3].Value;
                        if (flag == "n" && off > metaObjStart) {
                            off += delta;
                        }
                        newXref.Append(off.ToString("0000000000", CultureInfo.InvariantCulture))
                            .Append(' ').Append(gen).Append(' ').Append(flag).Append(" \n");
                        currentObj++;
                    }
                }
            }

            int newXrefOffset = xrefOffset + delta;
            string trailerSection = text.Substring(trailerPos, startXrefIdx - trailerPos);
            string newEofSection = "startxref\n" + newXrefOffset.ToString(CultureInfo.InvariantCulture) + "\n%%EOF\n";

            var rebuilt = new StringBuilder(text.Length + delta + 32);
            rebuilt.Append(text, 0, metaObjStart);
            rebuilt.Append(newMetaObj);
            rebuilt.Append(text, metaObjEnd, xrefOffset - metaObjEnd);
            rebuilt.Append(newXref.ToString());
            rebuilt.Append(trailerSection);
            rebuilt.Append(newEofSection);
            return latin1.GetBytes(rebuilt.ToString());
        }

        private static void DrawSectionHeader(XGraphics gfx, double x, double y, double w, string text, XFont font, XColor fill, XColor ink, XColor line) {
            gfx.DrawRectangle(new XPen(line, 0.6), new XSolidBrush(fill), x, y, w, 19);
            gfx.DrawString(text, font, new XSolidBrush(ink), new XRect(x + 8, y + 3, w - 16, 14), XStringFormats.TopLeft);
        }

        private static List<string> WrapText(XGraphics gfx, string raw, XFont font, double maxWidth) {
            var lines = new List<string>();
            if (String.IsNullOrEmpty(raw)) return lines;
            string normalized = raw.Replace("\r\n", "\n").Replace('\r', '\n');
            string[] paragraphs = normalized.Split('\n');
            for (int p = 0; p < paragraphs.Length; p++) {
                string para = paragraphs[p];
                if (para.Length == 0) {
                    lines.Add("");
                    continue;
                }
                string[] words = para.Split(' ');
                var current = new StringBuilder();
                for (int w = 0; w < words.Length; w++) {
                    string word = words[w];
                    string candidate = current.Length == 0 ? word : current.ToString() + " " + word;
                    if (gfx.MeasureString(candidate, font).Width <= maxWidth) {
                        current.Clear();
                        current.Append(candidate);
                    } else {
                        if (current.Length > 0) {
                            lines.Add(current.ToString());
                            current.Clear();
                        }
                        if (gfx.MeasureString(word, font).Width <= maxWidth) {
                            current.Append(word);
                        } else {
                            // Break overly long token (e.g. SHA-256 or XML path)
                            var chunk = new StringBuilder();
                            for (int ci = 0; ci < word.Length; ci++) {
                                string test = chunk.ToString() + word[ci];
                                if (chunk.Length > 0 && gfx.MeasureString(test, font).Width > maxWidth) {
                                    lines.Add(chunk.ToString());
                                    chunk.Clear();
                                }
                                chunk.Append(word[ci]);
                            }
                            if (chunk.Length > 0) current.Append(chunk.ToString());
                        }
                    }
                }
                if (current.Length > 0) lines.Add(current.ToString());
            }
            return lines;
        }

        private static string TruncateForDraw(string text, int maxChars) {
            if (String.IsNullOrEmpty(text)) return "";
            string clean = text.Replace('\r', ' ').Replace('\n', ' ');
            if (clean.Length <= maxChars) return clean;
            return clean.Substring(0, maxChars - 1) + "…";
        }

        private static void AttachPdfA2bOutputIntent(PdfDocument doc) {
            byte[] iccBytes = LoadSrgbIccProfile();
            var iccDict = new PdfDictionary(doc);
            iccDict.Elements.SetInteger("/N", 3);
            iccDict.CreateStream(iccBytes);
            doc.Internals.AddObject(iccDict);

            var outputIntent = new PdfDictionary(doc);
            outputIntent.Elements.SetName("/Type", "/OutputIntent");
            outputIntent.Elements.SetName("/S", "/GTS_PDFA1");
            outputIntent.Elements.SetString("/OutputConditionIdentifier", "sRGB IEC61966-2.1");
            outputIntent.Elements.SetString("/Info", "sRGB IEC61966-2.1");
            outputIntent.Elements.SetString("/RegistryName", "http://www.color.org");
            outputIntent.Elements["/DestOutputProfile"] = iccDict.Reference;
            doc.Internals.AddObject(outputIntent);

            var intents = new PdfArray(doc);
            intents.Elements.Add(outputIntent.Reference);
            doc.Internals.Catalog.Elements["/OutputIntents"] = intents;
        }

        private static byte[] LoadSrgbIccProfile() {
            string sysDir = Environment.GetFolderPath(Environment.SpecialFolder.System);
            string[] candidates = new string[] {
                Path.Combine(sysDir, "spool", "drivers", "color", "sRGB Color Space Profile.icm"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "System32", "spool", "drivers", "color", "sRGB Color Space Profile.icm")
            };
            for (int i = 0; i < candidates.Length; i++) {
                if (File.Exists(candidates[i])) {
                    return File.ReadAllBytes(candidates[i]);
                }
            }
            throw new FileNotFoundException("Windows sRGB-ICC-Profil (sRGB Color Space Profile.icm) wurde nicht gefunden.");
        }

        private static string FormatPdfDate(DateTimeOffset dt) {
            TimeSpan off = dt.Offset;
            char sign = off < TimeSpan.Zero ? '-' : '+';
            TimeSpan abs = off.Duration();
            return "D:" + dt.ToString("yyyyMMddHHmmss", CultureInfo.InvariantCulture) +
                sign + abs.Hours.ToString("00", CultureInfo.InvariantCulture) + "'" +
                abs.Minutes.ToString("00", CultureInfo.InvariantCulture) + "'";
        }

        private static string SanitizeAttachmentFileName(string rawName, int index) {
            string leaf = rawName ?? "";
            int slash = leaf.LastIndexOfAny(new char[] { '/', '\\' });
            if (slash >= 0) leaf = leaf.Substring(slash + 1);
            var sb = new StringBuilder(leaf.Length);
            for (int i = 0; i < leaf.Length; i++) {
                char c = leaf[i];
                if (Char.IsControl(c) || c == '<' || c == '>' || c == ':' || c == '"' || c == '|' || c == '?' || c == '*') {
                    sb.Append('_');
                } else {
                    sb.Append(c);
                }
            }
            string clean = sb.ToString().Trim();
            if (clean.Length == 0 || clean == "." || clean == "..") {
                clean = "Anlage_" + index.ToString(CultureInfo.InvariantCulture) + ".bin";
            }
            if (clean.Length > 180) {
                string ext = Path.GetExtension(clean);
                int stemLen = Math.Max(1, 180 - ext.Length);
                clean = clean.Substring(0, stemLen) + ext;
            }
            return clean;
        }

        private static string MakeUniqueAttachmentName(string candidate, HashSet<string> usedNames) {
            if (usedNames.Add(candidate)) return candidate;
            string stem = Path.GetFileNameWithoutExtension(candidate);
            string ext = Path.GetExtension(candidate);
            for (int i = 2; i <= 1000; i++) {
                string numbered = stem + " (" + i.ToString(CultureInfo.InvariantCulture) + ")" + ext;
                if (usedNames.Add(numbered)) return numbered;
            }
            string fallback = stem + "-" + Guid.NewGuid().ToString("N").Substring(0, 8) + ext;
            usedNames.Add(fallback);
            return fallback;
        }

        private static string GuessMimeType(string fileName) {
            string ext = (Path.GetExtension(fileName) ?? "").ToLowerInvariant();
            switch (ext) {
                case ".xml": return "application/xml";
                case ".pdf": return "application/pdf";
                case ".txt": return "text/plain";
                case ".csv": return "text/csv";
                case ".json": return "application/json";
                case ".png": return "image/png";
                case ".jpg":
                case ".jpeg": return "image/jpeg";
                case ".p7m": return "application/pkcs7-mime";
                case ".eml": return "message/rfc822";
                default: return "application/octet-stream";
            }
        }

        private static string EncodePdfMimeSubtype(string mime) {
            string clean = String.IsNullOrWhiteSpace(mime) ? "application/octet-stream" : mime.Trim();
            // PDF name tokens encode '/' as '#2F'
            return "/" + clean.Replace("#", "#23").Replace("/", "#2F").Replace(" ", "#20");
        }

        private static void VerifyPdfHeader(string path) {
            var info = new FileInfo(path);
            if (!info.Exists || info.Length < 5)
                throw new IOException("Die PDF-Datei wurde nicht vollständig geschrieben.");
            byte[] header = new byte[5];
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read)) {
                int read = stream.Read(header, 0, 5);
                if (read < 5 || header[0] != '%' || header[1] != 'P' || header[2] != 'D' || header[3] != 'F' || header[4] != '-')
                    throw new InvalidDataException("Die erzeugte Datei ist kein gültiges PDF-Dokument.");
            }
        }
    }
}
