using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace EInvoiceViewer.OutlookClassic {
    internal sealed class PlaceholderContext {
        public string SellerName { get; set; }
        public string SellerVatId { get; set; }
        public string BuyerName { get; set; }
        public string BuyerReference { get; set; }
        public string InvoiceNumber { get; set; }
        public string InvoiceDateIso { get; set; }
        public string DueDateIso { get; set; }
        public string InvoiceKind { get; set; }
        public string FormatLabel { get; set; }
        public string OrderNumber { get; set; }
        public string Currency { get; set; }
        public string NetAmount { get; set; }
        public string GrossAmount { get; set; }
        public string PayableAmount { get; set; }
        public string AttachmentName { get; set; }
        public string AttachmentExtension { get; set; }
        public string AttachmentPosition { get; set; }
        public string SenderName { get; set; }
        public string SenderAddress { get; set; }
        public string RecipientAddress { get; set; }
        public string ReceivingAccount { get; set; }
        public string Subject { get; set; }
        public string ReceivedAt { get; set; }
        public string ValidationResult { get; set; }

        public PlaceholderContext() {
            SellerName = "";
            SellerVatId = "";
            BuyerName = "";
            BuyerReference = "";
            InvoiceNumber = "";
            InvoiceDateIso = "";
            DueDateIso = "";
            InvoiceKind = "";
            FormatLabel = "";
            OrderNumber = "";
            Currency = "";
            NetAmount = "";
            GrossAmount = "";
            PayableAmount = "";
            AttachmentName = "";
            AttachmentExtension = "";
            AttachmentPosition = "";
            SenderName = "";
            SenderAddress = "";
            RecipientAddress = "";
            ReceivingAccount = "";
            Subject = "";
            ReceivedAt = "";
            ValidationResult = "";
        }
    }

    internal sealed class PlaceholderInfo {
        internal readonly string Key;
        internal readonly string Token;
        internal readonly string Group;
        internal readonly string Description;
        internal readonly string Example;

        internal PlaceholderInfo(string key, string group, string description, string example) {
            Key = key;
            Token = "{" + key + "}";
            Group = group;
            Description = description;
            Example = example;
        }
    }

    internal static class InvoicePlaceholders {
        internal const int MaxSubFolderDepth = 6;
        internal const int MaxWindowsPathLength = 245;
        internal const int MaxFileStemLength = 100;
        internal const int MaxSegmentLength = 60;
        internal const int MaxCollisionNumber = 1000;

        private static readonly Regex TokenPattern =
            new Regex(@"\{([A-Za-z0-9_]+)\}", RegexOptions.CultureInvariant);

        private static readonly Regex DrivePrefixPattern =
            new Regex(@"^[A-Za-z]:", RegexOptions.CultureInvariant);

        private static readonly Regex ReservedDevicePattern =
            new Regex(@"^(CON|PRN|AUX|NUL|COM[0-9¹²³]|LPT[0-9¹²³]|CONIN\$|CONOUT\$)(?:\s*\.|\s*$)",
                RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static readonly Regex LocalDriveRootPattern =
            new Regex(@"^[A-Za-z]:[\\/]", RegexOptions.CultureInvariant);

        private static readonly string[] DateFormats = new string[] {
            "yyyy-MM-dd",
            "dd.MM.yyyy",
            "yyyyMMdd",
            "yyyy-MM-ddTHH:mm:ss",
            "yyyy-MM-dd HH:mm:ss"
        };

        private static readonly HashSet<char> InvalidChars = BuildInvalidCharSet();

        internal static readonly IList<PlaceholderInfo> All = BuildCatalog();

        private static HashSet<char> BuildInvalidCharSet() {
            var set = new HashSet<char>(Path.GetInvalidFileNameChars());
            string extra = "<>:\"/\\|?*";
            for (int i = 0; i < extra.Length; i++) {
                set.Add(extra[i]);
            }
            return set;
        }

        private static IList<PlaceholderInfo> BuildCatalog() {
            var list = new List<PlaceholderInfo>();
            // Rechnung
            list.Add(new PlaceholderInfo("Lieferant", "Rechnung", "Name des Verkäufers", "Muster Lieferant GmbH"));
            list.Add(new PlaceholderInfo("LieferantUStId", "Rechnung", "USt-IdNr. des Verkäufers", "DE123456789"));
            list.Add(new PlaceholderInfo("Kaeufer", "Rechnung", "Name des Käufers", "Beispiel AG"));
            list.Add(new PlaceholderInfo("Kaeuferreferenz", "Rechnung", "Käuferreferenz / Leitweg-ID", "04011000-12345-67"));
            list.Add(new PlaceholderInfo("Rechnungsnummer", "Rechnung", "Rechnungsnummer (BT-1)", "RE-2026-0042"));
            list.Add(new PlaceholderInfo("Rechnungsdatum", "Rechnung", "Rechnungsdatum (JJJJ-MM-TT)", "2026-12-04"));
            list.Add(new PlaceholderInfo("Faelligkeitsdatum", "Rechnung", "Fälligkeitsdatum (JJJJ-MM-TT)", "2026-12-18"));
            list.Add(new PlaceholderInfo("Rechnungsart", "Rechnung", "Dokumentart (z. B. Rechnung, Gutschrift)", "Rechnung"));
            list.Add(new PlaceholderInfo("Format", "Rechnung", "Erkanntes E-Rechnungsformat", "XRechnung"));
            list.Add(new PlaceholderInfo("Bestellnummer", "Rechnung", "Bestellreferenz (BT-13)", "BEST-9001"));
            list.Add(new PlaceholderInfo("Waehrung", "Rechnung", "Währungscode (ISO 4217)", "EUR"));
            list.Add(new PlaceholderInfo("Nettobetrag", "Rechnung", "Netto-Gesamtbetrag", "1000.00"));
            list.Add(new PlaceholderInfo("Bruttobetrag", "Rechnung", "Brutto-Gesamtbetrag", "1190.00"));
            list.Add(new PlaceholderInfo("Zahlbetrag", "Rechnung", "Offener Zahlbetrag", "1190.00"));
            list.Add(new PlaceholderInfo("Pruefergebnis", "Rechnung", "Ergebnis der Regelprüfung", "Gueltig"));
            // Anlage
            list.Add(new PlaceholderInfo("Dateiname", "Anlage", "Ursprünglicher Dateiname ohne Endung", "rechnung_0042"));
            list.Add(new PlaceholderInfo("Dateiendung", "Anlage", "Dateiendung ohne Punkt", "xml"));
            list.Add(new PlaceholderInfo("Anlagenposition", "Anlage", "Position der Anlage in der E-Mail", "1"));
            // E-Mail
            list.Add(new PlaceholderInfo("Absendername", "E-Mail", "Anzeigename des Absenders", "Buchhaltung Muster"));
            list.Add(new PlaceholderInfo("Absenderadresse", "E-Mail", "E-Mail-Adresse des Absenders", "rechnungen@beispiel.invalid"));
            list.Add(new PlaceholderInfo("Empfaengeradresse", "E-Mail", "Empfängeradresse der E-Mail", "eingang@firma.invalid"));
            list.Add(new PlaceholderInfo("Postfach", "E-Mail", "Empfangendes Outlook-Postfach", "buchhaltung@firma.invalid"));
            list.Add(new PlaceholderInfo("Betreff", "E-Mail", "Betreff der E-Mail", "Rechnung RE-2026-0042"));
            list.Add(new PlaceholderInfo("Empfangsdatum", "E-Mail", "Empfangsdatum (JJJJ-MM-TT)", "2026-12-04"));
            // Ordnerebene
            list.Add(new PlaceholderInfo("Jahr", "Ordnerebene", "Vierstelliges Jahr des Belegs", "2026"));
            list.Add(new PlaceholderInfo("Monat", "Ordnerebene", "Zweistelliger Monat (01–12)", "12"));
            list.Add(new PlaceholderInfo("Tag", "Ordnerebene", "Zweistelliger Tag (01–31)", "04"));
            list.Add(new PlaceholderInfo("Quartal", "Ordnerebene", "Quartal (Q1–Q4)", "Q4"));
            list.Add(new PlaceholderInfo("JahrMonat", "Ordnerebene", "Jahr und Monat (JJJJ-MM)", "2026-12"));
            return list.AsReadOnly();
        }

        internal static PlaceholderContext CreateSampleContext() {
            var ctx = new PlaceholderContext();
            ctx.SellerName = "Muster Lieferant GmbH";
            ctx.SellerVatId = "DE123456789";
            ctx.BuyerName = "Beispiel AG";
            ctx.BuyerReference = "04011000-12345-67";
            ctx.InvoiceNumber = "RE-2026-0042";
            ctx.InvoiceDateIso = "2026-12-04";
            ctx.DueDateIso = "2026-12-18";
            ctx.InvoiceKind = "Rechnung";
            ctx.FormatLabel = "XRechnung";
            ctx.OrderNumber = "BEST-9001";
            ctx.Currency = "EUR";
            ctx.NetAmount = "1000.00";
            ctx.GrossAmount = "1190.00";
            ctx.PayableAmount = "1190.00";
            ctx.AttachmentName = "rechnung_0042.xml";
            ctx.AttachmentExtension = "xml";
            ctx.AttachmentPosition = "1";
            ctx.SenderName = "Buchhaltung Muster";
            ctx.SenderAddress = "rechnungen@beispiel.invalid";
            ctx.RecipientAddress = "eingang@firma.invalid";
            ctx.ReceivingAccount = "buchhaltung@firma.invalid";
            ctx.Subject = "Rechnung RE-2026-0042";
            ctx.ReceivedAt = "2026-12-04";
            ctx.ValidationResult = "Gueltig";
            return ctx;
        }

        internal static string[] ResolveSubFolderSegments(string subFolderPattern, PlaceholderContext context) {
            if (String.IsNullOrWhiteSpace(subFolderPattern)) {
                return new string[0];
            }
            string rawPattern = subFolderPattern.Trim();
            if (rawPattern.StartsWith(@"\\", StringComparison.Ordinal) ||
                rawPattern.StartsWith("//", StringComparison.Ordinal) ||
                rawPattern.StartsWith("/", StringComparison.Ordinal) ||
                rawPattern.StartsWith(@"\", StringComparison.Ordinal) ||
                DrivePrefixPattern.IsMatch(rawPattern)) {
                throw new ArgumentException("Das Unterordnermuster darf kein absoluter Pfad oder UNC-Pfad sein.", "subFolderPattern");
            }
            if (ContainsLoneSurrogate(rawPattern)) {
                throw new ArgumentException("Das Unterordnermuster enthält ungültige Unicode-Zeichen.", "subFolderPattern");
            }

            string[] rawParts = rawPattern.Split(new char[] { '/', '\\' });
            var map = BuildValueMap(context);
            var segments = new List<string>();
            for (int i = 0; i < rawParts.Length; i++) {
                string rawSegment = rawParts[i].Trim();
                if (rawSegment.Length == 0) continue;
                if (rawSegment == "." || rawSegment == "..") {
                    throw new ArgumentException("Pfadnavigation ('..' oder '.') ist im Unterordnermuster nicht zulässig.", "subFolderPattern");
                }
                if (DrivePrefixPattern.IsMatch(rawSegment)) {
                    throw new ArgumentException("Laufwerksangaben sind im Unterordnermuster nicht zulässig.", "subFolderPattern");
                }

                string expanded = ExpandTokens(rawSegment, map);
                string clean = SanitizeSegment(expanded);
                if (clean.Length == 0) continue;
                clean = ClampAndProtect(clean, MaxSegmentLength, "Ordner");
                segments.Add(clean);
                if (segments.Count > MaxSubFolderDepth) {
                    throw new ArgumentException("Das Unterordnermuster überschreitet die maximale Tiefe von " + MaxSubFolderDepth + ".", "subFolderPattern");
                }
            }
            return segments.ToArray();
        }

        internal static string ResolveFileStem(string fileNamePattern, PlaceholderContext context, string fallbackName) {
            return ResolveFileStem(fileNamePattern, context, fallbackName, MaxFileStemLength);
        }

        internal static string ResolveFileStem(string fileNamePattern, PlaceholderContext context, string fallbackName, int maxLength) {
            if (maxLength < 1) maxLength = 1;
            var map = BuildValueMap(context);
            string stem = "";
            if (!String.IsNullOrWhiteSpace(fileNamePattern)) {
                string expanded = ExpandTokens(fileNamePattern, map);
                stem = SanitizeSegment(expanded);
            }
            if (stem.Length == 0) {
                stem = SanitizeFallbackLeaf(fallbackName);
            }
            if (stem.Length == 0) {
                stem = "Rechnung";
            }
            return ClampAndProtect(stem, maxLength, "Rechnung");
        }

        internal static string ResolveTargetPath(
            string baseFolder,
            string subFolderPattern,
            string fileNamePattern,
            string extension,
            PlaceholderContext context,
            string fallbackName) {
            return ResolveTargetPath(baseFolder, subFolderPattern, fileNamePattern, extension, context, fallbackName, DefaultPathExists);
        }

        internal static string ResolveTargetPath(
            string baseFolder,
            string subFolderPattern,
            string fileNamePattern,
            string extension,
            PlaceholderContext context,
            string fallbackName,
            Func<string, bool> existsPredicate) {
            string normalizedBase = NormalizeLocalBaseFolder(baseFolder);
            string ext = NormalizeExtension(extension);
            string[] segments = ResolveSubFolderSegments(subFolderPattern, context);

            string targetDir = normalizedBase;
            for (int i = 0; i < segments.Length; i++) {
                targetDir = Path.Combine(targetDir, segments[i]);
            }
            string fullTargetDir = NormalizeDirectoryPath(Path.GetFullPath(targetDir));
            EnsureInsideOrEqual(normalizedBase, fullTargetDir);

            bool checkDisk = (existsPredicate == DefaultPathExists);
            if (checkDisk) {
                WorkflowConfigStore.EnsureDirectoryChainSafe(fullTargetDir, false);
            }

            int sepLen = fullTargetDir.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal) ? 0 : 1;
            int maxStemForPath = MaxWindowsPathLength - fullTargetDir.Length - sepLen - ext.Length;
            if (maxStemForPath < 8) {
                throw new PathTooLongException("Der Zielpfad überschreitet die zulässige Pfadlänge von " + MaxWindowsPathLength + " Zeichen.");
            }
            int stemLimit = Math.Min(MaxFileStemLength, maxStemForPath);
            string baseStem = ResolveFileStem(fileNamePattern, context, fallbackName, stemLimit);
            string candidate = Path.Combine(fullTargetDir, baseStem + ext);
            EnsureStrictlyInside(normalizedBase, candidate);
            if (candidate.Length > MaxWindowsPathLength) {
                throw new PathTooLongException("Der Zielpfad überschreitet die zulässige Pfadlänge von " + MaxWindowsPathLength + " Zeichen.");
            }

            if (existsPredicate == null || !existsPredicate(candidate)) {
                return candidate;
            }

            for (int i = 2; i <= MaxCollisionNumber; i++) {
                string suffix = " (" + i.ToString(CultureInfo.InvariantCulture) + ")";
                int allowedStem = stemLimit - suffix.Length;
                if (allowedStem < 1) {
                    throw new PathTooLongException("Der Zielpfad bietet keinen Platz für die Kollisionsnummerierung.");
                }
                string numberedStem = ClampAndProtect(baseStem, allowedStem, "Rechnung");
                string numberedCandidate = Path.Combine(fullTargetDir, numberedStem + suffix + ext);
                EnsureStrictlyInside(normalizedBase, numberedCandidate);
                if (numberedCandidate.Length > MaxWindowsPathLength) {
                    throw new PathTooLongException("Der Zielpfad überschreitet die zulässige Pfadlänge von " + MaxWindowsPathLength + " Zeichen.");
                }
                if (!existsPredicate(numberedCandidate)) {
                    return numberedCandidate;
                }
            }

            throw new IOException("Alle Dateinamensvarianten bis (" + MaxCollisionNumber + ") sind bereits belegt.");
        }

        internal static string BuildPreview(
            string baseFolder,
            string subFolderPattern,
            string fileNamePattern,
            string extension,
            PlaceholderContext context) {
            PlaceholderContext effective = context ?? CreateSampleContext();
            return ResolveTargetPath(
                baseFolder,
                subFolderPattern,
                fileNamePattern,
                extension,
                effective,
                effective.AttachmentName,
                NeverExists);
        }

        private static bool DefaultPathExists(string path) {
            return File.Exists(path) || Directory.Exists(path);
        }

        private static bool NeverExists(string path) {
            return false;
        }

        private static string NormalizeLocalBaseFolder(string baseFolder) {
            if (String.IsNullOrWhiteSpace(baseFolder)) {
                throw new ArgumentException("Der Basisordner fehlt.", "baseFolder");
            }
            string trimmed = baseFolder.Trim();
            if (trimmed.StartsWith(@"\\", StringComparison.Ordinal) ||
                trimmed.StartsWith("//", StringComparison.Ordinal)) {
                throw new ArgumentException("UNC-Pfade sind als Basisordner nicht zulässig.", "baseFolder");
            }
            if (!LocalDriveRootPattern.IsMatch(trimmed)) {
                throw new ArgumentException("Der Basisordner muss ein absoluter lokaler Pfad sein.", "baseFolder");
            }
            if (ContainsLoneSurrogate(trimmed)) {
                throw new ArgumentException("Der Basisordner enthält ungültige Unicode-Zeichen.", "baseFolder");
            }
            string full = Path.GetFullPath(trimmed);
            if (full.StartsWith(@"\\", StringComparison.Ordinal) || !LocalDriveRootPattern.IsMatch(full)) {
                throw new ArgumentException("UNC-Pfade oder relative Laufwerkspfade sind als Basisordner nicht zulässig.", "baseFolder");
            }
            return NormalizeDirectoryPath(full);
        }

        private static string NormalizeDirectoryPath(string fullPath) {
            string root = Path.GetPathRoot(fullPath);
            if (!String.IsNullOrEmpty(root)) {
                string normalizedRoot = root.Replace(Path.AltDirectorySeparatorChar, Path.DirectorySeparatorChar);
                if (!normalizedRoot.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal)) {
                    normalizedRoot = normalizedRoot + Path.DirectorySeparatorChar;
                }
                string candidate = fullPath.Replace(Path.AltDirectorySeparatorChar, Path.DirectorySeparatorChar);
                string trimmed = candidate.TrimEnd(Path.DirectorySeparatorChar);
                string rootTrimmed = normalizedRoot.TrimEnd(Path.DirectorySeparatorChar);
                if (String.Equals(trimmed, rootTrimmed, StringComparison.OrdinalIgnoreCase)) {
                    return normalizedRoot;
                }
                return trimmed;
            }
            return fullPath.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        }

        private static string EnsureTrailingSeparator(string directory) {
            string sep = Path.DirectorySeparatorChar.ToString();
            return directory.EndsWith(sep, StringComparison.Ordinal) ? directory : directory + sep;
        }

        private static string NormalizeExtension(string extension) {
            if (String.IsNullOrWhiteSpace(extension)) return ".xml";
            string trimmed = extension.Trim();
            if (trimmed.StartsWith(".", StringComparison.Ordinal)) trimmed = trimmed.Substring(1);
            if (trimmed.IndexOfAny(new char[] { '/', '\\', ':' }) >= 0 || trimmed.Contains("..")) {
                throw new ArgumentException("Ungültige Dateiendung.", "extension");
            }
            string clean = SanitizeSegment(trimmed);
            if (clean.Length == 0 || clean.Length > 16) {
                throw new ArgumentException("Ungültige Dateiendung.", "extension");
            }
            return "." + clean;
        }

        private static void EnsureInsideOrEqual(string baseFolder, string candidate) {
            string fullBase = NormalizeDirectoryPath(Path.GetFullPath(baseFolder));
            string fullCandidate = NormalizeDirectoryPath(Path.GetFullPath(candidate));
            if (String.Equals(fullBase, fullCandidate, StringComparison.OrdinalIgnoreCase)) return;
            string prefix = EnsureTrailingSeparator(fullBase);
            if (!fullCandidate.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) {
                throw new ArgumentException("Der aufgelöste Zielpfad liegt außerhalb des Basisordners.");
            }
        }

        private static void EnsureStrictlyInside(string baseFolder, string candidate) {
            string fullBase = NormalizeDirectoryPath(Path.GetFullPath(baseFolder));
            string fullCandidate = Path.GetFullPath(candidate);
            string prefix = EnsureTrailingSeparator(fullBase);
            if (!fullCandidate.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) {
                throw new ArgumentException("Der aufgelöste Zielpfad liegt außerhalb des Basisordners.");
            }
        }

        private static Dictionary<string, string> BuildValueMap(PlaceholderContext ctx) {
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            PlaceholderContext c = ctx ?? new PlaceholderContext();
            string invoiceDateNorm = NormalizeDate(c.InvoiceDateIso);
            string dueDateNorm = NormalizeDate(c.DueDateIso);
            string receivedNorm = NormalizeDate(c.ReceivedAt);

            DateTime folderDate;
            bool hasFolderDate = TryParseDate(c.InvoiceDateIso, out folderDate) || TryParseDate(c.ReceivedAt, out folderDate);

            string attachmentName = c.AttachmentName ?? "";
            string leaf = attachmentName;
            int slash = leaf.LastIndexOfAny(new char[] { '/', '\\' });
            if (slash >= 0) leaf = leaf.Substring(slash + 1);
            string stemOnly = leaf;
            string extOnly = c.AttachmentExtension ?? "";
            int dot = leaf.LastIndexOf('.');
            if (dot > 0) {
                stemOnly = leaf.Substring(0, dot);
                if (extOnly.Length == 0) extOnly = leaf.Substring(dot + 1);
            }
            extOnly = extOnly.TrimStart('.');

            map["Lieferant"] = c.SellerName ?? "";
            map["LieferantUStId"] = c.SellerVatId ?? "";
            map["Kaeufer"] = c.BuyerName ?? "";
            map["Kaeuferreferenz"] = c.BuyerReference ?? "";
            map["Rechnungsnummer"] = c.InvoiceNumber ?? "";
            map["Rechnungsdatum"] = invoiceDateNorm;
            map["Faelligkeitsdatum"] = dueDateNorm;
            map["Rechnungsart"] = c.InvoiceKind ?? "";
            map["Format"] = c.FormatLabel ?? "";
            map["Bestellnummer"] = c.OrderNumber ?? "";
            map["Waehrung"] = c.Currency ?? "";
            map["Nettobetrag"] = c.NetAmount ?? "";
            map["Bruttobetrag"] = c.GrossAmount ?? "";
            map["Zahlbetrag"] = c.PayableAmount ?? "";
            map["Pruefergebnis"] = c.ValidationResult ?? "";

            map["Dateiname"] = stemOnly;
            map["Dateiendung"] = extOnly;
            map["Anlagenposition"] = c.AttachmentPosition ?? "";

            map["Absendername"] = c.SenderName ?? "";
            map["Absenderadresse"] = c.SenderAddress ?? "";
            map["Empfaengeradresse"] = c.RecipientAddress ?? "";
            map["Postfach"] = c.ReceivingAccount ?? "";
            map["Betreff"] = c.Subject ?? "";
            map["Empfangsdatum"] = receivedNorm;

            if (hasFolderDate) {
                int quarter = ((folderDate.Month - 1) / 3) + 1;
                map["Jahr"] = folderDate.ToString("yyyy", CultureInfo.InvariantCulture);
                map["Monat"] = folderDate.ToString("MM", CultureInfo.InvariantCulture);
                map["Tag"] = folderDate.ToString("dd", CultureInfo.InvariantCulture);
                map["Quartal"] = "Q" + quarter.ToString(CultureInfo.InvariantCulture);
                map["JahrMonat"] = folderDate.ToString("yyyy-MM", CultureInfo.InvariantCulture);
            } else {
                map["Jahr"] = "";
                map["Monat"] = "";
                map["Tag"] = "";
                map["Quartal"] = "";
                map["JahrMonat"] = "";
            }
            return map;
        }

        private static string ExpandTokens(string template, Dictionary<string, string> values) {
            return TokenPattern.Replace(template, delegate(Match match) {
                string key = match.Groups[1].Value;
                string value;
                if (values.TryGetValue(key, out value)) {
                    return value ?? "";
                }
                return "";
            });
        }

        private static bool TryParseDate(string raw, out DateTime parsed) {
            parsed = DateTime.MinValue;
            if (String.IsNullOrWhiteSpace(raw)) return false;
            string trimmed = raw.Trim();
            if (DateTime.TryParseExact(trimmed, DateFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out parsed)) {
                return true;
            }
            if (trimmed.Length >= 10) {
                string firstTen = trimmed.Substring(0, 10);
                if (DateTime.TryParseExact(firstTen, new string[] { "yyyy-MM-dd", "dd.MM.yyyy" }, CultureInfo.InvariantCulture, DateTimeStyles.None, out parsed)) {
                    return true;
                }
            }
            return false;
        }

        private static string NormalizeDate(string raw) {
            DateTime parsed;
            if (TryParseDate(raw, out parsed)) {
                return parsed.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
            }
            return raw ?? "";
        }

        private static string SanitizeFallbackLeaf(string fallbackName) {
            if (String.IsNullOrWhiteSpace(fallbackName)) return "";
            string leaf = fallbackName;
            int slash = leaf.LastIndexOfAny(new char[] { '/', '\\' });
            if (slash >= 0) leaf = leaf.Substring(slash + 1);
            int dot = leaf.LastIndexOf('.');
            if (dot > 0) leaf = leaf.Substring(0, dot);
            return SanitizeSegment(leaf);
        }

        private static bool ContainsLoneSurrogate(string value) {
            if (String.IsNullOrEmpty(value)) return false;
            for (int i = 0; i < value.Length; i++) {
                char c = value[i];
                if (Char.IsHighSurrogate(c)) {
                    if (i + 1 < value.Length && Char.IsLowSurrogate(value[i + 1])) {
                        i++;
                        continue;
                    }
                    return true;
                }
                if (Char.IsLowSurrogate(c)) {
                    return true;
                }
            }
            return false;
        }

        private static string SanitizeSegment(string raw) {
            if (String.IsNullOrWhiteSpace(raw)) return "";
            var sb = new StringBuilder(raw.Length);
            bool prevUnderscore = false;
            bool prevSpace = false;
            for (int i = 0; i < raw.Length; i++) {
                char ch = raw[i];
                if (Char.IsHighSurrogate(ch)) {
                    if (i + 1 < raw.Length && Char.IsLowSurrogate(raw[i + 1])) {
                        sb.Append(ch);
                        sb.Append(raw[i + 1]);
                        i++;
                        prevUnderscore = false;
                        prevSpace = false;
                    } else if (!prevUnderscore) {
                        sb.Append('_');
                        prevUnderscore = true;
                        prevSpace = false;
                    }
                    continue;
                }
                if (Char.IsLowSurrogate(ch)) {
                    if (!prevUnderscore) {
                        sb.Append('_');
                        prevUnderscore = true;
                        prevSpace = false;
                    }
                    continue;
                }
                UnicodeCategory cat = Char.GetUnicodeCategory(ch);
                if (InvalidChars.Contains(ch) ||
                    Char.IsControl(ch) ||
                    cat == UnicodeCategory.Format ||
                    cat == UnicodeCategory.LineSeparator ||
                    cat == UnicodeCategory.ParagraphSeparator) {
                    if (!prevUnderscore) {
                        sb.Append('_');
                        prevUnderscore = true;
                        prevSpace = false;
                    }
                    continue;
                }
                if (Char.IsWhiteSpace(ch)) {
                    if (!prevSpace && !prevUnderscore && sb.Length > 0) {
                        sb.Append(' ');
                        prevSpace = true;
                    }
                    continue;
                }
                sb.Append(ch);
                prevUnderscore = (ch == '_');
                prevSpace = false;
            }
            string clean = sb.ToString();
            while (clean.Contains("..")) {
                clean = clean.Replace("..", "_");
            }
            clean = clean.Trim(' ', '.', '_');
            return clean == "." ? "" : clean;
        }

        private static string ClampAndProtect(string value, int maxLength, string fallback) {
            if (maxLength < 1) maxLength = 1;
            string result = TruncateSafe(value, maxLength);
            result = result.Trim(' ', '.', '_');
            if (result.Length == 0 || result == ".") {
                result = TruncateSafe(fallback, maxLength);
            }
            if (IsReservedWindowsName(result)) {
                string prefixed = "_" + result;
                prefixed = TruncateSafe(prefixed, maxLength);
                prefixed = prefixed.TrimEnd(' ', '.', '_');
                result = (prefixed.Length > 0 && !IsReservedWindowsName(prefixed))
                    ? prefixed
                    : TruncateSafe(fallback, maxLength);
            }
            return result;
        }

        private static string TruncateSafe(string value, int maxLength) {
            if (String.IsNullOrEmpty(value) || value.Length <= maxLength) return value ?? "";
            int len = maxLength;
            if (len > 0 && Char.IsHighSurrogate(value[len - 1])) {
                len--;
            }
            return len > 0 ? value.Substring(0, len) : "";
        }

        private static bool IsReservedWindowsName(string name) {
            return !String.IsNullOrEmpty(name) && ReservedDevicePattern.IsMatch(name);
        }
    }
}
