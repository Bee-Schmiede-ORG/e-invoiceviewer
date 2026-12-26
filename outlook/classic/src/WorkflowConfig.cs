using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Text.RegularExpressions;
#if !NETCOREAPP
using Microsoft.Win32;
#endif

namespace EInvoiceViewer.OutlookClassic {
    [DataContract]
    internal sealed class ValidationCriteria {
        [DataMember]
        public bool TreatWarningsAsErrors { get; set; }

        [DataMember]
        public bool TreatBasicProfilesAsErrors { get; set; }

        [DataMember]
        public bool TreatUnsupportedAsErrors { get; set; }

        [DataMember]
        public List<string> IgnoredRuleIds { get; set; }

        public ValidationCriteria() {
            IgnoredRuleIds = new List<string>();
        }

        internal void EnsureDefaults() {
            if (IgnoredRuleIds == null) {
                IgnoredRuleIds = new List<string>();
                return;
            }
            var cleaned = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < IgnoredRuleIds.Count; i++) {
                string raw = IgnoredRuleIds[i];
                if (raw == null) continue;
                string trimmed = raw.Trim();
                if (trimmed.Length == 0 || trimmed.Length > 120) continue;
                if (seen.Add(trimmed)) cleaned.Add(trimmed);
            }
            IgnoredRuleIds = cleaned;
        }

        internal ValidationCriteria Clone() {
            EnsureDefaults();
            var copy = new ValidationCriteria();
            copy.TreatWarningsAsErrors = TreatWarningsAsErrors;
            copy.TreatBasicProfilesAsErrors = TreatBasicProfilesAsErrors;
            copy.TreatUnsupportedAsErrors = TreatUnsupportedAsErrors;
            copy.IgnoredRuleIds = new List<string>(IgnoredRuleIds);
            return copy;
        }
    }

    [DataContract]
    internal sealed class StorageTemplate {
        public const string DefaultFileNamePattern = "{Rechnungsdatum}_{Lieferant}_{Rechnungsnummer}";

        [DataMember]
        public bool Enabled { get; set; }

        [DataMember]
        public string FolderPath { get; set; }

        [DataMember]
        public string SubFolderPattern { get; set; }

        [DataMember]
        public string FileNamePattern { get; set; }

        [DataMember]
        public bool SaveValidationReportPdf { get; set; }

        [DataMember]
        public bool SaveDataVisualizationPdf { get; set; }

        [DataMember]
        public bool SaveEmbeddedZugferdXml { get; set; }

        public StorageTemplate() {
            FolderPath = "";
            SubFolderPattern = "";
            FileNamePattern = DefaultFileNamePattern;
        }

        internal void EnsureDefaults() {
            if (FolderPath == null) FolderPath = "";
            if (SubFolderPattern == null) SubFolderPattern = "";
            if (FileNamePattern == null) FileNamePattern = DefaultFileNamePattern;
        }

        internal StorageTemplate Clone() {
            EnsureDefaults();
            var copy = new StorageTemplate();
            copy.Enabled = Enabled;
            copy.FolderPath = FolderPath;
            copy.SubFolderPattern = SubFolderPattern;
            copy.FileNamePattern = FileNamePattern;
            copy.SaveValidationReportPdf = SaveValidationReportPdf;
            copy.SaveDataVisualizationPdf = SaveDataVisualizationPdf;
            copy.SaveEmbeddedZugferdXml = SaveEmbeddedZugferdXml;
            return copy;
        }
    }

    [DataContract]
    internal sealed class MailStorageOptions {
        [DataMember]
        public bool Enabled { get; set; }

        [DataMember]
        public string FolderPath { get; set; }

        [DataMember]
        public string SubFolderPattern { get; set; }

        [DataMember]
        public string FileNamePattern { get; set; }

        [DataMember]
        public bool SaveAsMsg { get; set; }

        [DataMember]
        public bool SaveAsPdf { get; set; }

        [DataMember]
        public bool EmbedAttachmentsInPdf { get; set; }

        public MailStorageOptions() {
            FolderPath = "";
            SubFolderPattern = "";
            FileNamePattern = "";
        }

        internal void EnsureDefaults() {
            if (FolderPath == null) FolderPath = "";
            if (SubFolderPattern == null) SubFolderPattern = "";
            if (FileNamePattern == null) FileNamePattern = "";
        }

        internal MailStorageOptions Clone() {
            EnsureDefaults();
            var copy = new MailStorageOptions();
            copy.Enabled = Enabled;
            copy.FolderPath = FolderPath;
            copy.SubFolderPattern = SubFolderPattern;
            copy.FileNamePattern = FileNamePattern;
            copy.SaveAsMsg = SaveAsMsg;
            copy.SaveAsPdf = SaveAsPdf;
            copy.EmbedAttachmentsInPdf = EmbedAttachmentsInPdf;
            return copy;
        }
    }

    [DataContract]
    internal sealed class CaseActions {
        [DataMember]
        public StorageTemplate SaveInvoice { get; set; }

        [DataMember]
        public MailStorageOptions SaveMail { get; set; }

        [DataMember]
        public bool AssignCategory { get; set; }

        [DataMember]
        public string CategoryName { get; set; }

        [DataMember]
        public bool MoveToOutlookFolder { get; set; }

        [DataMember]
        public string MoveTargetFolderPath { get; set; }

        [DataMember]
        public string MoveTargetEntryId { get; set; }

        [DataMember]
        public string MoveTargetStoreId { get; set; }

        [DataMember]
        public bool WriteResultToMail { get; set; }

        [DataMember]
        public bool WriteResultWithDetails { get; set; }

        [DataMember]
        public bool ForwardMail { get; set; }

        [DataMember]
        public bool ForwardToDatev { get; set; }

        [DataMember]
        public string ForwardAddress { get; set; }

        [DataMember]
        public bool SendNotification { get; set; }

        [DataMember]
        public string NotificationAddress { get; set; }

        [DataMember]
        public bool NotificationWithReports { get; set; }

        public CaseActions() {
            SaveInvoice = new StorageTemplate();
            SaveMail = new MailStorageOptions();
            CategoryName = "";
            MoveTargetFolderPath = "";
            MoveTargetEntryId = "";
            MoveTargetStoreId = "";
            ForwardAddress = "";
            NotificationAddress = "";
        }

        internal void EnsureDefaults() {
            if (SaveInvoice == null) SaveInvoice = new StorageTemplate();
            SaveInvoice.EnsureDefaults();
            if (SaveMail == null) SaveMail = new MailStorageOptions();
            SaveMail.EnsureDefaults();
            if (CategoryName == null) CategoryName = "";
            if (MoveTargetFolderPath == null) MoveTargetFolderPath = "";
            if (MoveTargetEntryId == null) MoveTargetEntryId = "";
            if (MoveTargetStoreId == null) MoveTargetStoreId = "";
            if (ForwardAddress == null) ForwardAddress = "";
            if (NotificationAddress == null) NotificationAddress = "";
        }

        internal CaseActions Clone() {
            EnsureDefaults();
            var copy = new CaseActions();
            copy.SaveInvoice = SaveInvoice.Clone();
            copy.SaveMail = SaveMail.Clone();
            copy.AssignCategory = AssignCategory;
            copy.CategoryName = CategoryName;
            copy.MoveToOutlookFolder = MoveToOutlookFolder;
            copy.MoveTargetFolderPath = MoveTargetFolderPath;
            copy.MoveTargetEntryId = MoveTargetEntryId;
            copy.MoveTargetStoreId = MoveTargetStoreId;
            copy.WriteResultToMail = WriteResultToMail;
            copy.WriteResultWithDetails = WriteResultWithDetails;
            copy.ForwardMail = ForwardMail;
            copy.ForwardToDatev = ForwardToDatev;
            copy.ForwardAddress = ForwardAddress;
            copy.SendNotification = SendNotification;
            copy.NotificationAddress = NotificationAddress;
            copy.NotificationWithReports = NotificationWithReports;
            return copy;
        }
    }

    [DataContract]
    internal sealed class MailboxProfile {
        [DataMember]
        public string Id { get; set; }

        [DataMember]
        public string Name { get; set; }

        [DataMember]
        public string StoreId { get; set; }

        [DataMember]
        public string AccountSmtp { get; set; }

        [DataMember]
        public bool AllMailboxes { get; set; }

        [DataMember]
        public string RecipientAddressFilter { get; set; }

        [DataMember]
        public bool AutomaticMonitoring { get; set; }

        [DataMember]
        public CaseActions ValidActions { get; set; }

        [DataMember]
        public CaseActions InvalidActions { get; set; }

        [DataMember]
        public CaseActions NoInvoiceActions { get; set; }

        public MailboxProfile() {
            Id = "";
            Name = "";
            StoreId = "";
            AccountSmtp = "";
            RecipientAddressFilter = "";
            AutomaticMonitoring = false;
            ValidActions = new CaseActions();
            InvalidActions = new CaseActions();
            NoInvoiceActions = new CaseActions();
        }

        internal void EnsureDefaults() {
            if (Id == null) Id = "";
            if (Name == null) Name = "";
            if (StoreId == null) StoreId = "";
            if (AccountSmtp == null) AccountSmtp = "";
            if (RecipientAddressFilter == null) RecipientAddressFilter = "";
            if (ValidActions == null) ValidActions = new CaseActions();
            ValidActions.EnsureDefaults();
            if (InvalidActions == null) InvalidActions = new CaseActions();
            InvalidActions.EnsureDefaults();
            if (NoInvoiceActions == null) NoInvoiceActions = new CaseActions();
            NoInvoiceActions.EnsureDefaults();
        }

        internal MailboxProfile Clone() {
            EnsureDefaults();
            var copy = new MailboxProfile();
            copy.Id = Id;
            copy.Name = Name;
            copy.StoreId = StoreId;
            copy.AccountSmtp = AccountSmtp;
            copy.AllMailboxes = AllMailboxes;
            copy.RecipientAddressFilter = RecipientAddressFilter;
            copy.AutomaticMonitoring = AutomaticMonitoring;
            copy.ValidActions = ValidActions.Clone();
            copy.InvalidActions = InvalidActions.Clone();
            copy.NoInvoiceActions = NoInvoiceActions.Clone();
            return copy;
        }
    }

    [DataContract]
    internal sealed class WorkflowSettings {
        public const int CurrentSchemaVersion = 1;

        [DataMember]
        public int SchemaVersion { get; set; }

        [DataMember]
        public string DatevAddress { get; set; }

        public const int OutgoingCheckOff = 0;
        public const int OutgoingCheckOnErrors = 1;
        public const int OutgoingCheckOnErrorsAndWarnings = 2;

        [DataMember]
        public bool ExpertMode { get; set; }

        [DataMember(IsRequired = false, EmitDefaultValue = true)]
        public int OutgoingCheckMode { get; set; }

        [DataMember]
        public ValidationCriteria Criteria { get; set; }

        [DataMember]
        public StorageTemplate DefaultStorage { get; set; }

        [DataMember]
        public List<MailboxProfile> Mailboxes { get; set; }

        public WorkflowSettings() {
            SchemaVersion = CurrentSchemaVersion;
            DatevAddress = "";
            ExpertMode = false;
            OutgoingCheckMode = OutgoingCheckOff;
            Criteria = new ValidationCriteria();
            DefaultStorage = new StorageTemplate();
            Mailboxes = new List<MailboxProfile>();
        }

        internal void EnsureDefaults() {
            if (SchemaVersion <= 0) SchemaVersion = CurrentSchemaVersion;
            if (DatevAddress == null) DatevAddress = "";
            if (OutgoingCheckMode < OutgoingCheckOff || OutgoingCheckMode > OutgoingCheckOnErrorsAndWarnings) {
                OutgoingCheckMode = OutgoingCheckOff;
            }
            if (Criteria == null) Criteria = new ValidationCriteria();
            Criteria.EnsureDefaults();
            if (DefaultStorage == null) DefaultStorage = new StorageTemplate();
            DefaultStorage.EnsureDefaults();
            if (Mailboxes == null) {
                Mailboxes = new List<MailboxProfile>();
            } else {
                var cleaned = new List<MailboxProfile>();
                for (int i = 0; i < Mailboxes.Count; i++) {
                    MailboxProfile item = Mailboxes[i];
                    if (item == null) continue;
                    item.EnsureDefaults();
                    cleaned.Add(item);
                }
                Mailboxes = cleaned;
            }
        }

        internal WorkflowSettings Clone() {
            EnsureDefaults();
            var copy = new WorkflowSettings();
            copy.SchemaVersion = SchemaVersion;
            copy.DatevAddress = DatevAddress;
            copy.ExpertMode = ExpertMode;
            copy.OutgoingCheckMode = OutgoingCheckMode;
            copy.Criteria = Criteria.Clone();
            copy.DefaultStorage = DefaultStorage.Clone();
            copy.Mailboxes = new List<MailboxProfile>(Mailboxes.Count);
            for (int i = 0; i < Mailboxes.Count; i++) {
                copy.Mailboxes.Add(Mailboxes[i].Clone());
            }
            return copy;
        }
    }

    internal static class WorkflowConfigStore {
        internal const int MaxSettingsBytes = 1024 * 1024;
        internal const string LegacyRegistryKey = @"Software\BEE-SCHMIEDE\E-Rechnung\Ablage";

        private static readonly object Sync = new object();

        internal static string SettingsDirectory {
            get {
                return Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "BeeSchmiede",
                    "EInvoiceViewer");
            }
        }

        internal static string SettingsPath {
            get {
                return Path.Combine(SettingsDirectory, "workflow-settings.json");
            }
        }

        internal static WorkflowSettings Load() {
            return Load(SettingsPath, true);
        }

        internal static WorkflowSettings Load(string path) {
            return Load(path, false);
        }

        internal static WorkflowSettings Load(string path, bool allowLegacyMigration) {
            string fullPath = ValidateFilePath(path, false);
            lock (Sync) {
                if (!File.Exists(fullPath)) {
                    var defaults = new WorkflowSettings();
                    if (allowLegacyMigration) {
                        TryMigrateLegacyRegistry(defaults);
                    }
                    return defaults;
                }
                return ReadFromValidatedPath(fullPath);
            }
        }

        internal static void Save(WorkflowSettings settings) {
            Save(settings, SettingsPath);
        }

        internal static void Save(WorkflowSettings settings, string path) {
            if (settings == null) throw new ArgumentNullException("settings");
            WorkflowSettings normalized = settings.Clone();
            if (normalized.SchemaVersion > WorkflowSettings.CurrentSchemaVersion) {
                throw new InvalidDataException("Die Konfigurationsversion wird nicht unterstützt.");
            }
            normalized.SchemaVersion = WorkflowSettings.CurrentSchemaVersion;
            byte[] payload = SerializeJson(normalized, MaxSettingsBytes);
            string fullPath = ValidateFilePath(path, true);
            lock (Sync) {
                AtomicWriteBytes(fullPath, payload);
            }
        }

        internal static void ExportToFile(WorkflowSettings settings, string destinationPath) {
            Save(settings, destinationPath);
        }

        internal static WorkflowSettings ImportFromFile(string sourcePath) {
            string fullPath = ValidateFilePath(sourcePath, false);
            lock (Sync) {
                if (!File.Exists(fullPath)) {
                    throw new FileNotFoundException("Die Konfigurationsdatei wurde nicht gefunden.", fullPath);
                }
                return ReadFromValidatedPath(fullPath);
            }
        }

        internal static bool ApplyLegacyMigration(WorkflowSettings settings, string folder, int pattern) {
            if (settings == null) throw new ArgumentNullException("settings");
            settings.EnsureDefaults();
            bool changed = false;
            if (!String.IsNullOrWhiteSpace(folder)) {
                settings.DefaultStorage.FolderPath = folder.Trim();
                changed = true;
            }
            string mappedPattern = MapLegacyPattern(pattern);
            if (!String.IsNullOrEmpty(mappedPattern)) {
                settings.DefaultStorage.FileNamePattern = mappedPattern;
                if (pattern != 0) changed = true;
            }
            return changed;
        }

        internal static string MapLegacyPattern(int pattern) {
            switch (pattern) {
                case 1: return "{Lieferant}_{Rechnungsnummer}";
                case 2: return "{Dateiname}";
                default: return StorageTemplate.DefaultFileNamePattern;
            }
        }

        private static void TryMigrateLegacyRegistry(WorkflowSettings settings) {
#if !NETCOREAPP
            if (Environment.OSVersion.Platform != PlatformID.Win32NT) return;
            try {
                object rawFolder = Registry.GetValue(@"HKEY_CURRENT_USER\" + LegacyRegistryKey, "Ordner", "");
                object rawPattern = Registry.GetValue(@"HKEY_CURRENT_USER\" + LegacyRegistryKey, "Namensschema", 0);
                string folder = rawFolder as string;
                int pattern = 0;
                if (rawPattern is int) {
                    int candidate = (int)rawPattern;
                    if (candidate >= 0 && candidate <= 2) pattern = candidate;
                }
                ApplyLegacyMigration(settings, folder, pattern);
            } catch (Exception ex) {
                if (!(ex is UnauthorizedAccessException) && !(ex is IOException) &&
                    !(ex is System.Security.SecurityException) && !(ex is ArgumentException)) {
                    throw;
                }
            }
#endif
        }

        private static WorkflowSettings ReadFromValidatedPath(string fullPath) {
            EnsureNotReparsePoint(fullPath);
            byte[] bytes = ReadBoundedBytes(fullPath, MaxSettingsBytes);
            if (bytes.Length == 0) {
                throw new InvalidDataException("Die Konfigurationsdatei ist leer.");
            }
            WorkflowSettings loaded = DeserializeJson<WorkflowSettings>(bytes);
            if (loaded == null) {
                throw new InvalidDataException("Die Konfigurationsdatei enthält keine gültigen Einstellungen.");
            }
            if (loaded.SchemaVersion < 0 || loaded.SchemaVersion > WorkflowSettings.CurrentSchemaVersion) {
                throw new InvalidDataException("Die Konfigurationsversion wird nicht unterstützt.");
            }
            loaded.EnsureDefaults();
            return loaded;
        }

        internal static string ValidateFilePath(string path, bool ensureParentDirectory) {
            if (String.IsNullOrWhiteSpace(path)) {
                throw new ArgumentException("Dateipfad fehlt.", "path");
            }
            string fullPath = Path.GetFullPath(path);
            string dir = Path.GetDirectoryName(fullPath);
            if (String.IsNullOrWhiteSpace(dir)) {
                throw new ArgumentException("Zielordner fehlt.", "path");
            }
            EnsureDirectoryChainSafe(dir, ensureParentDirectory);
            if (File.Exists(fullPath) || Directory.Exists(fullPath)) {
                EnsureNotReparsePoint(fullPath);
            }
            return fullPath;
        }

        internal static void EnsureDirectoryChainSafe(string directory, bool createIfMissing) {
            string fullDir = Path.GetFullPath(directory);
            string root = Path.GetPathRoot(fullDir);
            string current = fullDir;
            var toCheck = new List<string>();
            while (!String.IsNullOrEmpty(current)) {
                toCheck.Add(current);
                if (!String.IsNullOrEmpty(root) && String.Equals(current, root, StringComparison.OrdinalIgnoreCase)) {
                    break;
                }
                string parent = Path.GetDirectoryName(current);
                if (String.Equals(parent, current, StringComparison.OrdinalIgnoreCase)) break;
                current = parent;
            }
            for (int i = toCheck.Count - 1; i >= 0; i--) {
                if (Directory.Exists(toCheck[i])) {
                    EnsureNotReparsePoint(toCheck[i]);
                }
            }
            if (createIfMissing && !Directory.Exists(fullDir)) {
                Directory.CreateDirectory(fullDir);
                EnsureNotReparsePoint(fullDir);
            }
        }

        internal static void EnsureNotReparsePoint(string path) {
            FileAttributes attrs = File.GetAttributes(path);
            if ((attrs & FileAttributes.ReparsePoint) != 0) {
                throw new IOException("Umgeleitete Dateien oder Ordner (Reparse Points) werden nicht akzeptiert.");
            }
        }

        internal static byte[] ReadBoundedBytes(string fullPath, int maxBytes) {
            using (var stream = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.Read)) {
                if (stream.Length > maxBytes) {
                    throw new InvalidDataException("Die Datei überschreitet das zulässige Größenlimit.");
                }
                using (var buffer = new MemoryStream()) {
                    byte[] chunk = new byte[8192];
                    int total = 0;
                    int read;
                    while ((read = stream.Read(chunk, 0, chunk.Length)) > 0) {
                        total += read;
                        if (total > maxBytes) {
                            throw new InvalidDataException("Die Datei überschreitet das zulässige Größenlimit.");
                        }
                        buffer.Write(chunk, 0, read);
                    }
                    return buffer.ToArray();
                }
            }
        }

        internal static byte[] SerializeJson<T>(T value, int maxBytes) {
            var serializer = new DataContractJsonSerializer(typeof(T));
            using (var ms = new MemoryStream()) {
                serializer.WriteObject(ms, value);
                if (ms.Length > maxBytes) {
                    throw new InvalidDataException("Die serialisierten Daten überschreiten das zulässige Größenlimit.");
                }
                return ms.ToArray();
            }
        }

        internal static T DeserializeJson<T>(byte[] bytes) where T : class {
            var serializer = new DataContractJsonSerializer(typeof(T));
            using (var ms = new MemoryStream(bytes, false)) {
                try {
                    return serializer.ReadObject(ms) as T;
                } catch (SerializationException ex) {
                    throw new InvalidDataException("Die JSON-Datei konnte nicht gelesen werden.", ex);
#if OUTLOOK_ADDIN
                } catch (Exception ex) {
                    if (String.Equals(ex.GetType().FullName, "System.Xml.XmlException", StringComparison.Ordinal)) {
                        throw new InvalidDataException("Die JSON-Datei ist beschädigt.", ex);
                    }
                    throw;
                }
#else
                } catch (System.Xml.XmlException ex) {
                    throw new InvalidDataException("Die JSON-Datei ist beschädigt.", ex);
                }
#endif
            }
        }

        internal static void AtomicWriteBytes(string fullPath, byte[] payload) {
            string dir = Path.GetDirectoryName(fullPath);
            EnsureDirectoryChainSafe(dir, true);
            string tempPath = Path.Combine(dir, ".bs-tmp-" + Guid.NewGuid().ToString("N"));
            try {
                using (var stream = new FileStream(tempPath, FileMode.CreateNew, FileAccess.Write, FileShare.None)) {
                    stream.Write(payload, 0, payload.Length);
                    stream.Flush(true);
                }
                const int maxAttempts = 6;
                for (int attempt = 1; attempt <= maxAttempts; attempt++) {
                    try {
                        if (File.Exists(fullPath)) {
                            EnsureNotReparsePoint(fullPath);
                            try {
                                File.Replace(tempPath, fullPath, null);
                            } catch (FileNotFoundException) {
                                File.Move(tempPath, fullPath);
                            }
                        } else {
                            File.Move(tempPath, fullPath);
                        }
                        break;
                    } catch (IOException) {
                        if (attempt == maxAttempts) throw;
                        System.Threading.Thread.Sleep(25 * attempt);
                    } catch (UnauthorizedAccessException) {
                        if (attempt == maxAttempts) throw;
                        System.Threading.Thread.Sleep(25 * attempt);
                    }
                }
            } finally {
                if (File.Exists(tempPath)) {
                    try { File.Delete(tempPath); } catch (IOException) { } catch (UnauthorizedAccessException) { }
                }
            }
        }
    }

    internal enum WorkflowDecisionKind {
        Valid,
        ValidWithWarnings,
        Invalid,
        NotValidatable,
        NoInvoice
    }

#if !OUTLOOK_ADDIN
    internal sealed class WorkflowDecision {
        internal readonly WorkflowDecisionKind Kind;
        internal readonly CheckStatus? OriginalStatus;
        internal readonly int EffectiveErrorCount;
        internal readonly int EffectiveWarningCount;
        internal readonly int EffectiveHintCount;
        internal readonly int IgnoredFindingCount;
        internal readonly bool IsBasicProfile;
        internal readonly bool IsUnsupportedProfile;
        internal readonly IList<string> Reasons;

        internal WorkflowDecision(
            WorkflowDecisionKind kind,
            CheckStatus? originalStatus,
            int effectiveErrorCount,
            int effectiveWarningCount,
            int effectiveHintCount,
            int ignoredFindingCount,
            bool isBasicProfile,
            bool isUnsupportedProfile,
            IList<string> reasons) {
            Kind = kind;
            OriginalStatus = originalStatus;
            EffectiveErrorCount = effectiveErrorCount;
            EffectiveWarningCount = effectiveWarningCount;
            EffectiveHintCount = effectiveHintCount;
            IgnoredFindingCount = ignoredFindingCount;
            IsBasicProfile = isBasicProfile;
            IsUnsupportedProfile = isUnsupportedProfile;
            Reasons = new List<string>(reasons ?? new string[0]).AsReadOnly();
        }

        internal string Summary {
            get {
                switch (Kind) {
                    case WorkflowDecisionKind.Valid: return "Gültig";
                    case WorkflowDecisionKind.ValidWithWarnings: return "Gültig mit Warnungen";
                    case WorkflowDecisionKind.Invalid: return "Ungültig";
                    case WorkflowDecisionKind.NotValidatable: return "Nicht prüfbar";
                    default: return "Keine E-Rechnung";
                }
            }
        }
    }

    internal static class ValidationDecisionEvaluator {
        private static readonly Regex BasicProfileRegex =
            new Regex(@"\b(MINIMUM|BASIC\s+WL|BASIC)\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        internal static WorkflowDecision Evaluate(CheckReport report, ValidationCriteria criteria) {
            var reasons = new List<string>();
            if (report == null) {
                reasons.Add("Es wurde keine prüfbare E-Rechnung erkannt.");
                return new WorkflowDecision(
                    WorkflowDecisionKind.NoInvoice,
                    null,
                    0,
                    0,
                    0,
                    0,
                    false,
                    false,
                    reasons);
            }

            var ignored = BuildIgnoredSet(criteria);
            string profile = report.Profile ?? "";
            string details = report.Details ?? "";
            bool isBasicProfile = HybridXmlResult.IsRestrictedReport(report) || BasicProfileRegex.IsMatch(profile);
            bool isUnsupportedProfile = IsUnsupportedProfileText(profile, details, report.Status);

            int totalFindingErrors = 0;
            int totalFindingWarnings = 0;
            int totalFindingHints = 0;
            int effectiveErrors = 0;
            int effectiveWarnings = 0;
            int effectiveHints = 0;
            int ignoredCount = 0;
            int ignoredErrorCount = 0;

            if (report.Findings != null) {
                for (int i = 0; i < report.Findings.Count; i++) {
                    ValidationFinding finding = report.Findings[i];
                    if (finding == null) continue;
                    string level = finding.GermanLevel;
                    bool isError = String.Equals(level, "Fehler", StringComparison.Ordinal);
                    bool isWarning = String.Equals(level, "Warnung", StringComparison.Ordinal);

                    if (isError) totalFindingErrors++;
                    else if (isWarning) totalFindingWarnings++;
                    else totalFindingHints++;

                    string ruleId = (finding.Rule ?? "").Trim();
                    if (ruleId.Length > 0 && ignored.Contains(ruleId)) {
                        ignoredCount++;
                        if (isError) ignoredErrorCount++;
                        continue;
                    }

                    if (isError) effectiveErrors++;
                    else if (isWarning) effectiveWarnings++;
                    else effectiveHints++;
                }
            }

            int uncapturedErrors = Math.Max(0, report.ErrorCount - totalFindingErrors);
            int uncapturedWarnings = Math.Max(0, report.WarningCount - totalFindingWarnings);
            int uncapturedHints = Math.Max(0, report.HintCount - totalFindingHints);
            effectiveErrors += uncapturedErrors;
            effectiveWarnings += uncapturedWarnings;
            effectiveHints += uncapturedHints;

            bool treatWarningsAsErrors = criteria != null && criteria.TreatWarningsAsErrors;
            bool treatBasicAsErrors = criteria != null && criteria.TreatBasicProfilesAsErrors;
            bool treatUnsupportedAsErrors = criteria != null && criteria.TreatUnsupportedAsErrors;
            bool containerFailed = report.ContainerStatus.HasValue && report.ContainerStatus.Value == CheckStatus.Invalid;

            WorkflowDecisionKind kind;
            if (report.Status == CheckStatus.NotChecked || report.Status == CheckStatus.Technical) {
                if (isUnsupportedProfile && treatUnsupportedAsErrors) {
                    kind = WorkflowDecisionKind.Invalid;
                    reasons.Add("Das nicht unterstützte Rechnungsprofil wird gemäß den Prüfkriterien als ungültig eingestuft.");
                } else {
                    kind = WorkflowDecisionKind.NotValidatable;
                    reasons.Add(report.Status == CheckStatus.Technical
                        ? "Die formale Prüfung konnte technisch nicht abgeschlossen werden."
                        : "Es wurde keine formale Prüfung durchgeführt.");
                }
            } else if (report.Status == CheckStatus.Invalid) {
                if (effectiveErrors > 0) {
                    kind = WorkflowDecisionKind.Invalid;
                    reasons.Add("Die Prüfung meldete " + effectiveErrors + " Fehler.");
                } else if (ignoredErrorCount > 0 && !report.FindingsTruncated && !containerFailed) {
                    if (effectiveWarnings > 0) {
                        if (treatWarningsAsErrors) {
                            kind = WorkflowDecisionKind.Invalid;
                            reasons.Add("Alle gemeldeten Fehler wurden ignoriert, verbleibende Warnungen (" + effectiveWarnings + ") werden jedoch als Fehler gewertet.");
                        } else {
                            kind = WorkflowDecisionKind.ValidWithWarnings;
                            reasons.Add("Alle gemeldeten Fehler wurden per Ignorierliste ausgeklammert; es verbleiben " + effectiveWarnings + " Warnung(en).");
                        }
                    } else {
                        kind = WorkflowDecisionKind.Valid;
                        reasons.Add("Alle gemeldeten Fehler wurden per Ignorierliste ausgeklammert.");
                    }
                } else {
                    kind = WorkflowDecisionKind.Invalid;
                    reasons.Add(containerFailed
                        ? "Der PDF/A- bzw. Hybridcontainer wurde als ungültig eingestuft."
                        : "Der Prüfbericht weist die Rechnung als ungültig aus.");
                }
            } else {
                if (effectiveErrors > 0) {
                    kind = WorkflowDecisionKind.Invalid;
                    reasons.Add("Der Prüfbericht enthält " + effectiveErrors + " Fehler.");
                } else if (effectiveWarnings > 0) {
                    if (treatWarningsAsErrors) {
                        kind = WorkflowDecisionKind.Invalid;
                        reasons.Add("Warnungen (" + effectiveWarnings + ") werden gemäß den Prüfkriterien als Fehler gewertet.");
                    } else {
                        kind = WorkflowDecisionKind.ValidWithWarnings;
                        reasons.Add("Die Prüfung wurde mit " + effectiveWarnings + " Warnung(en) abgeschlossen.");
                    }
                } else {
                    kind = WorkflowDecisionKind.Valid;
                    reasons.Add("Die Prüfung wurde ohne Fehler und Warnungen bestanden.");
                }
            }

            if (isBasicProfile && treatBasicAsErrors && kind != WorkflowDecisionKind.Invalid) {
                kind = WorkflowDecisionKind.Invalid;
                reasons.Add("Das eingeschränkte Profil (MINIMUM/BASIC/BASIC WL) wird gemäß den Prüfkriterien als ungültig eingestuft.");
            }
            if (isUnsupportedProfile && treatUnsupportedAsErrors && kind != WorkflowDecisionKind.Invalid) {
                kind = WorkflowDecisionKind.Invalid;
                reasons.Add("Das nicht unterstützte Profil wird gemäß den Prüfkriterien als ungültig eingestuft.");
            }
            if (ignoredCount > 0) {
                reasons.Add(ignoredCount + " Meldung(en) wurden anhand der Ignorierliste ausgeklammert.");
            }

            return new WorkflowDecision(
                kind,
                report.Status,
                effectiveErrors,
                effectiveWarnings,
                effectiveHints,
                ignoredCount,
                isBasicProfile,
                isUnsupportedProfile,
                reasons);
        }

        private static HashSet<string> BuildIgnoredSet(ValidationCriteria criteria) {
            var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (criteria == null || criteria.IgnoredRuleIds == null) return set;
            for (int i = 0; i < criteria.IgnoredRuleIds.Count; i++) {
                string raw = criteria.IgnoredRuleIds[i];
                if (raw == null) continue;
                string trimmed = raw.Trim();
                if (trimmed.Length > 0) set.Add(trimmed);
            }
            return set;
        }

        private static bool IsUnsupportedProfileText(string profile, string details, CheckStatus status) {
            string[] markers = new string[] {
                "nicht unterstützt",
                "unsupported profile",
                "zugferd 1.0",
                "veraltete profil",
                "veraltetes profil"
            };
            bool scanDetails = (status == CheckStatus.Technical || status == CheckStatus.NotChecked);
            for (int i = 0; i < markers.Length; i++) {
                if (profile.IndexOf(markers[i], StringComparison.OrdinalIgnoreCase) >= 0) {
                    return true;
                }
                if (scanDetails && details.IndexOf(markers[i], StringComparison.OrdinalIgnoreCase) >= 0) {
                    return true;
                }
            }
            return false;
        }
    }
#endif
}
