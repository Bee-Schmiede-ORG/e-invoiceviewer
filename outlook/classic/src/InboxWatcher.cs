using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.Serialization;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace EInvoiceViewer.OutlookClassic {
    internal static class WorkflowCheckOutcomes {
        internal const string Valid = "Valid";
        internal const string ValidWithWarnings = "ValidWithWarnings";
        internal const string Invalid = "Invalid";
        internal const string NotValidatable = "NotValidatable";
        internal const string NoInvoice = "NoInvoice";
        internal const string Error = "Error";

        internal static bool IsKnown(string outcome) {
            if (String.IsNullOrEmpty(outcome)) return false;
            return String.Equals(outcome, Valid, StringComparison.Ordinal) ||
                String.Equals(outcome, ValidWithWarnings, StringComparison.Ordinal) ||
                String.Equals(outcome, Invalid, StringComparison.Ordinal) ||
                String.Equals(outcome, NotValidatable, StringComparison.Ordinal) ||
                String.Equals(outcome, NoInvoice, StringComparison.Ordinal) ||
                String.Equals(outcome, Error, StringComparison.Ordinal);
        }

        internal static string Normalize(string outcome) {
            if (String.IsNullOrWhiteSpace(outcome)) return Error;
            string trimmed = outcome.Trim();
            if (String.Equals(trimmed, Valid, StringComparison.OrdinalIgnoreCase)) return Valid;
            if (String.Equals(trimmed, ValidWithWarnings, StringComparison.OrdinalIgnoreCase)) return ValidWithWarnings;
            if (String.Equals(trimmed, Invalid, StringComparison.OrdinalIgnoreCase)) return Invalid;
            if (String.Equals(trimmed, NotValidatable, StringComparison.OrdinalIgnoreCase)) return NotValidatable;
            if (String.Equals(trimmed, NoInvoice, StringComparison.OrdinalIgnoreCase)) return NoInvoice;
            if (String.Equals(trimmed, Error, StringComparison.OrdinalIgnoreCase)) return Error;
            return Error;
        }

        internal static string GermanLabel(string outcome) {
            switch (Normalize(outcome)) {
                case Valid: return "Gültig";
                case ValidWithWarnings: return "Gültig mit Warnungen";
                case Invalid: return "Ungültig";
                case NotValidatable: return "Nicht prüfbar";
                case NoInvoice: return "Keine E-Rechnung";
                default: return "Fehler";
            }
        }
    }

    [DataContract]
    internal sealed class WorkflowPlaceholderContext {
        [DataMember] public string SellerName { get; set; }
        [DataMember] public string SellerVatId { get; set; }
        [DataMember] public string BuyerName { get; set; }
        [DataMember] public string BuyerReference { get; set; }
        [DataMember] public string InvoiceNumber { get; set; }
        [DataMember] public string InvoiceDateIso { get; set; }
        [DataMember] public string DueDateIso { get; set; }
        [DataMember] public string InvoiceKind { get; set; }
        [DataMember] public string FormatLabel { get; set; }
        [DataMember] public string OrderNumber { get; set; }
        [DataMember] public string Currency { get; set; }
        [DataMember] public string NetAmount { get; set; }
        [DataMember] public string GrossAmount { get; set; }
        [DataMember] public string PayableAmount { get; set; }
        [DataMember] public string AttachmentName { get; set; }
        [DataMember] public string AttachmentExtension { get; set; }
        [DataMember] public string AttachmentPosition { get; set; }
        [DataMember] public string SenderName { get; set; }
        [DataMember] public string SenderAddress { get; set; }
        [DataMember] public string RecipientAddress { get; set; }
        [DataMember] public string ReceivingAccount { get; set; }
        [DataMember] public string Subject { get; set; }
        [DataMember] public string ReceivedAt { get; set; }
        [DataMember] public string ValidationResult { get; set; }

        public WorkflowPlaceholderContext() {
            EnsureDefaults();
        }

        internal void EnsureDefaults() {
            if (SellerName == null) SellerName = "";
            if (SellerVatId == null) SellerVatId = "";
            if (BuyerName == null) BuyerName = "";
            if (BuyerReference == null) BuyerReference = "";
            if (InvoiceNumber == null) InvoiceNumber = "";
            if (InvoiceDateIso == null) InvoiceDateIso = "";
            if (DueDateIso == null) DueDateIso = "";
            if (InvoiceKind == null) InvoiceKind = "";
            if (FormatLabel == null) FormatLabel = "";
            if (OrderNumber == null) OrderNumber = "";
            if (Currency == null) Currency = "";
            if (NetAmount == null) NetAmount = "";
            if (GrossAmount == null) GrossAmount = "";
            if (PayableAmount == null) PayableAmount = "";
            if (AttachmentName == null) AttachmentName = "";
            if (AttachmentExtension == null) AttachmentExtension = "";
            if (AttachmentPosition == null) AttachmentPosition = "";
            if (SenderName == null) SenderName = "";
            if (SenderAddress == null) SenderAddress = "";
            if (RecipientAddress == null) RecipientAddress = "";
            if (ReceivingAccount == null) ReceivingAccount = "";
            if (Subject == null) Subject = "";
            if (ReceivedAt == null) ReceivedAt = "";
            if (ValidationResult == null) ValidationResult = "";
        }

        internal static WorkflowPlaceholderContext FromPlaceholderContext(PlaceholderContext source) {
            var copy = new WorkflowPlaceholderContext();
            if (source == null) return copy;
            copy.SellerName = source.SellerName ?? "";
            copy.SellerVatId = source.SellerVatId ?? "";
            copy.BuyerName = source.BuyerName ?? "";
            copy.BuyerReference = source.BuyerReference ?? "";
            copy.InvoiceNumber = source.InvoiceNumber ?? "";
            copy.InvoiceDateIso = source.InvoiceDateIso ?? "";
            copy.DueDateIso = source.DueDateIso ?? "";
            copy.InvoiceKind = source.InvoiceKind ?? "";
            copy.FormatLabel = source.FormatLabel ?? "";
            copy.OrderNumber = source.OrderNumber ?? "";
            copy.Currency = source.Currency ?? "";
            copy.NetAmount = source.NetAmount ?? "";
            copy.GrossAmount = source.GrossAmount ?? "";
            copy.PayableAmount = source.PayableAmount ?? "";
            copy.AttachmentName = source.AttachmentName ?? "";
            copy.AttachmentExtension = source.AttachmentExtension ?? "";
            copy.AttachmentPosition = source.AttachmentPosition ?? "";
            copy.SenderName = source.SenderName ?? "";
            copy.SenderAddress = source.SenderAddress ?? "";
            copy.RecipientAddress = source.RecipientAddress ?? "";
            copy.ReceivingAccount = source.ReceivingAccount ?? "";
            copy.Subject = source.Subject ?? "";
            copy.ReceivedAt = source.ReceivedAt ?? "";
            copy.ValidationResult = source.ValidationResult ?? "";
            return copy;
        }

        internal PlaceholderContext ToPlaceholderContext() {
            EnsureDefaults();
            var target = new PlaceholderContext();
            target.SellerName = SellerName;
            target.SellerVatId = SellerVatId;
            target.BuyerName = BuyerName;
            target.BuyerReference = BuyerReference;
            target.InvoiceNumber = InvoiceNumber;
            target.InvoiceDateIso = InvoiceDateIso;
            target.DueDateIso = DueDateIso;
            target.InvoiceKind = InvoiceKind;
            target.FormatLabel = FormatLabel;
            target.OrderNumber = OrderNumber;
            target.Currency = Currency;
            target.NetAmount = NetAmount;
            target.GrossAmount = GrossAmount;
            target.PayableAmount = PayableAmount;
            target.AttachmentName = AttachmentName;
            target.AttachmentExtension = AttachmentExtension;
            target.AttachmentPosition = AttachmentPosition;
            target.SenderName = SenderName;
            target.SenderAddress = SenderAddress;
            target.RecipientAddress = RecipientAddress;
            target.ReceivingAccount = ReceivingAccount;
            target.Subject = Subject;
            target.ReceivedAt = ReceivedAt;
            target.ValidationResult = ValidationResult;
            return target;
        }

        internal WorkflowPlaceholderContext Clone() {
            return FromPlaceholderContext(ToPlaceholderContext());
        }
    }

    [DataContract]
    internal sealed class WorkflowAttachmentResult {
        [DataMember] public string AttachmentName { get; set; }
        [DataMember] public string Outcome { get; set; }
        [DataMember] public string InvoiceNumber { get; set; }
        [DataMember] public string SellerName { get; set; }
        [DataMember] public string InvoiceDateIso { get; set; }
        [DataMember] public string FormatLabel { get; set; }
        [DataMember] public string Profile { get; set; }
        [DataMember] public int ErrorCount { get; set; }
        [DataMember] public int WarningCount { get; set; }
        [DataMember] public int HintCount { get; set; }
        [DataMember] public string Summary { get; set; }
        [DataMember] public List<string> SavedFiles { get; set; }
        [DataMember] public string ErrorMessage { get; set; }

        public WorkflowAttachmentResult() {
            AttachmentName = "";
            Outcome = WorkflowCheckOutcomes.NoInvoice;
            InvoiceNumber = "";
            SellerName = "";
            InvoiceDateIso = "";
            FormatLabel = "";
            Profile = "";
            Summary = "";
            SavedFiles = new List<string>();
            ErrorMessage = "";
        }

        internal void EnsureDefaults() {
            if (AttachmentName == null) AttachmentName = "";
            Outcome = WorkflowCheckOutcomes.Normalize(Outcome);
            if (InvoiceNumber == null) InvoiceNumber = "";
            if (SellerName == null) SellerName = "";
            if (InvoiceDateIso == null) InvoiceDateIso = "";
            if (FormatLabel == null) FormatLabel = "";
            if (Profile == null) Profile = "";
            if (Summary == null) Summary = "";
            if (ErrorMessage == null) ErrorMessage = "";
            SavedFiles = CleanStringList(SavedFiles);
        }

        internal WorkflowAttachmentResult Clone() {
            EnsureDefaults();
            var copy = new WorkflowAttachmentResult();
            copy.AttachmentName = AttachmentName;
            copy.Outcome = Outcome;
            copy.InvoiceNumber = InvoiceNumber;
            copy.SellerName = SellerName;
            copy.InvoiceDateIso = InvoiceDateIso;
            copy.FormatLabel = FormatLabel;
            copy.Profile = Profile;
            copy.ErrorCount = ErrorCount;
            copy.WarningCount = WarningCount;
            copy.HintCount = HintCount;
            copy.Summary = Summary;
            copy.SavedFiles = new List<string>(SavedFiles);
            copy.ErrorMessage = ErrorMessage;
            return copy;
        }

        internal static List<string> CleanStringList(List<string> source) {
            var cleaned = new List<string>();
            if (source == null) return cleaned;
            for (int i = 0; i < source.Count; i++) {
                string item = source[i];
                if (item != null) cleaned.Add(item);
            }
            return cleaned;
        }
    }

    [DataContract]
    internal sealed class WorkflowCheckRequest {
        public const int CurrentProtocolVersion = 1;

        [DataMember] public int ProtocolVersion { get; set; }
        [DataMember] public List<string> AttachmentPaths { get; set; }
        [DataMember] public List<string> AttachmentNames { get; set; }
        [DataMember] public ValidationCriteria Criteria { get; set; }
        [DataMember] public StorageTemplate SaveInvoice { get; set; }
        [DataMember] public MailStorageOptions SaveMail { get; set; }
        [DataMember] public string MailSubject { get; set; }
        [DataMember] public string MailSender { get; set; }
        [DataMember] public string MailRecipients { get; set; }
        [DataMember] public string MailReceivedIso { get; set; }
        [DataMember] public string MailBody { get; set; }
        [DataMember] public bool MailIsHtml { get; set; }
        [DataMember] public bool GenerateMailPdf { get; set; }
        [DataMember] public WorkflowPlaceholderContext OutputBaseContext { get; set; }

        [DataMember(IsRequired = false)] public StorageTemplate InvalidSaveInvoice { get; set; }
        [DataMember(IsRequired = false)] public MailStorageOptions InvalidSaveMail { get; set; }
        [DataMember(IsRequired = false)] public MailStorageOptions NoInvoiceSaveMail { get; set; }
        [DataMember(IsRequired = false)] public bool WriteResultWithDetails { get; set; }
        [DataMember(IsRequired = false)] public List<string> MailPdfAttachmentPaths { get; set; }
        [DataMember(IsRequired = false)] public List<string> MailPdfAttachmentNames { get; set; }

        public WorkflowCheckRequest() {
            ProtocolVersion = CurrentProtocolVersion;
            AttachmentPaths = new List<string>();
            AttachmentNames = new List<string>();
            Criteria = new ValidationCriteria();
            SaveInvoice = new StorageTemplate();
            SaveMail = new MailStorageOptions();
            MailSubject = "";
            MailSender = "";
            MailRecipients = "";
            MailReceivedIso = "";
            MailBody = "";
            OutputBaseContext = new WorkflowPlaceholderContext();
            InvalidSaveInvoice = new StorageTemplate();
            InvalidSaveMail = new MailStorageOptions();
            NoInvoiceSaveMail = new MailStorageOptions();
            MailPdfAttachmentPaths = new List<string>();
            MailPdfAttachmentNames = new List<string>();
        }

        internal void EnsureDefaults() {
            if (ProtocolVersion <= 0) ProtocolVersion = CurrentProtocolVersion;
            AttachmentPaths = WorkflowAttachmentResult.CleanStringList(AttachmentPaths);
            AttachmentNames = WorkflowAttachmentResult.CleanStringList(AttachmentNames);
            MailPdfAttachmentPaths = WorkflowAttachmentResult.CleanStringList(MailPdfAttachmentPaths);
            MailPdfAttachmentNames = WorkflowAttachmentResult.CleanStringList(MailPdfAttachmentNames);
            if (Criteria == null) Criteria = new ValidationCriteria();
            Criteria.EnsureDefaults();
            if (SaveInvoice == null) SaveInvoice = new StorageTemplate();
            SaveInvoice.EnsureDefaults();
            if (SaveMail == null) SaveMail = new MailStorageOptions();
            SaveMail.EnsureDefaults();
            if (MailSubject == null) MailSubject = "";
            if (MailSender == null) MailSender = "";
            if (MailRecipients == null) MailRecipients = "";
            if (MailReceivedIso == null) MailReceivedIso = "";
            if (MailBody == null) MailBody = "";
            if (OutputBaseContext == null) OutputBaseContext = new WorkflowPlaceholderContext();
            OutputBaseContext.EnsureDefaults();
            if (InvalidSaveInvoice == null) InvalidSaveInvoice = new StorageTemplate();
            InvalidSaveInvoice.EnsureDefaults();
            if (InvalidSaveMail == null) InvalidSaveMail = new MailStorageOptions();
            InvalidSaveMail.EnsureDefaults();
            if (NoInvoiceSaveMail == null) NoInvoiceSaveMail = new MailStorageOptions();
            NoInvoiceSaveMail.EnsureDefaults();
        }

        internal WorkflowCheckRequest Clone() {
            EnsureDefaults();
            var copy = new WorkflowCheckRequest();
            copy.ProtocolVersion = ProtocolVersion;
            copy.AttachmentPaths = new List<string>(AttachmentPaths);
            copy.AttachmentNames = new List<string>(AttachmentNames);
            copy.Criteria = Criteria.Clone();
            copy.SaveInvoice = SaveInvoice.Clone();
            copy.SaveMail = SaveMail.Clone();
            copy.MailSubject = MailSubject;
            copy.MailSender = MailSender;
            copy.MailRecipients = MailRecipients;
            copy.MailReceivedIso = MailReceivedIso;
            copy.MailBody = MailBody;
            copy.MailIsHtml = MailIsHtml;
            copy.GenerateMailPdf = GenerateMailPdf;
            copy.OutputBaseContext = OutputBaseContext.Clone();
            copy.InvalidSaveInvoice = InvalidSaveInvoice.Clone();
            copy.InvalidSaveMail = InvalidSaveMail.Clone();
            copy.NoInvoiceSaveMail = NoInvoiceSaveMail.Clone();
            copy.WriteResultWithDetails = WriteResultWithDetails;
            copy.MailPdfAttachmentPaths = new List<string>(MailPdfAttachmentPaths);
            copy.MailPdfAttachmentNames = new List<string>(MailPdfAttachmentNames);
            return copy;
        }

        internal static void WriteRequest(string path, WorkflowCheckRequest request) {
            WorkflowCheckProtocol.WriteRequest(path, request);
        }

        internal static WorkflowCheckRequest ReadRequest(string path) {
            return WorkflowCheckProtocol.ReadRequest(path);
        }
    }

    [DataContract]
    internal sealed class WorkflowCheckResult {
        public const int CurrentProtocolVersion = 1;

        [DataMember] public int ProtocolVersion { get; set; }
        [DataMember] public string Outcome { get; set; }
        [DataMember] public int InvoiceCount { get; set; }
        [DataMember] public int ValidCount { get; set; }
        [DataMember] public int InvalidCount { get; set; }
        [DataMember] public int NotValidatableCount { get; set; }
        [DataMember] public string Summary { get; set; }
        [DataMember] public string PlainNote { get; set; }
        [DataMember] public string HtmlBanner { get; set; }
        [DataMember] public List<string> SavedFiles { get; set; }
        [DataMember] public string ErrorMessage { get; set; }
        [DataMember] public List<WorkflowAttachmentResult> PerAttachmentResults { get; set; }
        [DataMember(IsRequired = false)] public List<string> ReportFiles { get; set; }

        public WorkflowCheckResult() {
            ProtocolVersion = CurrentProtocolVersion;
            Outcome = WorkflowCheckOutcomes.NoInvoice;
            Summary = "";
            PlainNote = "";
            HtmlBanner = "";
            SavedFiles = new List<string>();
            ErrorMessage = "";
            PerAttachmentResults = new List<WorkflowAttachmentResult>();
            ReportFiles = new List<string>();
        }

        internal void EnsureDefaults() {
            if (ProtocolVersion <= 0) ProtocolVersion = CurrentProtocolVersion;
            Outcome = WorkflowCheckOutcomes.Normalize(Outcome);
            if (Summary == null) Summary = "";
            if (PlainNote == null) PlainNote = "";
            if (HtmlBanner == null) HtmlBanner = "";
            if (ErrorMessage == null) ErrorMessage = "";
            SavedFiles = WorkflowAttachmentResult.CleanStringList(SavedFiles);
            ReportFiles = WorkflowAttachmentResult.CleanStringList(ReportFiles);
            var cleanedAttachments = new List<WorkflowAttachmentResult>();
            if (PerAttachmentResults != null) {
                for (int i = 0; i < PerAttachmentResults.Count; i++) {
                    WorkflowAttachmentResult item = PerAttachmentResults[i];
                    if (item == null) continue;
                    item.EnsureDefaults();
                    cleanedAttachments.Add(item);
                }
            }
            PerAttachmentResults = cleanedAttachments;
        }

        internal WorkflowCheckResult Clone() {
            EnsureDefaults();
            var copy = new WorkflowCheckResult();
            copy.ProtocolVersion = ProtocolVersion;
            copy.Outcome = Outcome;
            copy.InvoiceCount = InvoiceCount;
            copy.ValidCount = ValidCount;
            copy.InvalidCount = InvalidCount;
            copy.NotValidatableCount = NotValidatableCount;
            copy.Summary = Summary;
            copy.PlainNote = PlainNote;
            copy.HtmlBanner = HtmlBanner;
            copy.SavedFiles = new List<string>(SavedFiles);
            copy.ErrorMessage = ErrorMessage;
            copy.ReportFiles = new List<string>(ReportFiles);
            copy.PerAttachmentResults = new List<WorkflowAttachmentResult>(PerAttachmentResults.Count);
            for (int i = 0; i < PerAttachmentResults.Count; i++) {
                copy.PerAttachmentResults.Add(PerAttachmentResults[i].Clone());
            }
            return copy;
        }

        internal static WorkflowCheckResult CreateError(string message) {
            string clean = String.IsNullOrWhiteSpace(message)
                ? "Unbekannter Fehler in der isolierten Rechnungsprüfung."
                : message.Trim();
            return new WorkflowCheckResult {
                ProtocolVersion = CurrentProtocolVersion,
                Outcome = WorkflowCheckOutcomes.Error,
                Summary = clean,
                ErrorMessage = clean
            };
        }

        internal static void WriteResult(string path, WorkflowCheckResult result) {
            WorkflowCheckProtocol.WriteResult(path, result);
        }

        internal static WorkflowCheckResult ReadResult(string path) {
            return WorkflowCheckProtocol.ReadResult(path);
        }
    }

    internal static class WorkflowCheckProtocol {
        internal const int MaxProtocolBytes = 2 * 1024 * 1024;
        internal const int MaxAttachmentEntries = 200;
        internal const int MaxSavedFiles = 500;
        internal const int DefaultWorkerTimeoutMs = 120000;

        private static readonly Regex LocalDrivePattern =
            new Regex(@"^[A-Za-z]:\\", RegexOptions.CultureInvariant);

        internal static void WriteRequest(string path, WorkflowCheckRequest request) {
            if (request == null) throw new ArgumentNullException("request");
            WorkflowCheckRequest normalized = request.Clone();
            if (normalized.ProtocolVersion != WorkflowCheckRequest.CurrentProtocolVersion) {
                throw new InvalidDataException("Ungültige Protokollversion für WorkflowCheckRequest.");
            }
            if (normalized.AttachmentPaths.Count > MaxAttachmentEntries ||
                normalized.AttachmentNames.Count > MaxAttachmentEntries ||
                normalized.MailPdfAttachmentPaths.Count > 32 ||
                normalized.MailPdfAttachmentNames.Count > 32) {
                throw new InvalidDataException("Die Anzahl der Anhänge überschreitet das Protokolllimit.");
            }
            ValidateAttachmentEntries(normalized);
            string fullPath = ValidateProtocolPath(path, true);
            byte[] payload = WorkflowConfigStore.SerializeJson(normalized, MaxProtocolBytes);
            WorkflowConfigStore.AtomicWriteBytes(fullPath, payload);
        }

        internal static WorkflowCheckRequest ReadRequest(string path) {
            string fullPath = ValidateProtocolPath(path, false);
            if (!File.Exists(fullPath)) {
                throw new FileNotFoundException("Die Workflow-Anfragedatei wurde nicht gefunden.", fullPath);
            }
            WorkflowConfigStore.EnsureNotReparsePoint(fullPath);
            byte[] bytes = WorkflowConfigStore.ReadBoundedBytes(fullPath, MaxProtocolBytes);
            if (bytes.Length == 0) {
                throw new InvalidDataException("Die Workflow-Anfragedatei ist leer.");
            }
            WorkflowCheckRequest loaded = WorkflowConfigStore.DeserializeJson<WorkflowCheckRequest>(bytes);
            if (loaded == null || loaded.ProtocolVersion != WorkflowCheckRequest.CurrentProtocolVersion) {
                throw new InvalidDataException("Ungültiges oder nicht unterstütztes Workflow-Anfrageformat.");
            }
            loaded.EnsureDefaults();
            if (loaded.AttachmentPaths.Count > MaxAttachmentEntries ||
                loaded.AttachmentNames.Count > MaxAttachmentEntries ||
                loaded.MailPdfAttachmentPaths.Count > 32 ||
                loaded.MailPdfAttachmentNames.Count > 32) {
                throw new InvalidDataException("Die Anzahl der Anhänge überschreitet das Protokolllimit.");
            }
            ValidateAttachmentEntries(loaded);
            return loaded;
        }

        private static void ValidateAttachmentEntries(WorkflowCheckRequest req) {
            ValidatePathAndNameLists(req.AttachmentPaths, req.AttachmentNames);
            ValidatePathAndNameLists(req.MailPdfAttachmentPaths, req.MailPdfAttachmentNames);
        }

        private static void ValidatePathAndNameLists(List<string> paths, List<string> names) {
            for (int i = 0; i < paths.Count; i++) {
                string p = paths[i];
                if (String.IsNullOrWhiteSpace(p) ||
                    p.IndexOfAny(new char[] { '\r', '\n', '\0' }) >= 0 ||
                    p.StartsWith(@"\\", StringComparison.Ordinal)) {
                    throw new InvalidDataException("Ungültiger Anhangspfad im Workflow-Auftrag.");
                }
            }
            for (int i = 0; i < names.Count; i++) {
                string n = names[i];
                if (n != null && n.IndexOfAny(new char[] { '\r', '\n', '\0' }) >= 0) {
                    throw new InvalidDataException("Ungültiger Anhangsname im Workflow-Auftrag.");
                }
            }
        }

        internal static void WriteResult(string path, WorkflowCheckResult result) {
            if (result == null) throw new ArgumentNullException("result");
            WorkflowCheckResult normalized = result.Clone();
            if (normalized.ProtocolVersion != WorkflowCheckResult.CurrentProtocolVersion) {
                throw new InvalidDataException("Ungültige Protokollversion für WorkflowCheckResult.");
            }
            if (!WorkflowCheckOutcomes.IsKnown(normalized.Outcome)) {
                throw new InvalidDataException("Unbekanntes Workflow-Ergebnis.");
            }
            if (normalized.SavedFiles.Count > MaxSavedFiles ||
                normalized.PerAttachmentResults.Count > MaxAttachmentEntries ||
                normalized.ReportFiles.Count > MaxSavedFiles) {
                throw new InvalidDataException("Das Workflow-Ergebnis überschreitet das zulässige Eintragslimit.");
            }
            string fullPath = ValidateProtocolPath(path, true);
            byte[] payload = WorkflowConfigStore.SerializeJson(normalized, MaxProtocolBytes);
            WorkflowConfigStore.AtomicWriteBytes(fullPath, payload);
        }

        internal static WorkflowCheckResult ReadResult(string path) {
            string fullPath = ValidateProtocolPath(path, false);
            if (!File.Exists(fullPath)) {
                throw new FileNotFoundException("Die Workflow-Ergebnisdatei wurde nicht gefunden.", fullPath);
            }
            WorkflowConfigStore.EnsureNotReparsePoint(fullPath);
            byte[] bytes = WorkflowConfigStore.ReadBoundedBytes(fullPath, MaxProtocolBytes);
            if (bytes.Length == 0) {
                throw new InvalidDataException("Die Workflow-Ergebnisdatei ist leer.");
            }
            WorkflowCheckResult loaded = WorkflowConfigStore.DeserializeJson<WorkflowCheckResult>(bytes);
            if (loaded == null || loaded.ProtocolVersion != WorkflowCheckResult.CurrentProtocolVersion) {
                throw new InvalidDataException("Ungültiges oder nicht unterstütztes Workflow-Ergebnisformat.");
            }
            if (!WorkflowCheckOutcomes.IsKnown(loaded.Outcome)) {
                throw new InvalidDataException("Unbekanntes Workflow-Ergebnis.");
            }
            loaded.EnsureDefaults();
            if (loaded.SavedFiles.Count > MaxSavedFiles ||
                loaded.PerAttachmentResults.Count > MaxAttachmentEntries ||
                loaded.ReportFiles.Count > MaxSavedFiles) {
                throw new InvalidDataException("Das Workflow-Ergebnis überschreitet das zulässige Eintragslimit.");
            }
            return loaded;
        }

        private static string ValidateProtocolPath(string path, bool createParent) {
            if (String.IsNullOrWhiteSpace(path)) {
                throw new ArgumentException("Dateipfad fehlt.", "path");
            }
            if (path.IndexOfAny(new char[] { '\r', '\n', '\0' }) >= 0) {
                throw new InvalidDataException("Ungültige Zeichen im Dateipfad.");
            }
            string trimmed = path.Trim();
            if (trimmed.StartsWith(@"\\", StringComparison.Ordinal) || !LocalDrivePattern.IsMatch(trimmed)) {
                throw new IOException("Nur lokale Dateipfade sind für das Workflow-Protokoll zulässig.");
            }
            string[] segments = trimmed.Split(new char[] { '\\', '/' });
            for (int i = 0; i < segments.Length; i++) {
                if (segments[i] == "..") {
                    throw new IOException("Relative Pfadnavigation ('..') ist nicht zulässig.");
                }
            }
            string root = Path.GetPathRoot(Path.GetFullPath(trimmed));
            DriveType driveType = new DriveInfo(root).DriveType;
            if (driveType != DriveType.Fixed && driveType != DriveType.Removable && driveType != DriveType.Ram) {
                throw new IOException("Netzwerk- oder nicht-lokale Laufwerke sind für das Workflow-Protokoll nicht zulässig.");
            }
            string fullPath = WorkflowConfigStore.ValidateFilePath(trimmed, createParent);
            string dir = Path.GetDirectoryName(fullPath);
            if (Directory.Exists(dir)) {
                JobProtocol.LocalDirectory(dir);
            }
            return fullPath;
        }
    }

    internal sealed class BoundedDedupCache {
        internal const int DefaultCapacity = 2000;

        private readonly int _capacity;
        private readonly object _sync = new object();
        private readonly HashSet<string> _seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private readonly Queue<string> _fifo = new Queue<string>();

        internal BoundedDedupCache() : this(DefaultCapacity) {
        }

        internal BoundedDedupCache(int capacity) {
            if (capacity < 1) throw new ArgumentOutOfRangeException("capacity");
            _capacity = capacity;
        }

        internal int Capacity {
            get { return _capacity; }
        }

        internal int Count {
            get {
                lock (_sync) {
                    return _seen.Count;
                }
            }
        }

        internal static string BuildKey(string entryId, string storeId) {
            string e = (entryId ?? "").Trim();
            if (e.Length == 0) return "";
            string s = (storeId ?? "").Trim();
            return e + "|" + s;
        }

        internal bool TryAdd(string entryId, string storeId) {
            string key = BuildKey(entryId, storeId);
            if (key.Length == 0) return false;
            lock (_sync) {
                if (!_seen.Add(key)) {
                    return false;
                }
                _fifo.Enqueue(key);
                while (_fifo.Count > _capacity) {
                    string evicted = _fifo.Dequeue();
                    _seen.Remove(evicted);
                }
                return true;
            }
        }

        internal bool Contains(string entryId, string storeId) {
            string key = BuildKey(entryId, storeId);
            if (key.Length == 0) return false;
            lock (_sync) {
                return _seen.Contains(key);
            }
        }

        internal void Clear() {
            lock (_sync) {
                _seen.Clear();
                _fifo.Clear();
            }
        }
    }

    internal interface IComEventBinder {
        void Combine(object target, Guid iid, int dispId, Delegate handler);
        void Remove(object target, Guid iid, int dispId, Delegate handler);
    }

    internal sealed class ComEventsHelperBinder : IComEventBinder {
        public void Combine(object target, Guid iid, int dispId, Delegate handler) {
            if (target == null || !Marshal.IsComObject(target)) {
                throw new InvalidOperationException("COM-Objekt für ItemsEvents-Abonnement nicht verfügbar.");
            }
            ComEventsHelper.Combine(target, iid, dispId, handler);
        }

        public void Remove(object target, Guid iid, int dispId, Delegate handler) {
            if (target == null || !Marshal.IsComObject(target)) {
                return;
            }
            ComEventsHelper.Remove(target, iid, dispId, handler);
        }
    }

    internal sealed class WorkflowMailRunResult {
        public string EntryId { get; set; }
        public string StoreId { get; set; }
        public string MailboxName { get; set; }
        public string Subject { get; set; }
        public string Sender { get; set; }
        public string Outcome { get; set; }
        public string Summary { get; set; }
        public WorkflowCheckResult CheckResult { get; set; }
        public MailActionResult ActionResult { get; set; }
        public bool Skipped { get; set; }
        public string ErrorMessage { get; set; }

        public WorkflowMailRunResult() {
            EntryId = "";
            StoreId = "";
            MailboxName = "";
            Subject = "";
            Sender = "";
            Outcome = WorkflowCheckOutcomes.NoInvoice;
            Summary = "";
            ErrorMessage = "";
            ActionResult = new MailActionResult { Succeeded = true };
        }
    }

    internal sealed class WorkflowBatchSummary {
        public int TotalCount { get; set; }
        public int ProcessedCount { get; set; }
        public int ValidCount { get; set; }
        public int InvalidCount { get; set; }
        public int NotValidatableCount { get; set; }
        public int NoInvoiceCount { get; set; }
        public int ErrorCount { get; set; }
        public int SkippedCount { get; set; }
        public List<WorkflowMailRunResult> Results { get; set; }

        public WorkflowBatchSummary() {
            Results = new List<WorkflowMailRunResult>();
        }

        internal string FormatGermanSummary() {
            return String.Format(
                CultureInfo.InvariantCulture,
                "Verarbeitet: {0} von {1} E-Mail(s) ({2} gültig, {3} ungültig, {4} nicht prüfbar, {5} ohne E-Rechnung, {6} Fehler, {7} übersprungen).",
                ProcessedCount,
                TotalCount,
                ValidCount,
                InvalidCount,
                NotValidatableCount,
                NoInvoiceCount,
                ErrorCount,
                SkippedCount);
        }
    }

    /// <summary>
    /// Optional, isolated Outlook Inbox Watcher and 3-Way Workflow Orchestrator for Belegvisier.
    ///
    /// SAFETY INVARIANTS:
    /// - Zero ItemAdd listeners and zero background threads when no MailboxProfile has AutomaticMonitoring == true.
    /// - All XML/PDF/veraPDF/KoSIT/FeRD parsing and WebView2 PDF rendering execute exclusively in an isolated
    ///   bounded OutlookPreview.exe child process, never inside OUTLOOK.EXE.
    /// - MoveToFolder ALWAYS executes LAST so the MailItem COM reference stays valid for every prior action.
    /// - Manual forwarding/notifications default to safe displayInsteadOfSend: true.
    /// </summary>
    internal sealed class InboxWatcher : IDisposable {
        internal static readonly Guid ItemsEventsGuid = new Guid("00063077-0000-0000-C000-000000000046");
        internal const int ItemAddDispId = 61441;
        internal const int MaxQueueDepth = 64;
        internal const int MaxDedupEntries = BoundedDedupCache.DefaultCapacity;

        private const int OlFolderInbox = 6;
        private const int OlMailClass = 43;
        private const int MaxCollectionItems = 200;
        private const long MaxTotalAttachmentBytes = 64L * 1024 * 1024;
        private const int MaxEmbeddedDepth = 4;
        private const int MaxProtocolMailBodyChars = 512 * 1024;
        private const string SenderSmtpProperty = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F";
        private const string RecipientSmtpProperty = "http://schemas.microsoft.com/mapi/proptag/0x39FE001F";
        private const string RequestFileName = "workflow-request.json";
        private const string ResultFileName = "workflow-result.json";

        private delegate void ItemAddEventHandler(object item);

        private sealed class FolderSubscription {
            internal object ItemsComObject;
            internal string StoreId;
            internal string FolderEntryId;
            internal string MailboxDisplayName;
            internal string AccountSmtp;
            internal ItemAddEventHandler Handler;
        }

        private sealed class QueuedMailWork {
            internal string EntryId;
            internal string StoreId;
            internal string MailboxName;
            internal MailboxProfile Profile;
            internal WorkflowSettings Settings;
            internal WorkflowCheckRequest Request;
            internal string TempFolder;
            internal PlaceholderContext BaseContext;
            internal string Source;
            internal bool IsAutomatic;
            internal object NonComFallbackItem;
        }

        private readonly object _outlookApp;
        private readonly Func<WorkflowCheckRequest, WorkflowCheckResult> _worker;
        private readonly IComEventBinder _eventBinder;
        private readonly Action<Action> _uiDispatcher;
        private readonly string _logPath;
        private readonly BoundedDedupCache _dedupCache;
        private readonly object _stateLock = new object();
        private readonly List<FolderSubscription> _subscriptions = new List<FolderSubscription>();
        private readonly Queue<QueuedMailWork> _queue = new Queue<QueuedMailWork>();
        private readonly AutoResetEvent _queueSignal = new AutoResetEvent(false);
        private readonly ManualResetEvent _stopEvent = new ManualResetEvent(false);

        private Thread _workerThread;
        private WorkflowSettings _activeSettings;
        private bool _disposed;

        internal bool AllowAutomaticSend { get; set; }
        internal int WorkerTimeoutMs { get; set; }
        internal string PreviewExecutablePath { get; set; }

        internal event Action<WorkflowMailRunResult> MailProcessed;

        internal int ActiveSubscriptionCount {
            get {
                lock (_stateLock) {
                    return _subscriptions.Count;
                }
            }
        }

        internal bool IsMonitoringActive {
            get { return ActiveSubscriptionCount > 0; }
        }

        internal int PendingQueueCount {
            get {
                lock (_stateLock) {
                    return _queue.Count;
                }
            }
        }

        internal BoundedDedupCache DedupCache {
            get { return _dedupCache; }
        }

        internal InboxWatcher(object outlookApp)
            : this(outlookApp, null, null, null, null) {
        }

        internal InboxWatcher(object outlookApp, Func<WorkflowCheckRequest, WorkflowCheckResult> worker)
            : this(outlookApp, worker, null, null, null) {
        }

        internal InboxWatcher(
            object outlookApp,
            Func<WorkflowCheckRequest, WorkflowCheckResult> worker,
            IComEventBinder eventBinder,
            string logPath,
            Action<Action> uiDispatcher) {
            _outlookApp = outlookApp;
            _worker = worker ?? new Func<WorkflowCheckRequest, WorkflowCheckResult>(RunPreviewProcessWorker);
            _eventBinder = eventBinder ?? new ComEventsHelperBinder();
            _logPath = String.IsNullOrWhiteSpace(logPath) ? ProcessingLogStore.DefaultLogPath : logPath;
            _dedupCache = new BoundedDedupCache(MaxDedupEntries);
            WorkerTimeoutMs = WorkflowCheckProtocol.DefaultWorkerTimeoutMs;
            AllowAutomaticSend = false;

            try {
                string asmDir = Path.GetDirectoryName(typeof(InboxWatcher).Assembly.Location);
                if (!String.IsNullOrEmpty(asmDir)) {
                    PreviewExecutablePath = Path.Combine(asmDir, "OutlookPreview.exe");
                }
            } catch {
                PreviewExecutablePath = "";
            }

            if (uiDispatcher != null) {
                _uiDispatcher = uiDispatcher;
            } else {
                SynchronizationContext captured = SynchronizationContext.Current;
                if (captured != null) {
                    _uiDispatcher = delegate(Action action) {
                        InvokeOnSyncContext(captured, action);
                    };
                }
            }
        }

        internal void Start(WorkflowSettings settings) {
            Configure(settings);
        }

        internal void Configure(WorkflowSettings settings) {
            ThrowIfDisposed();
            Stop();

            WorkflowSettings normalized = settings == null ? new WorkflowSettings() : settings.Clone();
            normalized.EnsureDefaults();

            var enabledProfiles = new List<MailboxProfile>();
            for (int i = 0; i < normalized.Mailboxes.Count; i++) {
                MailboxProfile p = normalized.Mailboxes[i];
                if (p != null && p.AutomaticMonitoring) {
                    enabledProfiles.Add(p);
                }
            }

            lock (_stateLock) {
                _activeSettings = normalized;
            }

            // Safe default: zero listeners and zero background threads when no profile opts into automatic monitoring.
            if (enabledProfiles.Count == 0 || _outlookApp == null) {
                return;
            }

            _stopEvent.Reset();
            AttachSubscriptions(enabledProfiles);

            bool shouldStartWorker;
            lock (_stateLock) {
                shouldStartWorker = _subscriptions.Count > 0 && !_disposed;
                if (shouldStartWorker && _workerThread == null) {
                    _workerThread = new Thread(WorkerLoop);
                    _workerThread.IsBackground = true;
                    _workerThread.Name = "Belegvisier.InboxWatcher";
                    try {
                        _workerThread.SetApartmentState(ApartmentState.STA);
                    } catch { }
                    _workerThread.Start();
                }
            }
        }

        internal void Stop() {
            Thread threadToJoin = null;
            List<FolderSubscription> subsToRelease;
            List<QueuedMailWork> pendingToClean;

            lock (_stateLock) {
                subsToRelease = new List<FolderSubscription>(_subscriptions);
                _subscriptions.Clear();
                pendingToClean = new List<QueuedMailWork>(_queue.Count);
                while (_queue.Count > 0) {
                    pendingToClean.Add(_queue.Dequeue());
                }
                threadToJoin = _workerThread;
                _workerThread = null;
            }

            try { _stopEvent.Set(); } catch (ObjectDisposedException) { }
            try { _queueSignal.Set(); } catch (ObjectDisposedException) { }

            for (int i = 0; i < subsToRelease.Count; i++) {
                ReleaseSubscription(subsToRelease[i]);
            }

            for (int i = 0; i < pendingToClean.Count; i++) {
                CleanWorkflowFolder(pendingToClean[i].TempFolder);
            }

            if (threadToJoin != null && threadToJoin.IsAlive && Thread.CurrentThread.ManagedThreadId != threadToJoin.ManagedThreadId) {
                try {
                    threadToJoin.Join(3000);
                } catch { }
            }
        }

        public void Dispose() {
            bool alreadyDisposed;
            lock (_stateLock) {
                alreadyDisposed = _disposed;
                _disposed = true;
            }
            if (alreadyDisposed) return;

            Stop();
            try { _queueSignal.Dispose(); } catch { }
            try { _stopEvent.Dispose(); } catch { }
        }

        /// <summary>
        /// Executes manual batch processing on explicitly selected Outlook mail items
        /// from the Ribbon, completely independent of AutomaticMonitoring.
        /// Caller retains COM ownership of every object in <paramref name="mailItems"/>.
        /// </summary>
        internal WorkflowBatchSummary ProcessSelectedMails(
            IList<object> mailItems,
            MailboxProfile profile,
            WorkflowSettings settings,
            string source) {
            ThrowIfDisposed();

            var summary = new WorkflowBatchSummary();
            if (mailItems == null || mailItems.Count == 0) {
                return summary;
            }

            WorkflowSettings effectiveSettings = settings == null ? new WorkflowSettings() : settings.Clone();
            effectiveSettings.EnsureDefaults();
            string effectiveSource = String.IsNullOrWhiteSpace(source) ? "Manuelle Prüfung" : source.Trim();

            summary.TotalCount = mailItems.Count;
            for (int i = 0; i < mailItems.Count; i++) {
                object mailItem = mailItems[i];
                if (!IsMailItem(mailItem)) {
                    summary.SkippedCount++;
                    continue;
                }

                string entryId = ReadMailEntryId(mailItem);
                string storeId = ReadMailStoreId(mailItem, "");
                MailboxProfile effectiveProfile = profile != null
                    ? profile.Clone()
                    : ResolveManualProfile(effectiveSettings, storeId, ReadMailRecipientsList(mailItem));
                if (effectiveProfile == null) {
                    effectiveProfile = new MailboxProfile {
                        Name = "Standard",
                        AutomaticMonitoring = false
                    };
                    if (effectiveSettings.DefaultStorage != null && effectiveSettings.DefaultStorage.Enabled) {
                        effectiveProfile.ValidActions.SaveInvoice = effectiveSettings.DefaultStorage.Clone();
                    }
                }
                effectiveProfile.EnsureDefaults();

                // Record in dedup cache so an active automatic watcher never re-processes this mail in a loop.
                if (!String.IsNullOrEmpty(entryId)) {
                    _dedupCache.TryAdd(entryId, storeId);
                }

                string mailboxName = !String.IsNullOrWhiteSpace(effectiveProfile.Name)
                    ? effectiveProfile.Name
                    : effectiveProfile.AccountSmtp;
                string tempFolder = null;
                try {
                    PlaceholderContext baseContext;
                    WorkflowCheckRequest request = BuildCheckRequestFromMail(
                        mailItem,
                        effectiveProfile,
                        effectiveSettings,
                        mailboxName,
                        out tempFolder,
                        out baseContext);

                    WorkflowCheckResult checkResult = ExecuteWorkerSafely(request);
                    WorkflowMailRunResult runResult = FinalizeProcessedMail(
                        mailItem,
                        entryId,
                        storeId,
                        mailboxName,
                        effectiveProfile,
                        effectiveSettings,
                        checkResult,
                        baseContext,
                        effectiveSource,
                        false);

                    RecordBatchOutcome(summary, runResult);
                } catch (Exception ex) {
                    Diagnostics.Write("ProcessSelectedMails item failed", ex);
                    WorkflowCheckResult errResult = WorkflowCheckResult.CreateError(
                        "Die E-Mail konnte nicht verarbeitet werden: " + ex.Message);
                    var runResult = new WorkflowMailRunResult {
                        EntryId = entryId,
                        StoreId = storeId,
                        MailboxName = mailboxName ?? "",
                        Subject = ReadMailSubject(mailItem),
                        Sender = ReadMailSenderAddress(mailItem),
                        Outcome = WorkflowCheckOutcomes.Error,
                        Summary = errResult.Summary,
                        CheckResult = errResult,
                        ErrorMessage = errResult.ErrorMessage
                    };
                    runResult.ActionResult.AddError(errResult.ErrorMessage);
                    AppendLogSafe(effectiveSource, runResult, null);
                    RecordBatchOutcome(summary, runResult);
                    RaiseMailProcessed(runResult);
                } finally {
                    CleanWorkflowFolder(tempFolder);
                }
            }
            return summary;
        }

        internal static CaseActions SelectCaseActions(MailboxProfile profile, string outcome) {
            if (profile == null) return null;
            profile.EnsureDefaults();
            switch (WorkflowCheckOutcomes.Normalize(outcome)) {
                case WorkflowCheckOutcomes.Valid:
                case WorkflowCheckOutcomes.ValidWithWarnings:
                    return profile.ValidActions;
                case WorkflowCheckOutcomes.Invalid:
                    return profile.InvalidActions;
                case WorkflowCheckOutcomes.NoInvoice:
                    return profile.NoInvoiceActions;
                default:
                    // NotValidatable and Error fail closed: leave mail untouched, log clearly.
                    return null;
            }
        }

        internal static bool MatchesRecipientFilter(string filter, IList<string> recipientAddresses) {
            if (String.IsNullOrWhiteSpace(filter)) {
                return true;
            }
            if (recipientAddresses == null || recipientAddresses.Count == 0) {
                return false;
            }
            string[] tokens = filter.Split(new char[] { ';', ',' }, StringSplitOptions.RemoveEmptyEntries);
            var required = new List<string>();
            for (int i = 0; i < tokens.Length; i++) {
                string clean = ExtractBareEmail(tokens[i]);
                if (clean.Length > 0) required.Add(clean);
            }
            if (required.Count == 0) {
                return true;
            }
            for (int i = 0; i < recipientAddresses.Count; i++) {
                string candidate = ExtractBareEmail(recipientAddresses[i]);
                if (candidate.Length == 0) continue;
                for (int j = 0; j < required.Count; j++) {
                    if (String.Equals(candidate, required[j], StringComparison.OrdinalIgnoreCase)) {
                        return true;
                    }
                }
            }
            return false;
        }

        private void AttachSubscriptions(List<MailboxProfile> enabledProfiles) {
            List<OutlookMailboxInfo> mailboxes = OutlookMailActions.ListMailboxes(_outlookApp);
            var smtpByStoreId = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < mailboxes.Count; i++) {
                OutlookMailboxInfo info = mailboxes[i];
                if (info != null && !String.IsNullOrEmpty(info.StoreId) && !String.IsNullOrEmpty(info.SmtpAddress)) {
                    smtpByStoreId[info.StoreId] = info.SmtpAddress;
                }
            }

            object session = null;
            object stores = null;
            var subscribedKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            try {
                session = ((dynamic)_outlookApp).Session;
                if (session == null) return;
                stores = ((dynamic)session).Stores;
                if (stores == null) return;

                int count = Math.Min(MaxCollectionItems, SafeInt(((dynamic)stores).Count));
                for (int i = 1; i <= count; i++) {
                    object store = null;
                    object inboxFolder = null;
                    object items = null;
                    bool retainedItems = false;
                    try {
                        store = ((dynamic)stores).Item(i);
                        if (store == null) continue;

                        string storeId = SafeString(((dynamic)store).StoreID);
                        string displayName = SafeString(((dynamic)store).DisplayName).Trim();
                        string smtp;
                        if (!smtpByStoreId.TryGetValue(storeId, out smtp)) {
                            smtp = LooksLikeEmail(displayName) ? displayName : "";
                        }

                        if (!AnyProfileMatchesStore(enabledProfiles, storeId, smtp)) {
                            continue;
                        }

                        inboxFolder = ((dynamic)store).GetDefaultFolder(OlFolderInbox);
                        if (inboxFolder == null) continue;

                        string folderEntryId = SafeString(((dynamic)inboxFolder).EntryID);
                        string subKey = storeId + "|" + folderEntryId;
                        if (!subscribedKeys.Add(subKey)) {
                            continue;
                        }

                        items = ((dynamic)inboxFolder).Items;
                        if (items == null) continue;

                        var sub = new FolderSubscription {
                            ItemsComObject = items,
                            StoreId = storeId,
                            FolderEntryId = folderEntryId,
                            MailboxDisplayName = String.IsNullOrEmpty(displayName) ? smtp : displayName,
                            AccountSmtp = smtp
                        };
                        sub.Handler = delegate(object addedItem) {
                            OnInboxItemAdd(sub, addedItem);
                        };

                        _eventBinder.Combine(items, ItemsEventsGuid, ItemAddDispId, sub.Handler);
                        lock (_stateLock) {
                            if (_disposed) {
                                _eventBinder.Remove(items, ItemsEventsGuid, ItemAddDispId, sub.Handler);
                            } else {
                                _subscriptions.Add(sub);
                                retainedItems = true;
                            }
                        }
                    } catch (Exception ex) {
                        Diagnostics.Write("InboxWatcher store subscription failed", ex);
                    } finally {
                        if (!retainedItems) {
                            Release(items);
                        }
                        Release(inboxFolder);
                        Release(store);
                    }
                }
            } catch (Exception ex) {
                Diagnostics.Write("InboxWatcher AttachSubscriptions failed", ex);
            } finally {
                Release(stores);
                Release(session);
            }
        }

        private void ReleaseSubscription(FolderSubscription sub) {
            if (sub == null) return;
            try {
                if (sub.ItemsComObject != null && sub.Handler != null) {
                    _eventBinder.Remove(sub.ItemsComObject, ItemsEventsGuid, ItemAddDispId, sub.Handler);
                }
            } catch (Exception ex) {
                Diagnostics.Write("InboxWatcher ComEventsHelper.Remove failed", ex);
            } finally {
                Release(sub.ItemsComObject);
                sub.ItemsComObject = null;
                sub.Handler = null;
            }
        }

        private void OnInboxItemAdd(FolderSubscription subscription, object item) {
            string tempFolder = null;
            bool enqueued = false;
            try {
                if (IsStopping()) return;
                if (!IsMailItem(item)) return;

                WorkflowSettings snapshot;
                lock (_stateLock) {
                    if (_disposed || _activeSettings == null) return;
                    snapshot = _activeSettings.Clone();
                }

                string entryId = ReadMailEntryId(item);
                if (String.IsNullOrEmpty(entryId)) {
                    return;
                }
                string storeId = ReadMailStoreId(item, subscription.StoreId);
                List<string> recipients = ReadMailRecipientsList(item);

                MailboxProfile profile = ResolveAutomaticProfile(snapshot, storeId, subscription.AccountSmtp, recipients);
                if (profile == null) {
                    return;
                }

                // Fast check against dedup cache before checking queue / staging attachments.
                if (_dedupCache.Contains(entryId, storeId)) {
                    return;
                }

                string mailboxName = !String.IsNullOrWhiteSpace(profile.Name)
                    ? profile.Name
                    : (!String.IsNullOrWhiteSpace(subscription.MailboxDisplayName) ? subscription.MailboxDisplayName : subscription.AccountSmtp);

                lock (_stateLock) {
                    if (_disposed || _queue.Count >= MaxQueueDepth) {
                        if (!_disposed) {
                            Diagnostics.Write("InboxWatcher queue full; dropping item");
                            var overflowRun = new WorkflowMailRunResult {
                                EntryId = entryId,
                                StoreId = storeId,
                                MailboxName = mailboxName ?? "",
                                Subject = ReadMailSubject(item),
                                Sender = ReadMailSenderAddress(item),
                                Outcome = "Skipped",
                                Skipped = true,
                                Summary = "Warteschlange voll (maximal " + MaxQueueDepth + " ausstehende E-Mails); automatische Verarbeitung übersprungen.",
                                ErrorMessage = "Warteschlangenlimit erreicht."
                            };
                            AppendLogSafe("Automatischer Eingang", overflowRun, null);
                            RaiseMailProcessed(overflowRun);
                        }
                        return;
                    }
                }

                // Atomically claim this EntryID|StoreID to prevent re-processing loops.
                if (!_dedupCache.TryAdd(entryId, storeId)) {
                    return;
                }

                PlaceholderContext baseContext;
                WorkflowCheckRequest request = BuildCheckRequestFromMail(
                    item,
                    profile,
                    snapshot,
                    mailboxName,
                    out tempFolder,
                    out baseContext);

                var work = new QueuedMailWork {
                    EntryId = entryId,
                    StoreId = storeId,
                    MailboxName = mailboxName ?? "",
                    Profile = profile.Clone(),
                    Settings = snapshot,
                    Request = request,
                    TempFolder = tempFolder,
                    BaseContext = baseContext,
                    Source = "Automatischer Eingang",
                    IsAutomatic = true,
                    // Never hold a raw Outlook COM RCW across threads; re-resolve via Session.GetItemFromID.
                    NonComFallbackItem = Marshal.IsComObject(item) ? null : item
                };

                lock (_stateLock) {
                    if (_disposed || _queue.Count >= MaxQueueDepth) {
                        return;
                    }
                    _queue.Enqueue(work);
                    enqueued = true;
                }

                try { _queueSignal.Set(); } catch (ObjectDisposedException) { }
            } catch (Exception ex) {
                Diagnostics.Write("InboxWatcher OnInboxItemAdd failed", ex);
            } finally {
                if (!enqueued) {
                    CleanWorkflowFolder(tempFolder);
                }
            }
        }

        private void WorkerLoop() {
            var handles = new WaitHandle[] { _stopEvent, _queueSignal };
            while (true) {
                int signaled;
                try {
                    signaled = WaitHandle.WaitAny(handles);
                } catch (ObjectDisposedException) {
                    return;
                }
                if (signaled == 0) {
                    return;
                }

                while (!IsStopping()) {
                    QueuedMailWork work = null;
                    lock (_stateLock) {
                        if (_disposed || _queue.Count == 0) break;
                        work = _queue.Dequeue();
                    }
                    if (work == null) break;
                    ProcessQueuedWork(work);
                }
            }
        }

        private void ProcessQueuedWork(QueuedMailWork work) {
            try {
                // Heavy XML/PDF/veraPDF/KoSIT/FeRD validation & WebView2 PDF rendering runs here, off Outlook UI thread.
                WorkflowCheckResult checkResult = ExecuteWorkerSafely(work.Request);
                if (IsStopping()) {
                    return;
                }

                Action applyActions = delegate {
                    if (IsStopping()) return;
                    ApplyActionsOnOutlookThread(work, checkResult);
                };

                if (_uiDispatcher != null) {
                    _uiDispatcher(applyActions);
                } else {
                    applyActions();
                }
            } catch (Exception ex) {
                Diagnostics.Write("InboxWatcher worker item failed", ex);
                var errorRun = new WorkflowMailRunResult {
                    EntryId = work.EntryId,
                    StoreId = work.StoreId,
                    MailboxName = work.MailboxName,
                    Subject = work.Request != null ? work.Request.MailSubject : "",
                    Sender = work.Request != null ? work.Request.MailSender : "",
                    Outcome = WorkflowCheckOutcomes.Error,
                    Summary = "Unerwarteter Fehler im Hintergrund-Workflow: " + ex.Message,
                    ErrorMessage = ex.Message
                };
                errorRun.ActionResult.AddError(ex.Message);
                AppendLogSafe(work.Source, errorRun, null);
                RaiseMailProcessed(errorRun);
            } finally {
                CleanWorkflowFolder(work.TempFolder);
            }
        }

        private void ApplyActionsOnOutlookThread(QueuedMailWork work, WorkflowCheckResult checkResult) {
            object resolvedItem = null;
            bool ownsResolvedItem = false;
            try {
                resolvedItem = TryGetMailItemFromId(work.EntryId, work.StoreId, out ownsResolvedItem);
                if (resolvedItem == null) {
                    resolvedItem = work.NonComFallbackItem;
                    ownsResolvedItem = false;
                }

                if (resolvedItem == null) {
                    var missingRun = new WorkflowMailRunResult {
                        EntryId = work.EntryId,
                        StoreId = work.StoreId,
                        MailboxName = work.MailboxName,
                        Subject = work.Request != null ? work.Request.MailSubject : "",
                        Sender = work.Request != null ? work.Request.MailSender : "",
                        Outcome = checkResult != null ? checkResult.Outcome : WorkflowCheckOutcomes.Error,
                        Summary = checkResult != null ? checkResult.Summary : "",
                        CheckResult = checkResult,
                        ErrorMessage = "Die E-Mail war für nachfolgende Outlook-Aktionen nicht mehr verfügbar."
                    };
                    missingRun.ActionResult.AddWarning(missingRun.ErrorMessage);
                    AppendLogSafe(work.Source, missingRun, checkResult);
                    RaiseMailProcessed(missingRun);
                    return;
                }

                FinalizeProcessedMail(
                    resolvedItem,
                    work.EntryId,
                    work.StoreId,
                    work.MailboxName,
                    work.Profile,
                    work.Settings,
                    checkResult,
                    work.BaseContext,
                    work.Source,
                    work.IsAutomatic);
            } finally {
                if (ownsResolvedItem) {
                    Release(resolvedItem);
                }
            }
        }

        private WorkflowMailRunResult FinalizeProcessedMail(
            object mailItem,
            string entryId,
            string storeId,
            string mailboxName,
            MailboxProfile profile,
            WorkflowSettings settings,
            WorkflowCheckResult checkResult,
            PlaceholderContext baseContext,
            string source,
            bool isAutomatic) {
            WorkflowCheckResult effectiveResult = checkResult == null
                ? WorkflowCheckResult.CreateError("Kein Prüfergebnis vom Hintergrundprozess erhalten.")
                : checkResult.Clone();
            effectiveResult.EnsureDefaults();

            PlaceholderContext enrichedContext = EnrichContextFromResult(baseContext, effectiveResult);
            CaseActions actions = SelectCaseActions(profile, effectiveResult.Outcome);

            // Safe default: manual calls ALWAYS use displayInsteadOfSend: true; automated profiles only send if explicitly opted in.
            bool displayInsteadOfSend = !(isAutomatic && profile != null && profile.AutomaticMonitoring && AllowAutomaticSend);

            MailActionResult combined = ExecuteCaseActions(
                mailItem,
                actions,
                settings,
                effectiveResult,
                enrichedContext,
                mailboxName,
                displayInsteadOfSend);

            var runResult = new WorkflowMailRunResult {
                EntryId = entryId ?? "",
                StoreId = storeId ?? "",
                MailboxName = mailboxName ?? "",
                Subject = enrichedContext.Subject ?? "",
                Sender = !String.IsNullOrEmpty(enrichedContext.SenderAddress) ? enrichedContext.SenderAddress : (enrichedContext.SenderName ?? ""),
                Outcome = effectiveResult.Outcome,
                Summary = effectiveResult.Summary,
                CheckResult = effectiveResult,
                ActionResult = combined,
                ErrorMessage = effectiveResult.ErrorMessage
            };

            AppendLogSafe(source, runResult, effectiveResult);
            RaiseMailProcessed(runResult);
            return runResult;
        }

        private MailActionResult ExecuteCaseActions(
            object mailItem,
            CaseActions actions,
            WorkflowSettings settings,
            WorkflowCheckResult checkResult,
            PlaceholderContext context,
            string mailboxName,
            bool displayInsteadOfSend) {
            var combined = new MailActionResult { Succeeded = true };
            if (actions == null) {
                return combined;
            }
            actions.EnsureDefaults();

            // 1. SaveMailAsMsg FIRST so the exported .msg preserves the unmodified original email.
            string savedMsgPath = null;
            if (actions.SaveMail != null && actions.SaveMail.Enabled && actions.SaveMail.SaveAsMsg) {
                string msgFolder = ResolveMailSaveFolder(actions, settings);
                if (String.IsNullOrWhiteSpace(msgFolder)) {
                    combined.AddError("Kein Zielordner für die MSG-Ablage konfiguriert.");
                } else {
                    try {
                        string pattern = !String.IsNullOrWhiteSpace(actions.SaveMail.FileNamePattern)
                            ? actions.SaveMail.FileNamePattern
                            : "{Empfangsdatum}_{Betreff}";
                        string fallback = !String.IsNullOrWhiteSpace(context.Subject) ? context.Subject : "Nachricht";
                        string targetPath = InvoicePlaceholders.ResolveTargetPath(
                            msgFolder,
                            actions.SaveMail.SubFolderPattern,
                            pattern,
                            ".msg",
                            context,
                            fallback);
                        MailActionResult msgRes = OutlookMailActions.SaveMailAsMsg(mailItem, targetPath);
                        if (msgRes.Succeeded && !String.IsNullOrWhiteSpace(msgRes.OutputPath)) {
                            savedMsgPath = msgRes.OutputPath;
                        }
                        combined.MergeFrom(msgRes);
                    } catch (Exception ex) {
                        Diagnostics.Write("InboxWatcher SaveMailAsMsg path resolution failed", ex);
                        combined.AddError("MSG-Zielpfad konnte nicht aufgelöst werden: " + ex.Message);
                    }
                }
            }

            // 2. AssignCategory
            if (actions.AssignCategory && !String.IsNullOrWhiteSpace(actions.CategoryName)) {
                MailActionResult catRes = OutlookMailActions.AssignCategory(mailItem, actions.CategoryName);
                combined.MergeFrom(catRes);
            }

            // 3. WriteResultNote (strictly guarded by OutlookMailActions.MayModifyMail + active-content HTML rejection)
            if (actions.WriteResultToMail) {
                string plainNote = !String.IsNullOrWhiteSpace(checkResult.PlainNote)
                    ? checkResult.PlainNote
                    : BuildFallbackPlainNote(checkResult, actions.WriteResultWithDetails);
                string htmlBanner = checkResult.HtmlBanner ?? "";
                MailActionResult noteRes = OutlookMailActions.WriteResultNote(mailItem, plainNote, htmlBanner, true);
                combined.MergeFrom(noteRes);
            }

            // 4. ForwardMail (safe displayInsteadOfSend default!)
            if (actions.ForwardMail) {
                string forwardTarget = ResolveForwardTarget(actions, settings);
                if (String.IsNullOrWhiteSpace(forwardTarget)) {
                    combined.AddError("Weiterleitungsadresse fehlt.");
                } else {
                    MailActionResult fwdRes = OutlookMailActions.ForwardMail(mailItem, forwardTarget, displayInsteadOfSend);
                    combined.MergeFrom(fwdRes);
                }
            }

            // 5. SendNotification (safe displayInsteadOfSend default!)
            if (actions.SendNotification && !String.IsNullOrWhiteSpace(actions.NotificationAddress)) {
                string notifSubject = BuildNotificationSubject(checkResult, context);
                string notifBody = BuildNotificationBody(checkResult, context, mailboxName, savedMsgPath);
                List<string> reportAttachments = actions.NotificationWithReports
                    ? CollectNotificationReportPaths(checkResult)
                    : null;
                MailActionResult notifRes = OutlookMailActions.SendNotification(
                    _outlookApp,
                    actions.NotificationAddress,
                    notifSubject,
                    notifBody,
                    reportAttachments,
                    displayInsteadOfSend);
                combined.MergeFrom(notifRes);
            }

            // 6. MoveToFolder ALWAYS LAST so mailItem remains valid for all prior actions!
            if (actions.MoveToOutlookFolder && !String.IsNullOrWhiteSpace(actions.MoveTargetEntryId)) {
                MailActionResult moveRes = OutlookMailActions.MoveToFolder(
                    _outlookApp,
                    mailItem,
                    actions.MoveTargetEntryId,
                    actions.MoveTargetStoreId);
                combined.MergeFrom(moveRes);
            }

            return combined;
        }

        private WorkflowCheckRequest BuildCheckRequestFromMail(
            object mailItem,
            MailboxProfile profile,
            WorkflowSettings settings,
            string mailboxName,
            out string tempFolder,
            out PlaceholderContext baseContext) {
            tempFolder = JobProtocol.CreateFolder();

            string subject;
            string senderDisplay;
            string recipientsDisplay;
            string receivedDisplay;
            string body;
            bool isHtml;
            OutlookMailActions.ExtractMailForPdf(
                mailItem,
                out subject,
                out senderDisplay,
                out recipientsDisplay,
                out receivedDisplay,
                out body,
                out isHtml);

            string receivedIso = ReadMailReceivedIso(mailItem);
            string senderName = ReadMailSenderName(mailItem);
            string senderAddr = ReadMailSenderAddress(mailItem);
            List<string> recipientList = ReadMailRecipientsList(mailItem);
            string firstRecipient = recipientList.Count > 0 ? recipientList[0] : recipientsDisplay;

            var attachmentPaths = new List<string>();
            var attachmentNames = new List<string>();
            int budget = MaxCollectionItems;
            long bytesRemaining = MaxTotalAttachmentBytes;
            CollectMailAttachments(mailItem, tempFolder, 0, ref budget, ref bytesRemaining, attachmentPaths, attachmentNames);

            baseContext = new PlaceholderContext();
            baseContext.SenderName = senderName;
            baseContext.SenderAddress = senderAddr;
            baseContext.RecipientAddress = firstRecipient ?? "";
            baseContext.ReceivingAccount = !String.IsNullOrWhiteSpace(profile.AccountSmtp) ? profile.AccountSmtp : (mailboxName ?? "");
            baseContext.Subject = subject ?? "";
            baseContext.ReceivedAt = receivedIso;
            if (attachmentNames.Count > 0) {
                baseContext.AttachmentName = attachmentNames[0];
                string ext = Path.GetExtension(attachmentNames[0]);
                baseContext.AttachmentExtension = String.IsNullOrEmpty(ext) ? "" : ext.TrimStart('.');
                baseContext.AttachmentPosition = "1";
            }

            StorageTemplate primarySaveInvoice = ResolvePrimarySaveInvoice(profile, settings);
            MailStorageOptions primarySaveMail = profile.ValidActions != null && profile.ValidActions.SaveMail != null
                ? profile.ValidActions.SaveMail.Clone()
                : new MailStorageOptions();

            bool needMailPdf =
                (profile.ValidActions != null && profile.ValidActions.SaveMail != null && profile.ValidActions.SaveMail.Enabled && profile.ValidActions.SaveMail.SaveAsPdf) ||
                (profile.InvalidActions != null && profile.InvalidActions.SaveMail != null && profile.InvalidActions.SaveMail.Enabled && profile.InvalidActions.SaveMail.SaveAsPdf) ||
                (profile.NoInvoiceActions != null && profile.NoInvoiceActions.SaveMail != null && profile.NoInvoiceActions.SaveMail.Enabled && profile.NoInvoiceActions.SaveMail.SaveAsPdf);

            bool needEmbedAttachments = needMailPdf && (
                (profile.ValidActions != null && profile.ValidActions.SaveMail != null && profile.ValidActions.SaveMail.Enabled && profile.ValidActions.SaveMail.SaveAsPdf && profile.ValidActions.SaveMail.EmbedAttachmentsInPdf) ||
                (profile.InvalidActions != null && profile.InvalidActions.SaveMail != null && profile.InvalidActions.SaveMail.Enabled && profile.InvalidActions.SaveMail.SaveAsPdf && profile.InvalidActions.SaveMail.EmbedAttachmentsInPdf) ||
                (profile.NoInvoiceActions != null && profile.NoInvoiceActions.SaveMail != null && profile.NoInvoiceActions.SaveMail.Enabled && profile.NoInvoiceActions.SaveMail.SaveAsPdf && profile.NoInvoiceActions.SaveMail.EmbedAttachmentsInPdf));

            var mailPdfPaths = new List<string>();
            var mailPdfNames = new List<string>();
            if (needEmbedAttachments) {
                for (int i = 0; i < attachmentPaths.Count && mailPdfPaths.Count < 32; i++) {
                    mailPdfPaths.Add(attachmentPaths[i]);
                    mailPdfNames.Add(i < attachmentNames.Count ? attachmentNames[i] : Path.GetFileName(attachmentPaths[i]));
                }
                CollectExtraAttachmentsForPdf(mailItem, tempFolder, attachmentNames, mailPdfPaths, mailPdfNames);
            }

            bool writeDetails =
                (profile.ValidActions != null && profile.ValidActions.WriteResultWithDetails) ||
                (profile.InvalidActions != null && profile.InvalidActions.WriteResultWithDetails) ||
                (profile.NoInvoiceActions != null && profile.NoInvoiceActions.WriteResultWithDetails);

            var request = new WorkflowCheckRequest {
                ProtocolVersion = WorkflowCheckRequest.CurrentProtocolVersion,
                AttachmentPaths = attachmentPaths,
                AttachmentNames = attachmentNames,
                MailPdfAttachmentPaths = mailPdfPaths,
                MailPdfAttachmentNames = mailPdfNames,
                Criteria = settings.Criteria != null ? settings.Criteria.Clone() : new ValidationCriteria(),
                SaveInvoice = primarySaveInvoice,
                SaveMail = primarySaveMail,
                InvalidSaveInvoice = profile.InvalidActions != null && profile.InvalidActions.SaveInvoice != null
                    ? profile.InvalidActions.SaveInvoice.Clone()
                    : new StorageTemplate(),
                InvalidSaveMail = profile.InvalidActions != null && profile.InvalidActions.SaveMail != null
                    ? profile.InvalidActions.SaveMail.Clone()
                    : new MailStorageOptions(),
                NoInvoiceSaveMail = profile.NoInvoiceActions != null && profile.NoInvoiceActions.SaveMail != null
                    ? profile.NoInvoiceActions.SaveMail.Clone()
                    : new MailStorageOptions(),
                MailSubject = subject ?? "",
                MailSender = !String.IsNullOrEmpty(senderDisplay) ? senderDisplay : senderAddr,
                MailRecipients = recipientsDisplay ?? "",
                MailReceivedIso = !String.IsNullOrEmpty(receivedIso) ? receivedIso : receivedDisplay,
                MailBody = needMailPdf ? ClampBodyForProtocol(body) : "",
                MailIsHtml = needMailPdf && isHtml,
                GenerateMailPdf = needMailPdf,
                OutputBaseContext = WorkflowPlaceholderContext.FromPlaceholderContext(baseContext),
                WriteResultWithDetails = writeDetails
            };
            request.EnsureDefaults();
            return request;
        }

        private void CollectMailAttachments(
            object mailItem,
            string tempFolder,
            int depth,
            ref int budget,
            ref long bytesRemaining,
            List<string> paths,
            List<string> names) {
            if (mailItem == null || depth > MaxEmbeddedDepth || budget <= 0) return;

            object attachments = null;
            try {
                attachments = ((dynamic)mailItem).Attachments;
                if (attachments == null) return;
                int count = SafeInt(((dynamic)attachments).Count);
                for (int i = 1; i <= count && budget > 0; i++) {
                    budget--;
                    object attachment = null;
                    try {
                        attachment = ((dynamic)attachments).Item(i);
                        if (attachment == null) continue;

                        string rawName = SafeString(((dynamic)attachment).FileName);
                        string name = SanitizeAttachmentName(rawName, i);
                        int attachType = SafeInt(((dynamic)attachment).Type);
                        bool embeddedMsg = attachType == 5;
                        bool isEml = name.EndsWith(".eml", StringComparison.OrdinalIgnoreCase);

                        if (!embeddedMsg && OutlookMailActions.IsInlineOrHiddenImage(attachment, name)) {
                            continue;
                        }

                        if (!embeddedMsg && !isEml && !MailPolicy.IsInvoiceName(name)) {
                            continue;
                        }

                        int maxBytes = (embeddedMsg || isEml) ? MailPolicy.MaxMessage : MailPolicy.MaxFile;
                        int reportedSize = SafeInt(((dynamic)attachment).Size);
                        if (reportedSize < 0 || reportedSize > maxBytes || reportedSize > bytesRemaining) {
                            continue;
                        }

                        JobProtocol.CheckFolder(tempFolder);
                        string savedPath = Path.Combine(
                            tempFolder,
                            Guid.NewGuid().ToString("N") + (embeddedMsg ? ".msg" : ".bin"));
                        ((dynamic)attachment).SaveAsFile(savedPath);

                        if (!File.Exists(savedPath)) continue;
                        FileAttributes attrs = File.GetAttributes(savedPath);
                        if ((attrs & FileAttributes.ReparsePoint) != 0) continue;

                        long actualLen = new FileInfo(savedPath).Length;
                        if (actualLen < 0 || actualLen > maxBytes || actualLen > bytesRemaining) {
                            try { File.Delete(savedPath); } catch { }
                            continue;
                        }
                        bytesRemaining -= actualLen;

                        if (embeddedMsg) {
                            if (_outlookApp != null) {
                                object session = null;
                                object inner = null;
                                try {
                                    session = ((dynamic)_outlookApp).Session;
                                    if (session != null) {
                                        inner = ((dynamic)session).OpenSharedItem(savedPath);
                                        if (IsMailItem(inner)) {
                                            CollectMailAttachments(inner, tempFolder, depth + 1, ref budget, ref bytesRemaining, paths, names);
                                        }
                                    }
                                } catch (Exception ex) {
                                    Diagnostics.Write("InboxWatcher embedded MSG extraction failed", ex);
                                } finally {
                                    Release(inner);
                                    Release(session);
                                }
                            }
                        } else {
                            paths.Add(savedPath);
                            names.Add(name);
                        }
                    } catch (Exception ex) {
                        Diagnostics.Write("InboxWatcher attachment extract skipped", ex);
                    } finally {
                        Release(attachment);
                    }
                }
            } catch (Exception ex) {
                Diagnostics.Write("InboxWatcher Attachments iteration failed", ex);
            } finally {
                Release(attachments);
            }
        }

        internal WorkflowCheckResult RunIsolatedWorker(WorkflowCheckRequest request) {
            return ExecuteWorkerSafely(request);
        }

        private WorkflowCheckResult ExecuteWorkerSafely(WorkflowCheckRequest request) {
            try {
                WorkflowCheckResult result = _worker(request);
                if (result == null) {
                    return WorkflowCheckResult.CreateError("Der Prüfprozess lieferte kein Ergebnis zurück.");
                }
                result.EnsureDefaults();
                return result;
            } catch (Exception ex) {
                Diagnostics.Write("InboxWatcher worker invocation failed", ex);
                return WorkflowCheckResult.CreateError("Fehler bei der isolierten Rechnungsprüfung: " + ex.Message);
            }
        }

        private static void CollectExtraAttachmentsForPdf(
            object mailItem,
            string tempFolder,
            List<string> alreadyCollectedNames,
            List<string> paths,
            List<string> names) {
            if (mailItem == null || paths.Count >= 32) return;
            long totalBytes = 0;
            for (int i = 0; i < paths.Count; i++) {
                try { if (File.Exists(paths[i])) totalBytes += new FileInfo(paths[i]).Length; } catch { }
            }
            object attachments = null;
            try {
                attachments = ((dynamic)mailItem).Attachments;
                if (attachments == null) return;
                int count = SafeInt(((dynamic)attachments).Count);
                for (int i = 1; i <= count && paths.Count < 32; i++) {
                    object attachment = null;
                    try {
                        attachment = ((dynamic)attachments).Item(i);
                        if (attachment == null) continue;
                        int attachType = SafeInt(((dynamic)attachment).Type);
                        if (attachType == 5) continue;
                        string name = SanitizeAttachmentName(SafeString(((dynamic)attachment).FileName), i);
                        if (OutlookMailActions.IsInlineOrHiddenImage(attachment, name)) continue;
                        // Already captured by CollectMailAttachments (preserves same-named non-invoice attachments).
                        if (MailPolicy.IsInvoiceName(name) || name.EndsWith(".eml", StringComparison.OrdinalIgnoreCase)) continue;
                        int maxSingle = 20 * 1024 * 1024;
                        long maxTotal = 64L * 1024 * 1024;
                        int reported = SafeInt(((dynamic)attachment).Size);
                        if (reported < 0 || reported > maxSingle || totalBytes + reported > maxTotal) continue;
                        JobProtocol.CheckFolder(tempFolder);
                        string savedPath = Path.Combine(tempFolder, Guid.NewGuid().ToString("N") + ".bin");
                        ((dynamic)attachment).SaveAsFile(savedPath);
                        if (!File.Exists(savedPath)) continue;
                        if ((File.GetAttributes(savedPath) & FileAttributes.ReparsePoint) != 0) {
                            try { File.Delete(savedPath); } catch { }
                            continue;
                        }
                        long len = new FileInfo(savedPath).Length;
                        if (len < 0 || len > maxSingle || totalBytes + len > maxTotal) {
                            try { File.Delete(savedPath); } catch { }
                            continue;
                        }
                        totalBytes += len;
                        paths.Add(savedPath);
                        names.Add(name);
                    } catch (Exception ex) {
                        Diagnostics.Write("PDF extra attachment skipped", ex);
                    } finally {
                        Release(attachment);
                    }
                }
            } catch (Exception ex) {
                Diagnostics.Write("CollectExtraAttachmentsForPdf failed", ex);
            } finally {
                Release(attachments);
            }
        }

        private WorkflowCheckResult RunPreviewProcessWorker(WorkflowCheckRequest request) {
            if (request == null) {
                return WorkflowCheckResult.CreateError("Prüfauftrag fehlt.");
            }
            request.EnsureDefaults();

            // Fast-path: no candidate attachments and no PDF export needed -> avoid unnecessary child process spawn.
            if (request.AttachmentPaths.Count == 0 && !request.GenerateMailPdf) {
                return new WorkflowCheckResult {
                    ProtocolVersion = WorkflowCheckResult.CurrentProtocolVersion,
                    Outcome = WorkflowCheckOutcomes.NoInvoice,
                    Summary = "Keine E-Rechnungsanhänge in der E-Mail gefunden."
                };
            }

            string exe = PreviewExecutablePath;
            if (String.IsNullOrWhiteSpace(exe) || !File.Exists(exe)) {
                return WorkflowCheckResult.CreateError("OutlookPreview.exe wurde für die isolierte Prüfung nicht gefunden.");
            }
            if ((File.GetAttributes(exe) & FileAttributes.ReparsePoint) != 0) {
                return WorkflowCheckResult.CreateError("OutlookPreview.exe darf keine symbolische Verknüpfung sein.");
            }

            string ipcFolder = null;
            try {
                ipcFolder = JobProtocol.CreateFolder();
                string reqPath = Path.Combine(ipcFolder, RequestFileName);
                string resPath = Path.Combine(ipcFolder, ResultFileName);
                WorkflowCheckProtocol.WriteRequest(reqPath, request);

                int timeoutMs = WorkerTimeoutMs;
                if (timeoutMs < 5000) timeoutMs = 5000;
                if (timeoutMs > 600000) timeoutMs = 600000;

                var startInfo = new ProcessStartInfo(
                    exe,
                    "--workflow-check \"" + reqPath + "\" \"" + resPath + "\"");
                startInfo.UseShellExecute = false;
                startInfo.CreateNoWindow = true;
                startInfo.WindowStyle = ProcessWindowStyle.Hidden;
                startInfo.WorkingDirectory = Path.GetDirectoryName(exe);

                using (Process process = Process.Start(startInfo)) {
                    if (process == null) {
                        return WorkflowCheckResult.CreateError("OutlookPreview.exe konnte nicht gestartet werden.");
                    }
                    if (!process.WaitForExit(timeoutMs)) {
                        try { process.Kill(); } catch { }
                        return WorkflowCheckResult.CreateError("Die isolierte Rechnungsprüfung hat das Zeitlimit überschritten.");
                    }

                    if (File.Exists(resPath)) {
                        WorkflowCheckResult parsed = WorkflowCheckProtocol.ReadResult(resPath);
                        if (process.ExitCode != 0 &&
                            !String.Equals(parsed.Outcome, WorkflowCheckOutcomes.Error, StringComparison.Ordinal) &&
                            String.IsNullOrWhiteSpace(parsed.ErrorMessage)) {
                            parsed.ErrorMessage = "Prüfprozess endete mit Exitcode " + process.ExitCode.ToString(CultureInfo.InvariantCulture) + ".";
                        }
                        return parsed;
                    }

                    return WorkflowCheckResult.CreateError(
                        "Der isolierte Prüfprozess lieferte keine Ergebnisdatei (Exitcode " +
                        process.ExitCode.ToString(CultureInfo.InvariantCulture) + ").");
                }
            } catch (Exception ex) {
                Diagnostics.Write("RunPreviewProcessWorker failed", ex);
                return WorkflowCheckResult.CreateError("Isolierte Rechnungsprüfung fehlgeschlagen: " + ex.Message);
            } finally {
                CleanWorkflowFolder(ipcFolder);
            }
        }

        private void InvokeOnSyncContext(SynchronizationContext syncContext, Action action) {
            using (var done = new ManualResetEvent(false)) {
                Exception capturedError = null;
                syncContext.Post(delegate(object state) {
                    try {
                        if (!IsStopping()) {
                            action();
                        }
                    } catch (Exception ex) {
                        capturedError = ex;
                    } finally {
                        try { done.Set(); } catch (ObjectDisposedException) { }
                    }
                }, null);

                try {
                    WaitHandle.WaitAny(new WaitHandle[] { done, _stopEvent });
                } catch (ObjectDisposedException) { }

                if (capturedError != null) {
                    Diagnostics.Write("InboxWatcher UI-dispatched action failed", capturedError);
                }
            }
        }

        private object TryGetMailItemFromId(string entryId, string storeId, out bool ownsComRef) {
            ownsComRef = false;
            if (_outlookApp == null || String.IsNullOrEmpty(entryId)) {
                return null;
            }
            object session = null;
            try {
                session = ((dynamic)_outlookApp).Session;
                if (session == null) return null;
                object item = String.IsNullOrEmpty(storeId)
                    ? ((dynamic)session).GetItemFromID(entryId)
                    : ((dynamic)session).GetItemFromID(entryId, storeId);
                if (item != null && IsMailItem(item)) {
                    ownsComRef = Marshal.IsComObject(item);
                    return item;
                }
                Release(item);
                return null;
            } catch (Exception ex) {
                Diagnostics.Write("InboxWatcher GetItemFromID unavailable", ex);
                return null;
            } finally {
                Release(session);
            }
        }

        private void AppendLogSafe(string source, WorkflowMailRunResult runResult, WorkflowCheckResult checkResult) {
            try {
                var entry = new ProcessingLogEntry();
                entry.Action = String.IsNullOrWhiteSpace(source) ? "Workflow" : source.Trim();
                entry.Outcome = runResult.Outcome ?? WorkflowCheckOutcomes.Error;
                entry.Mailbox = runResult.MailboxName ?? "";
                entry.Subject = runResult.Subject ?? "";
                entry.Sender = runResult.Sender ?? "";

                if (checkResult != null && checkResult.PerAttachmentResults != null && checkResult.PerAttachmentResults.Count > 0) {
                    var names = new List<string>();
                    for (int i = 0; i < checkResult.PerAttachmentResults.Count; i++) {
                        WorkflowAttachmentResult ar = checkResult.PerAttachmentResults[i];
                        if (ar == null) continue;
                        if (!String.IsNullOrWhiteSpace(ar.AttachmentName)) {
                            names.Add(ar.AttachmentName);
                        }
                        if (String.IsNullOrEmpty(entry.InvoiceNumber) && !String.IsNullOrWhiteSpace(ar.InvoiceNumber)) {
                            entry.InvoiceNumber = ar.InvoiceNumber;
                        }
                    }
                    entry.AttachmentName = String.Join("; ", names.ToArray());
                }

                var detailParts = new List<string>();
                if (!String.IsNullOrWhiteSpace(runResult.Summary)) {
                    detailParts.Add(runResult.Summary.Trim());
                }
                if (runResult.ActionResult != null) {
                    if (runResult.ActionResult.ExecutedActions != null && runResult.ActionResult.ExecutedActions.Count > 0) {
                        detailParts.Add("Aktionen: " + String.Join("; ", runResult.ActionResult.ExecutedActions.ToArray()));
                    }
                    if (runResult.ActionResult.Warnings != null && runResult.ActionResult.Warnings.Count > 0) {
                        detailParts.Add("Hinweise: " + String.Join("; ", runResult.ActionResult.Warnings.ToArray()));
                    }
                    if (runResult.ActionResult.Errors != null && runResult.ActionResult.Errors.Count > 0) {
                        detailParts.Add("Fehler: " + String.Join("; ", runResult.ActionResult.Errors.ToArray()));
                    }
                }
                if (!String.IsNullOrWhiteSpace(runResult.ErrorMessage) &&
                    (detailParts.Count == 0 || detailParts[0].IndexOf(runResult.ErrorMessage, StringComparison.OrdinalIgnoreCase) < 0)) {
                    detailParts.Add(runResult.ErrorMessage.Trim());
                }
                entry.Details = String.Join(" | ", detailParts.ToArray());

                if (checkResult != null && checkResult.SavedFiles != null && checkResult.SavedFiles.Count > 0) {
                    entry.TargetPath = checkResult.SavedFiles[0];
                } else if (runResult.ActionResult != null && !String.IsNullOrWhiteSpace(runResult.ActionResult.OutputPath)) {
                    entry.TargetPath = runResult.ActionResult.OutputPath;
                }

                ProcessingLogStore.Append(entry, _logPath);
            } catch (Exception ex) {
                Diagnostics.Write("InboxWatcher ProcessingLogStore.Append failed", ex);
            }
        }

        private void RaiseMailProcessed(WorkflowMailRunResult result) {
            Action<WorkflowMailRunResult> handler = MailProcessed;
            if (handler == null || result == null) return;
            try {
                handler(result);
            } catch (Exception ex) {
                Diagnostics.Write("InboxWatcher MailProcessed listener failed", ex);
            }
        }

        private static void RecordBatchOutcome(WorkflowBatchSummary summary, WorkflowMailRunResult run) {
            summary.ProcessedCount++;
            summary.Results.Add(run);
            switch (WorkflowCheckOutcomes.Normalize(run.Outcome)) {
                case WorkflowCheckOutcomes.Valid:
                case WorkflowCheckOutcomes.ValidWithWarnings:
                    summary.ValidCount++;
                    break;
                case WorkflowCheckOutcomes.Invalid:
                    summary.InvalidCount++;
                    break;
                case WorkflowCheckOutcomes.NotValidatable:
                    summary.NotValidatableCount++;
                    break;
                case WorkflowCheckOutcomes.NoInvoice:
                    summary.NoInvoiceCount++;
                    break;
                default:
                    summary.ErrorCount++;
                    break;
            }
        }

        private static bool AnyProfileMatchesStore(List<MailboxProfile> profiles, string storeId, string accountSmtp) {
            for (int i = 0; i < profiles.Count; i++) {
                if (ProfileMatchesStore(profiles[i], storeId, accountSmtp)) {
                    return true;
                }
            }
            return false;
        }

        private static bool ProfileMatchesStore(MailboxProfile profile, string storeId, string accountSmtp) {
            if (profile == null) return false;
            if (profile.AllMailboxes) return true;
            if (!String.IsNullOrWhiteSpace(profile.StoreId) &&
                !String.IsNullOrWhiteSpace(storeId) &&
                String.Equals(profile.StoreId.Trim(), storeId.Trim(), StringComparison.OrdinalIgnoreCase)) {
                return true;
            }
            if (!String.IsNullOrWhiteSpace(profile.AccountSmtp) &&
                !String.IsNullOrWhiteSpace(accountSmtp) &&
                String.Equals(profile.AccountSmtp.Trim(), accountSmtp.Trim(), StringComparison.OrdinalIgnoreCase)) {
                return true;
            }
            return false;
        }

        private static MailboxProfile ResolveAutomaticProfile(
            WorkflowSettings settings,
            string storeId,
            string accountSmtp,
            IList<string> recipients) {
            if (settings == null || settings.Mailboxes == null) return null;
            MailboxProfile best = null;
            int bestScore = -1;
            for (int i = 0; i < settings.Mailboxes.Count; i++) {
                MailboxProfile p = settings.Mailboxes[i];
                if (p == null || !p.AutomaticMonitoring) continue;
                if (!ProfileMatchesStore(p, storeId, accountSmtp)) continue;
                if (!MatchesRecipientFilter(p.RecipientAddressFilter, recipients)) continue;

                int score = (p.AllMailboxes ? 0 : 2) + (String.IsNullOrWhiteSpace(p.RecipientAddressFilter) ? 0 : 1);
                if (score > bestScore) {
                    bestScore = score;
                    best = p;
                }
            }
            return best;
        }

        private static MailboxProfile ResolveManualProfile(
            WorkflowSettings settings,
            string storeId,
            IList<string> recipients) {
            if (settings == null || settings.Mailboxes == null) return null;
            MailboxProfile best = null;
            int bestScore = -1;
            for (int i = 0; i < settings.Mailboxes.Count; i++) {
                MailboxProfile p = settings.Mailboxes[i];
                if (p == null) continue;
                if (!ProfileMatchesStore(p, storeId, "")) continue;
                if (!MatchesRecipientFilter(p.RecipientAddressFilter, recipients)) continue;

                int score = (p.AllMailboxes ? 0 : 2) + (String.IsNullOrWhiteSpace(p.RecipientAddressFilter) ? 0 : 1);
                if (score > bestScore) {
                    bestScore = score;
                    best = p;
                }
            }
            return best;
        }

        private static StorageTemplate ResolvePrimarySaveInvoice(MailboxProfile profile, WorkflowSettings settings) {
            if (profile != null && profile.ValidActions != null && profile.ValidActions.SaveInvoice != null && profile.ValidActions.SaveInvoice.Enabled) {
                return profile.ValidActions.SaveInvoice.Clone();
            }
            if (settings != null && settings.DefaultStorage != null && settings.DefaultStorage.Enabled) {
                return settings.DefaultStorage.Clone();
            }
            return new StorageTemplate();
        }

        private static string ResolveMailSaveFolder(CaseActions actions, WorkflowSettings settings) {
            if (actions.SaveMail != null && !String.IsNullOrWhiteSpace(actions.SaveMail.FolderPath)) {
                return actions.SaveMail.FolderPath.Trim();
            }
            if (actions.SaveInvoice != null && !String.IsNullOrWhiteSpace(actions.SaveInvoice.FolderPath)) {
                return actions.SaveInvoice.FolderPath.Trim();
            }
            if (settings != null && settings.DefaultStorage != null && !String.IsNullOrWhiteSpace(settings.DefaultStorage.FolderPath)) {
                return settings.DefaultStorage.FolderPath.Trim();
            }
            return "";
        }

        private static string ResolveForwardTarget(CaseActions actions, WorkflowSettings settings) {
            if (actions.ForwardToDatev && settings != null && !String.IsNullOrWhiteSpace(settings.DatevAddress)) {
                return settings.DatevAddress.Trim();
            }
            return (actions.ForwardAddress ?? "").Trim();
        }

        private static PlaceholderContext EnrichContextFromResult(PlaceholderContext baseContext, WorkflowCheckResult result) {
            var enriched = WorkflowPlaceholderContext.FromPlaceholderContext(baseContext).ToPlaceholderContext();
            if (result != null) {
                enriched.ValidationResult = WorkflowCheckOutcomes.GermanLabel(result.Outcome);
                if (result.PerAttachmentResults != null && result.PerAttachmentResults.Count > 0) {
                    WorkflowAttachmentResult first = result.PerAttachmentResults[0];
                    if (first != null) {
                        if (!String.IsNullOrWhiteSpace(first.InvoiceNumber)) enriched.InvoiceNumber = first.InvoiceNumber;
                        if (!String.IsNullOrWhiteSpace(first.SellerName)) enriched.SellerName = first.SellerName;
                        if (!String.IsNullOrWhiteSpace(first.InvoiceDateIso)) enriched.InvoiceDateIso = first.InvoiceDateIso;
                        if (!String.IsNullOrWhiteSpace(first.FormatLabel)) enriched.FormatLabel = first.FormatLabel;
                        if (!String.IsNullOrWhiteSpace(first.AttachmentName)) enriched.AttachmentName = first.AttachmentName;
                    }
                }
            }
            return enriched;
        }

        private static string BuildFallbackPlainNote(WorkflowCheckResult result, bool includeDetails) {
            var sb = new StringBuilder();
            sb.Append(OutlookMailActions.NoteMarker).Append("\r\n");
            sb.Append(ProductInfo.Title).Append(" · Ergebnis: ").Append(WorkflowCheckOutcomes.GermanLabel(result.Outcome)).Append("\r\n");
            if (!String.IsNullOrWhiteSpace(result.Summary)) {
                sb.Append(result.Summary.Trim()).Append("\r\n");
            }
            if (includeDetails && result.PerAttachmentResults != null && result.PerAttachmentResults.Count > 0) {
                for (int i = 0; i < result.PerAttachmentResults.Count; i++) {
                    WorkflowAttachmentResult item = result.PerAttachmentResults[i];
                    if (item == null) continue;
                    sb.Append("- ").Append(item.AttachmentName)
                        .Append(": ").Append(WorkflowCheckOutcomes.GermanLabel(item.Outcome));
                    if (!String.IsNullOrWhiteSpace(item.Summary)) {
                        sb.Append(" (").Append(item.Summary.Trim()).Append(")");
                    }
                    sb.Append("\r\n");
                }
            }
            sb.Append("Formale Prüfung; keine Aussage zu Echtheit, Zahlung oder rechtlicher Freigabe.");
            return sb.ToString();
        }

        private static string BuildNotificationSubject(WorkflowCheckResult result, PlaceholderContext context) {
            string label = WorkflowCheckOutcomes.GermanLabel(result.Outcome);
            string subj = context != null ? (context.Subject ?? "").Trim() : "";
            if (subj.Length > 120) subj = subj.Substring(0, 120);
            if (subj.Length == 0) {
                return ProductInfo.Title + ": " + label;
            }
            return ProductInfo.Title + ": " + label + " – " + subj;
        }

        private static string BuildNotificationBody(
            WorkflowCheckResult result,
            PlaceholderContext context,
            string mailboxName,
            string extraSavedPath) {
            var sb = new StringBuilder();
            sb.AppendLine(ProductInfo.Title + " – Prüfbenachrichtigung");
            sb.AppendLine("Ergebnis: " + WorkflowCheckOutcomes.GermanLabel(result.Outcome));
            if (!String.IsNullOrWhiteSpace(mailboxName)) {
                sb.AppendLine("Postfach: " + mailboxName.Trim());
            }
            if (context != null) {
                if (!String.IsNullOrWhiteSpace(context.Subject)) sb.AppendLine("Betreff: " + context.Subject.Trim());
                if (!String.IsNullOrWhiteSpace(context.SenderAddress)) sb.AppendLine("Absender: " + context.SenderAddress.Trim());
                if (!String.IsNullOrWhiteSpace(context.InvoiceNumber)) sb.AppendLine("Rechnungsnummer: " + context.InvoiceNumber.Trim());
            }
            if (!String.IsNullOrWhiteSpace(result.Summary)) {
                sb.AppendLine();
                sb.AppendLine(result.Summary.Trim());
            }
            if ((result.SavedFiles != null && result.SavedFiles.Count > 0) || !String.IsNullOrWhiteSpace(extraSavedPath)) {
                sb.AppendLine();
                sb.AppendLine("Gespeicherte Dateien:");
                if (result.SavedFiles != null) {
                    for (int i = 0; i < result.SavedFiles.Count; i++) {
                        sb.AppendLine("- " + result.SavedFiles[i]);
                    }
                }
                if (!String.IsNullOrWhiteSpace(extraSavedPath)) {
                    sb.AppendLine("- " + extraSavedPath);
                }
            }
            sb.AppendLine();
            sb.AppendLine("Hinweis: Eine formale E-Rechnungsprüfung ersetzt keine Schadsoftware- oder fachliche/steuerliche Prüfung.");
            return sb.ToString();
        }

        private static List<string> CollectNotificationReportPaths(WorkflowCheckResult result) {
            var paths = new List<string>();
            if (result == null) return paths;
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            if (result.ReportFiles != null && result.ReportFiles.Count > 0) {
                for (int i = 0; i < result.ReportFiles.Count && paths.Count < 20; i++) {
                    string p = result.ReportFiles[i];
                    if (!String.IsNullOrWhiteSpace(p) && File.Exists(p) && seen.Add(p)) {
                        paths.Add(p);
                    }
                }
                return paths;
            }

            if (result.SavedFiles != null) {
                for (int i = 0; i < result.SavedFiles.Count && paths.Count < 20; i++) {
                    string p = result.SavedFiles[i];
                    if (!String.IsNullOrWhiteSpace(p) &&
                        p.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) &&
                        File.Exists(p) &&
                        seen.Add(p)) {
                        paths.Add(p);
                    }
                }
            }
            return paths;
        }

        private static void CleanWorkflowFolder(string folder) {
            if (String.IsNullOrWhiteSpace(folder)) return;
            try {
                JobProtocol.CheckFolder(folder);
                string[] files = Directory.GetFiles(folder);
                for (int i = 0; i < files.Length; i++) {
                    string file = files[i];
                    string name = Path.GetFileName(file);
                    if (String.Equals(name, RequestFileName, StringComparison.OrdinalIgnoreCase) ||
                        String.Equals(name, ResultFileName, StringComparison.OrdinalIgnoreCase) ||
                        name.StartsWith(".bs-tmp-", StringComparison.OrdinalIgnoreCase)) {
                        if ((File.GetAttributes(file) & FileAttributes.ReparsePoint) == 0) {
                            File.Delete(file);
                        }
                    }
                }
                JobProtocol.Clean(folder);
            } catch {
                // Never throw during temp cleanup.
            }
        }

        private static bool IsMailItem(object item) {
            if (item == null) return false;
            try {
                return (int)((dynamic)item).Class == OlMailClass;
            } catch {
                return false;
            }
        }

        private static string ReadMailEntryId(object mailItem) {
            try { return SafeString(((dynamic)mailItem).EntryID).Trim(); } catch { return ""; }
        }

        private static string ReadMailStoreId(object mailItem, string fallbackStoreId) {
            object parent = null;
            try {
                parent = ((dynamic)mailItem).Parent;
                if (parent != null) {
                    string sid = SafeString(((dynamic)parent).StoreID).Trim();
                    if (!String.IsNullOrEmpty(sid)) return sid;
                }
            } catch {
            } finally {
                Release(parent);
            }
            return fallbackStoreId ?? "";
        }

        private static string ReadMailSubject(object mailItem) {
            try { return SafeString(((dynamic)mailItem).Subject).Trim(); } catch { return ""; }
        }

        private static string ReadMailSenderName(object mailItem) {
            try { return SafeString(((dynamic)mailItem).SenderName).Trim(); } catch { return ""; }
        }

        private static string ReadMailSenderAddress(object mailItem) {
            string addr = "";
            try { addr = SafeString(((dynamic)mailItem).SenderEmailAddress).Trim(); } catch { }
            try {
                if (String.Equals(SafeString(((dynamic)mailItem).SenderEmailType), "EX", StringComparison.OrdinalIgnoreCase)) {
                    object props = null;
                    try {
                        props = ((dynamic)mailItem).PropertyAccessor;
                        if (props != null) {
                            string smtp = SafeString(((dynamic)props).GetProperty(SenderSmtpProperty)).Trim();
                            if (!String.IsNullOrEmpty(smtp)) addr = smtp;
                        }
                    } finally {
                        Release(props);
                    }
                }
            } catch { }
            return addr;
        }

        private static string ReadMailReceivedIso(object mailItem) {
            try {
                DateTime dt = (DateTime)((dynamic)mailItem).ReceivedTime;
                if (dt.Year > 1900 && dt.Year < 4500) {
                    return dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
                }
            } catch { }
            try {
                DateTime created = (DateTime)((dynamic)mailItem).CreationTime;
                if (created.Year > 1900 && created.Year < 4500) {
                    return created.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
                }
            } catch { }
            return "";
        }

        private static List<string> ReadMailRecipientsList(object mailItem) {
            var list = new List<string>();
            object recipients = null;
            try {
                recipients = ((dynamic)mailItem).Recipients;
                if (recipients != null) {
                    int count = Math.Min(100, SafeInt(((dynamic)recipients).Count));
                    for (int i = 1; i <= count; i++) {
                        object rec = null;
                        object addrEntry = null;
                        object props = null;
                        try {
                            rec = ((dynamic)recipients).Item(i);
                            if (rec == null) continue;
                            string addr = SafeString(((dynamic)rec).Address).Trim();
                            try {
                                addrEntry = ((dynamic)rec).AddressEntry;
                                if (addrEntry != null &&
                                    String.Equals(SafeString(((dynamic)addrEntry).Type), "EX", StringComparison.OrdinalIgnoreCase)) {
                                    props = ((dynamic)addrEntry).PropertyAccessor;
                                    if (props != null) {
                                        string smtp = SafeString(((dynamic)props).GetProperty(RecipientSmtpProperty)).Trim();
                                        if (!String.IsNullOrEmpty(smtp)) addr = smtp;
                                    }
                                }
                            } catch { }
                            if (!String.IsNullOrEmpty(addr)) list.Add(addr);
                        } catch {
                        } finally {
                            Release(props);
                            Release(addrEntry);
                            Release(rec);
                        }
                    }
                }
            } catch {
            } finally {
                Release(recipients);
            }

            if (list.Count == 0) {
                try {
                    string to = SafeString(((dynamic)mailItem).To);
                    if (!String.IsNullOrWhiteSpace(to)) {
                        string[] parts = to.Split(new char[] { ';', ',' }, StringSplitOptions.RemoveEmptyEntries);
                        for (int i = 0; i < parts.Length; i++) {
                            string clean = parts[i].Trim();
                            if (clean.Length > 0) list.Add(clean);
                        }
                    }
                } catch { }
            }
            return list;
        }

        private static string ExtractBareEmail(string value) {
            if (String.IsNullOrWhiteSpace(value)) return "";
            string trimmed = value.Trim();
            int lt = trimmed.IndexOf('<');
            int gt = trimmed.IndexOf('>');
            if (lt >= 0 && gt > lt + 1) {
                trimmed = trimmed.Substring(lt + 1, gt - lt - 1).Trim();
            }
            return trimmed;
        }

        private static bool LooksLikeEmail(string value) {
            if (String.IsNullOrWhiteSpace(value)) return false;
            int at = value.IndexOf('@');
            return at > 0 && at == value.LastIndexOf('@') && at < value.Length - 1 &&
                value.IndexOf('.', at + 1) > at + 1;
        }

        private static string SanitizeAttachmentName(string rawName, int index) {
            if (String.IsNullOrWhiteSpace(rawName) || rawName.Length > 1024) {
                return "Anhang " + index.ToString(CultureInfo.InvariantCulture);
            }
            string clean = rawName.Replace('\r', ' ').Replace('\n', ' ').Replace('\0', ' ').Trim();
            if (clean.Length > 240) {
                clean = clean.Substring(0, 200) + "..." + clean.Substring(clean.Length - 30);
            }
            return clean;
        }

        private bool IsStopping() {
            if (_disposed) return true;
            try {
                return _stopEvent.WaitOne(0);
            } catch (ObjectDisposedException) {
                return true;
            }
        }

        private static string ClampBodyForProtocol(string body) {
            if (String.IsNullOrEmpty(body)) return "";
            if (body.Length <= MaxProtocolMailBodyChars) return body;
            int len = MaxProtocolMailBodyChars;
            if (len > 0 && Char.IsHighSurrogate(body[len - 1])) len--;
            return body.Substring(0, len);
        }

        private void ThrowIfDisposed() {
            if (_disposed) {
                throw new ObjectDisposedException("InboxWatcher");
            }
        }

        private static string SafeString(object value) {
            return value == null ? "" : Convert.ToString(value, CultureInfo.InvariantCulture) ?? "";
        }

        private static int SafeInt(object value) {
            if (value == null) return 0;
            try { return Convert.ToInt32(value, CultureInfo.InvariantCulture); } catch { return 0; }
        }

        private static void Release(object comObject) {
            try {
                if (comObject != null && Marshal.IsComObject(comObject)) {
                    Marshal.ReleaseComObject(comObject);
                }
            } catch (Exception ex) {
                Diagnostics.Write("InboxWatcher COM release failed", ex);
            }
        }
    }
}
