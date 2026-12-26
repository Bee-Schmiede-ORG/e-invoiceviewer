using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;

namespace EInvoiceViewer.OutlookClassic {
    /// <summary>
    /// Describes an Outlook mailbox / store discovered via late-bound Outlook COM.
    /// </summary>
    public sealed class OutlookMailboxInfo {
        public string DisplayName { get; set; }
        public string SmtpAddress { get; set; }
        public string StoreId { get; set; }
        public string RootFolderPath { get; set; }
        public bool IsDefaultStore { get; set; }
        public bool IsDataFileStore { get; set; }
        public int ExchangeStoreType { get; set; }

        public OutlookMailboxInfo() {
            DisplayName = "";
            SmtpAddress = "";
            StoreId = "";
            RootFolderPath = "";
        }

        public override string ToString() {
            if (!String.IsNullOrEmpty(SmtpAddress) &&
                !String.Equals(DisplayName, SmtpAddress, StringComparison.OrdinalIgnoreCase)) {
                return DisplayName + " (" + SmtpAddress + ")";
            }
            return String.IsNullOrEmpty(DisplayName) ? SmtpAddress : DisplayName;
        }
    }

    /// <summary>
    /// Aggregates executed mail actions, non-fatal warnings, and error diagnostics
    /// for Belegvisier's 3-Way Mail Actions engine.
    /// </summary>
    public sealed class MailActionResult {
        public bool Succeeded { get; set; }
        public string OutputPath { get; set; }
        public List<string> ExecutedActions { get; set; }
        public List<string> Warnings { get; set; }
        public List<string> Errors { get; set; }

        public bool HasErrors {
            get { return Errors != null && Errors.Count > 0; }
        }

        public MailActionResult() {
            ExecutedActions = new List<string>();
            Warnings = new List<string>();
            Errors = new List<string>();
        }

        public void AddAction(string action) {
            if (!String.IsNullOrWhiteSpace(action)) {
                ExecutedActions.Add(action.Trim());
            }
        }

        public void AddWarning(string warning) {
            if (!String.IsNullOrWhiteSpace(warning)) {
                Warnings.Add(warning.Trim());
            }
        }

        public void AddError(string error) {
            if (!String.IsNullOrWhiteSpace(error)) {
                Errors.Add(error.Trim());
                Succeeded = false;
            }
        }

        public void MergeFrom(MailActionResult other) {
            if (other == null) {
                return;
            }
            if (other.ExecutedActions != null) {
                for (int i = 0; i < other.ExecutedActions.Count; i++) {
                    AddAction(other.ExecutedActions[i]);
                }
            }
            if (other.Warnings != null) {
                for (int i = 0; i < other.Warnings.Count; i++) {
                    AddWarning(other.Warnings[i]);
                }
            }
            if (other.Errors != null) {
                for (int i = 0; i < other.Errors.Count; i++) {
                    AddError(other.Errors[i]);
                }
            }
            if (!String.IsNullOrEmpty(other.OutputPath)) {
                OutputPath = other.OutputPath;
            }
            if (!other.Succeeded) {
                Succeeded = false;
            }
        }

        public static MailActionResult Success(string action, string outputPath) {
            var result = new MailActionResult {
                Succeeded = true,
                OutputPath = outputPath
            };
            if (!String.IsNullOrWhiteSpace(action)) {
                result.AddAction(action);
            }
            return result;
        }

        public static MailActionResult Failure(string error) {
            var result = new MailActionResult { Succeeded = false };
            result.AddError(String.IsNullOrWhiteSpace(error) ? "Unbekannter Outlook-Fehler." : error);
            return result;
        }
    }

    /// <summary>
    /// Standalone, license-free, late-bound Outlook Classic COM helpers for Belegvisier's
    /// 3-Way Mail Actions (categorize, move, save MSG, extract for PDF, safe result notes,
    /// forward, and notify). Uses pure Outlook Object Model via <c>dynamic</c> and strict
    /// <c>try/finally</c> <see cref="Marshal.ReleaseComObject"/> hygiene.
    ///
    /// OWNERSHIP RULE: Caller-owned <c>outlookApp</c> and <c>mailItem</c> references are
    /// NEVER released by these helpers. Every intermediate COM object obtained internally
    /// is deterministically released in a <c>finally</c> block.
    /// </summary>
    public static class OutlookMailActions {
        /// <summary>
        /// Duplicate-prevention guard shared with historical Belegvisier notes.
        /// </summary>
        public const string NoteMarker = "[BEE-SCHMIEDE E-Rechnungsprüfvermerk]";

        private const int OlMailClass = 43;       // OlObjectClass.olMail
        private const int OlMailItem = 0;         // OlItemType.olMailItem
        private const int OlMsgFormat = 3;        // OlSaveAsType.olMSG
        private const int OlFormatPlain = 1;      // OlBodyFormat.olFormatPlain
        private const int OlFormatHtml = 2;       // OlBodyFormat.olFormatHTML
        private const int OlTo = 1;               // OlMailRecipientType.olTo
        private const int OlByValue = 1;          // OlAttachmentType.olByValue
        private const int OlDiscard = 1;          // OlInspectorClose.olDiscard

        private const int MaxCollectionItems = 200;
        private const int MaxRecipients = 100;
        private const int MaxNotificationAttachments = 20;
        private const int MaxExtractedBodyChars = 4 * 1024 * 1024;
        private const int MaxWindowsPathLength = 245;

        private const string AccessProperty = "http://schemas.microsoft.com/mapi/proptag/0x0FF40003";
        private const string SecurityFlagsProperty = "http://schemas.microsoft.com/mapi/proptag/0x6E010003";
        private const string TransportHeadersProperty = "http://schemas.microsoft.com/mapi/proptag/0x007D001F";
        private const string SenderSmtpProperty = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F";
        private const string RecipientSmtpProperty = "http://schemas.microsoft.com/mapi/proptag/0x39FE001F";
        private const string AttachHiddenProperty = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B";
        private const string AttachContentIdProperty = "http://schemas.microsoft.com/mapi/proptag/0x3712001F";

        private static readonly string[] InlineImageExtensions = new string[] {
            ".jpg", ".jpeg", ".png", ".gif", ".bmp", ".webp", ".svg", ".ico"
        };

        private const uint MapiNotFound = 0x8004010Fu;
        private const uint ComAbort = 0x80004004u;

        private static readonly Regex ReservedDevicePattern = new Regex(
            @"^(CON|PRN|AUX|NUL|COM[0-9¹²³]|LPT[0-9¹²³]|CONIN\$|CONOUT\$)(?:\s*\.|\s*$)",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static readonly Regex BodyOpenTagPattern = new Regex(
            @"<body\b[^>]*>",
            RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.CultureInvariant);

        private static readonly Regex DangerousHtmlPattern = new Regex(
            @"<\s*/?\s*(script|iframe|object|embed|applet|meta|link|base|form|svg|math|style|img|audio|video|source|body|html|head|frameset|frame|input|button|textarea|select|template)\b" +
            @"|\bon[a-z]+\s*=" +
            @"|\b(href|src|srcdoc|action|formaction|background|poster|dynsrc|lowsrc)\s*=" +
            @"|\bxlink\s*:\s*href\s*=" +
            @"|\b(javascript|vbscript|data|http|https|file)\s*:" +
            @"|\burl\s*\(|@import\b|expression\s*\(|behavior\s*:",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        /// <summary>
        /// Enumerates all configured Outlook stores/mailboxes from <c>Session.Stores</c>
        /// enriched with SMTP addresses from <c>Session.Accounts</c>.
        /// </summary>
        public static List<OutlookMailboxInfo> ListMailboxes(object outlookApp) {
            var result = new List<OutlookMailboxInfo>();
            if (outlookApp == null) {
                return result;
            }

            object session = null;
            object accounts = null;
            object stores = null;
            object defaultStore = null;
            try {
                session = ((dynamic)outlookApp).Session;
                if (session == null) {
                    return result;
                }

                string defaultStoreId = "";
                try {
                    defaultStore = ((dynamic)session).DefaultStore;
                    if (defaultStore != null) {
                        defaultStoreId = SafeString(((dynamic)defaultStore).StoreID);
                    }
                } catch (Exception error) {
                    Diagnostics.Write("ListMailboxes DefaultStore unavailable", error);
                }

                var smtpByStoreId = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                var accountFallbacks = new List<OutlookMailboxInfo>();
                try {
                    accounts = ((dynamic)session).Accounts;
                    if (accounts != null) {
                        int accountCount = Math.Min(MaxCollectionItems, SafeInt(((dynamic)accounts).Count));
                        for (int i = 1; i <= accountCount; i++) {
                            object account = null;
                            object deliveryStore = null;
                            try {
                                account = ((dynamic)accounts).Item(i);
                                if (account == null) {
                                    continue;
                                }
                                string smtp = SafeString(((dynamic)account).SmtpAddress).Trim();
                                string display = SafeString(((dynamic)account).DisplayName).Trim();
                                string deliveryStoreId = "";
                                try {
                                    deliveryStore = ((dynamic)account).DeliveryStore;
                                    if (deliveryStore != null) {
                                        deliveryStoreId = SafeString(((dynamic)deliveryStore).StoreID);
                                    }
                                } catch { }

                                if (!String.IsNullOrEmpty(deliveryStoreId) && !String.IsNullOrEmpty(smtp)) {
                                    smtpByStoreId[deliveryStoreId] = smtp;
                                }

                                accountFallbacks.Add(new OutlookMailboxInfo {
                                    DisplayName = String.IsNullOrEmpty(display) ? smtp : display,
                                    SmtpAddress = smtp,
                                    StoreId = deliveryStoreId,
                                    IsDefaultStore = !String.IsNullOrEmpty(defaultStoreId) &&
                                        String.Equals(deliveryStoreId, defaultStoreId, StringComparison.OrdinalIgnoreCase)
                                });
                            } catch (Exception error) {
                                Diagnostics.Write("ListMailboxes account read failed", error);
                            } finally {
                                Release(deliveryStore);
                                Release(account);
                            }
                        }
                    }
                } catch (Exception error) {
                    Diagnostics.Write("ListMailboxes Accounts enumeration unavailable", error);
                }

                try {
                    stores = ((dynamic)session).Stores;
                    if (stores != null) {
                        int storeCount = Math.Min(MaxCollectionItems, SafeInt(((dynamic)stores).Count));
                        for (int i = 1; i <= storeCount; i++) {
                            object store = null;
                            object rootFolder = null;
                            try {
                                store = ((dynamic)stores).Item(i);
                                if (store == null) {
                                    continue;
                                }
                                string storeId = SafeString(((dynamic)store).StoreID);
                                string displayName = SafeString(((dynamic)store).DisplayName).Trim();
                                bool isDataFile = false;
                                int storeType = 0;
                                try { isDataFile = (bool)((dynamic)store).IsDataFileStore; } catch { }
                                try { storeType = (int)((dynamic)store).ExchangeStoreType; } catch { }

                                string rootPath = "";
                                try {
                                    rootFolder = ((dynamic)store).GetRootFolder();
                                    if (rootFolder != null) {
                                        rootPath = SafeString(((dynamic)rootFolder).FolderPath);
                                    }
                                } catch { }

                                string smtp;
                                if (!smtpByStoreId.TryGetValue(storeId, out smtp)) {
                                    smtp = LooksLikeEmailAddress(displayName) ? displayName : "";
                                }

                                result.Add(new OutlookMailboxInfo {
                                    DisplayName = displayName,
                                    SmtpAddress = smtp,
                                    StoreId = storeId,
                                    RootFolderPath = rootPath,
                                    IsDefaultStore = !String.IsNullOrEmpty(defaultStoreId) &&
                                        String.Equals(storeId, defaultStoreId, StringComparison.OrdinalIgnoreCase),
                                    IsDataFileStore = isDataFile,
                                    ExchangeStoreType = storeType
                                });
                            } catch (Exception error) {
                                Diagnostics.Write("ListMailboxes store read failed", error);
                            } finally {
                                Release(rootFolder);
                                Release(store);
                            }
                        }
                    }
                } catch (Exception error) {
                    Diagnostics.Write("ListMailboxes Stores enumeration unavailable", error);
                }

                if (result.Count == 0 && accountFallbacks.Count > 0) {
                    result.AddRange(accountFallbacks);
                }
            } catch (Exception error) {
                Diagnostics.Write("ListMailboxes failed", error);
            } finally {
                Release(defaultStore);
                Release(stores);
                Release(accounts);
                Release(session);
            }
            return result;
        }

        /// <summary>
        /// Shows Outlook's native folder picker (<c>Session.PickFolder()</c>).
        /// Returns <c>true</c> when the user selects a folder; <c>false</c> on cancel or error.
        /// </summary>
        public static bool PickOutlookFolder(object outlookApp, out string folderPath, out string entryId, out string storeId) {
            folderPath = null;
            entryId = null;
            storeId = null;
            if (outlookApp == null) {
                return false;
            }

            object session = null;
            object folder = null;
            try {
                session = ((dynamic)outlookApp).Session;
                if (session == null) {
                    return false;
                }
                folder = ((dynamic)session).PickFolder();
                if (folder == null) {
                    return false;
                }
                folderPath = SafeString(((dynamic)folder).FolderPath);
                entryId = SafeString(((dynamic)folder).EntryID);
                storeId = SafeString(((dynamic)folder).StoreID);
                return !String.IsNullOrEmpty(entryId);
            } catch (Exception error) {
                Diagnostics.Write("PickOutlookFolder failed", error);
                folderPath = null;
                entryId = null;
                storeId = null;
                return false;
            } finally {
                Release(folder);
                Release(session);
            }
        }

        /// <summary>
        /// Idempotently assigns an Outlook category to a mail item while preserving all
        /// existing categories. Operates solely on MAPI category metadata, so HTML, RTF,
        /// and S/MIME signed/encrypted message bodies remain untouched.
        /// </summary>
        public static MailActionResult AssignCategory(object mailItem, string categoryName) {
            if (!IsMailItem(mailItem)) {
                return MailActionResult.Failure("Kein gültiges Outlook-E-Mail-Element ausgewählt.");
            }
            if (String.IsNullOrWhiteSpace(categoryName)) {
                return MailActionResult.Failure("Kategoriename fehlt.");
            }

            string cleanCategory = categoryName.Trim();
            if (cleanCategory.Length > 255 ||
                cleanCategory.IndexOfAny(new char[] { '\r', '\n', '\0', ',', ';' }) >= 0) {
                return MailActionResult.Failure("Ungültiger Kategoriename (Trenn- oder Steuerzeichen nicht erlaubt).");
            }

            string existing = "";
            try {
                existing = SafeString(((dynamic)mailItem).Categories);
                var entries = new List<string>();
                if (!String.IsNullOrWhiteSpace(existing)) {
                    string[] parts = existing.Split(new char[] { ';', ',' }, StringSplitOptions.RemoveEmptyEntries);
                    for (int i = 0; i < parts.Length; i++) {
                        string part = parts[i].Trim();
                        if (part.Length == 0) {
                            continue;
                        }
                        if (String.Equals(part, cleanCategory, StringComparison.OrdinalIgnoreCase)) {
                            return MailActionResult.Success("Kategorie bereits vorhanden: " + cleanCategory, null);
                        }
                        entries.Add(part);
                    }
                }

                entries.Add(cleanCategory);
                string separator = DetermineCategorySeparator(existing);
                string updated = String.Join(separator, entries.ToArray());

                ((dynamic)mailItem).Categories = updated;
                try {
                    ((dynamic)mailItem).Save();
                } catch {
                    try { ((dynamic)mailItem).Categories = existing; } catch { }
                    throw;
                }
                return MailActionResult.Success("Kategorie gesetzt: " + cleanCategory, null);
            } catch (COMException error) {
                Diagnostics.Write("AssignCategory COM failed", error);
                return MailActionResult.Failure(FormatComError("Kategorie konnte nicht gespeichert werden", error));
            } catch (Exception error) {
                Diagnostics.Write("AssignCategory failed", error);
                return MailActionResult.Failure("Kategorie konnte nicht gesetzt werden: " + error.Message);
            }
        }

        /// <summary>
        /// Safely moves a mail item into the target Outlook folder looked up via
        /// <c>Session.GetFolderFromID</c>. Never deletes the original item on failure.
        /// </summary>
        public static MailActionResult MoveToFolder(object outlookApp, object mailItem, string targetEntryId, string targetStoreId) {
            if (outlookApp == null) {
                return MailActionResult.Failure("Outlook-Anwendungsobjekt fehlt.");
            }
            if (!IsMailItem(mailItem)) {
                return MailActionResult.Failure("Kein gültiges Outlook-E-Mail-Element ausgewählt.");
            }
            if (String.IsNullOrWhiteSpace(targetEntryId)) {
                return MailActionResult.Failure("Zielordner-EntryID fehlt.");
            }

            object session = null;
            object targetFolder = null;
            object currentParent = null;
            object movedItem = null;
            try {
                session = ((dynamic)outlookApp).Session;
                if (session == null) {
                    return MailActionResult.Failure("Outlook-Sitzung ist nicht verfügbar.");
                }

                if (String.IsNullOrWhiteSpace(targetStoreId)) {
                    targetFolder = ((dynamic)session).GetFolderFromID(targetEntryId);
                } else {
                    targetFolder = ((dynamic)session).GetFolderFromID(targetEntryId, targetStoreId);
                }
                if (targetFolder == null) {
                    return MailActionResult.Failure("Der konfigurierte Outlook-Zielordner wurde nicht gefunden.");
                }

                string targetPath = SafeString(((dynamic)targetFolder).FolderPath);
                string resolvedTargetEntryId = SafeString(((dynamic)targetFolder).EntryID);
                string resolvedTargetStoreId = SafeString(((dynamic)targetFolder).StoreID);

                try {
                    int defaultItemType = (int)((dynamic)targetFolder).DefaultItemType;
                    if (defaultItemType != OlMailItem) {
                        return MailActionResult.Failure("Der ausgewählte Outlook-Zielordner ist kein E-Mail-Ordner.");
                    }
                } catch {
                    // Some store providers omit DefaultItemType; proceed cautiously.
                }

                try {
                    currentParent = ((dynamic)mailItem).Parent;
                    if (currentParent != null) {
                        string parentEntryId = SafeString(((dynamic)currentParent).EntryID);
                        string parentStoreId = SafeString(((dynamic)currentParent).StoreID);
                        if (!String.IsNullOrEmpty(parentEntryId) &&
                            String.Equals(parentEntryId, resolvedTargetEntryId, StringComparison.OrdinalIgnoreCase) &&
                            (String.IsNullOrEmpty(resolvedTargetStoreId) ||
                             String.Equals(parentStoreId, resolvedTargetStoreId, StringComparison.OrdinalIgnoreCase))) {
                            return MailActionResult.Success("E-Mail befindet sich bereits im Zielordner: " + targetPath, targetPath);
                        }
                    }
                } catch { }

                // Outlook's MailItem.Move handles intra-store move and cross-store copy/move atomically.
                // We never call Delete() manually so a failed move never causes data loss.
                movedItem = ((dynamic)mailItem).Move((dynamic)targetFolder);
                if (movedItem == null) {
                    return MailActionResult.Failure("E-Mail konnte nicht in den Zielordner verschoben werden.");
                }
                return MailActionResult.Success("E-Mail verschoben nach: " + targetPath, targetPath);
            } catch (COMException error) {
                Diagnostics.Write("MoveToFolder COM failed", error);
                return MailActionResult.Failure(FormatComError("E-Mail konnte nicht verschoben werden", error));
            } catch (Exception error) {
                Diagnostics.Write("MoveToFolder failed", error);
                return MailActionResult.Failure("E-Mail konnte nicht verschoben werden: " + error.Message);
            } finally {
                Release(movedItem);
                Release(currentParent);
                Release(targetFolder);
                Release(session);
            }
        }

        /// <summary>
        /// Saves a mail item as an Outlook <c>.msg</c> file (<c>olMSG = 3</c>) using
        /// local-path &amp; reparse-point validation, reserved-device-name protection,
        /// collision-free filename resolution, and atomic staging (never overwrites).
        /// </summary>
        public static MailActionResult SaveMailAsMsg(object mailItem, string targetPath) {
            if (!IsMailItem(mailItem)) {
                return MailActionResult.Failure("Kein gültiges Outlook-E-Mail-Element ausgewählt.");
            }
            if (String.IsNullOrWhiteSpace(targetPath)) {
                return MailActionResult.Failure("Zielpfad für die MSG-Datei fehlt.");
            }

            string stageDir = null;
            string stagedFile = null;
            try {
                string folder;
                string safeStem;
                ValidateAndSplitMsgTarget(targetPath, out folder, out safeStem);

                string finalPath = ResolveAvailableMsgPath(folder, safeStem);
                stageDir = CreateStageDirectory(folder);
                stagedFile = Path.Combine(stageDir, "mail.msg");

                ((dynamic)mailItem).SaveAs(stagedFile, OlMsgFormat);

                if (!File.Exists(stagedFile)) {
                    return MailActionResult.Failure("Outlook hat keine MSG-Datei erzeugt.");
                }
                FileAttributes stagedAttrs = File.GetAttributes(stagedFile);
                if ((stagedAttrs & FileAttributes.ReparsePoint) != 0 || new FileInfo(stagedFile).Length == 0) {
                    return MailActionResult.Failure("Die erzeugte MSG-Datei ist ungültig oder leer.");
                }

                try {
                    File.Move(stagedFile, finalPath);
                } catch (IOException) {
                    // Concurrent writer may have claimed finalPath between check and move.
                    // Never overwrite or delete an existing file; pick a unique fallback name.
                    finalPath = ResolveUniqueFallbackMsgPath(folder, safeStem);
                    File.Move(stagedFile, finalPath);
                }

                return MailActionResult.Success("E-Mail als MSG gespeichert", finalPath);
            } catch (COMException error) {
                Diagnostics.Write("SaveMailAsMsg COM failed", error);
                return MailActionResult.Failure(FormatComError("E-Mail konnte nicht als MSG gespeichert werden", error));
            } catch (Exception error) {
                Diagnostics.Write("SaveMailAsMsg failed", error);
                return MailActionResult.Failure("E-Mail konnte nicht als MSG gespeichert werden: " + error.Message);
            } finally {
                CleanupStage(stagedFile, stageDir);
            }
        }

        /// <summary>
        /// Safely extracts header metadata and body content from a mail item for
        /// <c>OutlookPreview.exe</c> WebView2 PDF rendering. Strictly read-only.
        /// </summary>
        public static bool ExtractMailForPdf(
            object mailItem,
            out string subject,
            out string sender,
            out string recipients,
            out string received,
            out string body,
            out bool isHtml) {
            subject = "";
            sender = "";
            recipients = "";
            received = "";
            body = "";
            isHtml = false;

            if (!IsMailItem(mailItem)) {
                return false;
            }

            try {
                subject = SafeString(((dynamic)mailItem).Subject).Trim();
                sender = ReadSenderDisplay(mailItem);
                recipients = ReadRecipientsDisplay(mailItem);
                received = ReadReceivedDisplay(mailItem);

                int format = 0;
                try { format = (int)((dynamic)mailItem).BodyFormat; } catch { }

                if (format == OlFormatHtml) {
                    string html = "";
                    try { html = SafeString(((dynamic)mailItem).HTMLBody); } catch { }
                    if (!String.IsNullOrWhiteSpace(html)) {
                        body = ClampText(html, MaxExtractedBodyChars);
                        isHtml = true;
                        return true;
                    }
                }

                string plain = "";
                try { plain = SafeString(((dynamic)mailItem).Body); } catch { }
                body = ClampText(plain, MaxExtractedBodyChars);
                isHtml = false;
                return true;
            } catch (Exception error) {
                Diagnostics.Write("ExtractMailForPdf failed", error);
                return false;
            }
        }

        /// <summary>
        /// Checks whether a mail item may safely receive a PlainText result note
        /// (unprotected, unsigned, unencrypted, editable, saved, sent IPM.Note).
        /// </summary>
        public static bool MayModifyMail(object mailItem) {
            return MayModifyMail(mailItem, false);
        }

        /// <summary>
        /// Checks whether a mail item may safely be modified with a result note.
        /// Strictly rejects signed, encrypted, IRM-protected, read-only, unsaved,
        /// unsent, non-IPM.Note, RTF, and HTML (unless <paramref name="allowHtml"/> is true) mails.
        /// </summary>
        public static bool MayModifyMail(object mailItem, bool allowHtml) {
            if (!IsMailItem(mailItem)) {
                return false;
            }

            object props = null;
            object attachments = null;
            try {
                // Exact IPM.Note class only: excludes IPM.Note.SMIME*, IPM.Note.Secure*, IPM.Note.Signed*, etc.
                string messageClass = SafeString(((dynamic)mailItem).MessageClass);
                if (!String.Equals(messageClass, "IPM.Note", StringComparison.Ordinal)) {
                    return false;
                }

                int bodyFormat = (int)((dynamic)mailItem).BodyFormat;
                if (bodyFormat != OlFormatPlain && !(allowHtml && bodyFormat == OlFormatHtml)) {
                    return false;
                }

                // Permission == 0 (olUnrestricted): rejects IRM / rights-managed messages.
                if ((int)((dynamic)mailItem).Permission != 0) {
                    return false;
                }

                if (!(bool)((dynamic)mailItem).Saved || !(bool)((dynamic)mailItem).Sent) {
                    return false;
                }

                props = ((dynamic)mailItem).PropertyAccessor;
                if (props == null) {
                    return false;
                }

                // PidTagAccess bit 0 = MAPI_ACCESS_MODIFY (rejects read-only stores/items).
                if ((((int)((dynamic)props).GetProperty(AccessProperty)) & 1) == 0) {
                    return false;
                }

                // PidTagSecurityFlags (0x6E010003): non-zero indicates S/MIME signing or encryption.
                try {
                    int secFlags = (int)((dynamic)props).GetProperty(SecurityFlagsProperty);
                    if (secFlags != 0) {
                        return false;
                    }
                } catch (COMException error) {
                    if (unchecked((uint)error.HResult) != MapiNotFound) {
                        return false;
                    }
                }

                // PidTagTransportMessageHeaders: refuse MIME S/MIME and PGP cryptographic markers.
                string headers = "";
                try {
                    headers = SafeString(((dynamic)props).GetProperty(TransportHeadersProperty));
                } catch (COMException error) {
                    if (unchecked((uint)error.HResult) != MapiNotFound) {
                        return false;
                    }
                }
                if (HasCryptographicHeader(headers)) {
                    return false;
                }

                // Inspect attachment names for S/MIME or PGP detached signature / envelope artifacts.
                attachments = ((dynamic)mailItem).Attachments;
                if (attachments != null) {
                    int count = (int)((dynamic)attachments).Count;
                    if (count < 0 || count > MaxCollectionItems) {
                        return false;
                    }
                    for (int i = 1; i <= count; i++) {
                        object attachment = null;
                        try {
                            attachment = ((dynamic)attachments).Item(i);
                            string name = SafeString(((dynamic)attachment).FileName);
                            if (IsCryptographicAttachmentName(name)) {
                                return false;
                            }
                        } finally {
                            Release(attachment);
                        }
                    }
                }

                return true;
            } catch (Exception error) {
                Diagnostics.Write("MayModifyMail check rejected mail", error);
                return false;
            } finally {
                Release(attachments);
                Release(props);
            }
        }

        /// <summary>
        /// Prepends a Belegvisier validation note to an editable, unsigned, unencrypted,
        /// unprotected Outlook mail item. Supports both PlainText prepend and safe HTML
        /// <c>&lt;body&gt;</c> prepend when <paramref name="allowHtml"/> is <c>true</c>,
        /// guarded by <see cref="NoteMarker"/> against duplicate insertion.
        /// </summary>
        public static MailActionResult WriteResultNote(object mailItem, string plainNote, string htmlBanner, bool allowHtml) {
            if (!IsMailItem(mailItem)) {
                return MailActionResult.Failure("Kein gültiges Outlook-E-Mail-Element ausgewählt.");
            }
            if (String.IsNullOrWhiteSpace(plainNote) && String.IsNullOrWhiteSpace(htmlBanner)) {
                return MailActionResult.Failure("Prüfvermerk-Text fehlt.");
            }
            if (!MayModifyMail(mailItem, allowHtml)) {
                var skipped = new MailActionResult { Succeeded = false };
                skipped.AddWarning("Prüfvermerk übersprungen: Die E-Mail ist signiert, verschlüsselt, geschützt, schreibgeschützt oder hat ein nicht freigegebenes Format.");
                skipped.AddError("Die E-Mail darf nicht verändert werden.");
                return skipped;
            }

            try {
                int bodyFormat = (int)((dynamic)mailItem).BodyFormat;

                // Defense-in-depth: also skip clearsigned / inline-encrypted PGP messages.
                string plainCheck = "";
                try { plainCheck = SafeString(((dynamic)mailItem).Body); } catch { }
                if (ContainsInlinePgp(plainCheck)) {
                    var skipped = new MailActionResult { Succeeded = false };
                    skipped.AddWarning("Prüfvermerk übersprungen: Inline-PGP-Signatur oder -Verschlüsselung erkannt.");
                    skipped.AddError("Signierte oder verschlüsselte E-Mails werden nicht verändert.");
                    return skipped;
                }

                if (bodyFormat == OlFormatPlain) {
                    if (String.IsNullOrWhiteSpace(plainNote)) {
                        return MailActionResult.Failure("Für Nur-Text-E-Mails wird ein Nur-Text-Prüfvermerk benötigt.");
                    }
                    if (plainCheck.IndexOf(NoteMarker, StringComparison.Ordinal) >= 0) {
                        var dup = MailActionResult.Success("Prüfvermerk ist bereits vorhanden; E-Mail unverändert", null);
                        dup.AddWarning("Diese E-Mail enthält bereits einen Prüfvermerk.");
                        return dup;
                    }

                    string finalPlain = EnsurePlainNoteMarker(plainNote);
                    ((dynamic)mailItem).Body = finalPlain + plainCheck;
                    try {
                        ((dynamic)mailItem).Save();
                    } catch {
                        // Never save again on failure to avoid overwriting concurrent remote changes.
                        try { ((dynamic)mailItem).Body = plainCheck; } catch { }
                        throw;
                    }
                    return MailActionResult.Success("Prüfvermerk in Nur-Text-E-Mail geschrieben", null);
                }

                if (bodyFormat == OlFormatHtml && allowHtml) {
                    string originalHtml = SafeString(((dynamic)mailItem).HTMLBody);
                    if (ContainsInlinePgp(originalHtml)) {
                        var skipped = new MailActionResult { Succeeded = false };
                        skipped.AddWarning("Prüfvermerk übersprungen: Inline-PGP-Inhalt erkannt.");
                        skipped.AddError("Signierte oder verschlüsselte E-Mails werden nicht verändert.");
                        return skipped;
                    }
                    if (originalHtml.IndexOf(NoteMarker, StringComparison.Ordinal) >= 0 ||
                        plainCheck.IndexOf(NoteMarker, StringComparison.Ordinal) >= 0) {
                        var dup = MailActionResult.Success("Prüfvermerk ist bereits vorhanden; E-Mail unverändert", null);
                        dup.AddWarning("Diese E-Mail enthält bereits einen Prüfvermerk.");
                        return dup;
                    }

                    string safeBanner = BuildSafeHtmlBanner(plainNote, htmlBanner);
                    string updatedHtml = InsertHtmlBanner(originalHtml, safeBanner);
                    ((dynamic)mailItem).HTMLBody = updatedHtml;
                    try {
                        ((dynamic)mailItem).Save();
                    } catch {
                        try { ((dynamic)mailItem).HTMLBody = originalHtml; } catch { }
                        throw;
                    }
                    return MailActionResult.Success("Prüfvermerk in HTML-E-Mail geschrieben", null);
                }

                return MailActionResult.Failure("Das E-Mail-Format wird für Prüfvermerke nicht unterstützt.");
            } catch (COMException error) {
                Diagnostics.Write("WriteResultNote COM failed", error);
                return MailActionResult.Failure(FormatComError("Prüfvermerk konnte nicht gespeichert werden", error));
            } catch (Exception error) {
                Diagnostics.Write("WriteResultNote failed", error);
                return MailActionResult.Failure("Prüfvermerk konnte nicht geschrieben werden: " + error.Message);
            }
        }

        /// <summary>
        /// Safely inserts a sanitized HTML banner right after the opening <c>&lt;body ...&gt;</c>
        /// tag while preserving all original document headers, styles, and attributes.
        /// </summary>
        public static string InsertHtmlBanner(string originalHtml, string safeBanner) {
            if (String.IsNullOrEmpty(safeBanner)) {
                return originalHtml ?? "";
            }
            if (String.IsNullOrEmpty(originalHtml)) {
                return "<html><body>" + safeBanner + "</body></html>";
            }
            MatchCollection matches = BodyOpenTagPattern.Matches(originalHtml);
            for (int i = 0; i < matches.Count; i++) {
                Match match = matches[i];
                if (!IsInsideHtmlComment(originalHtml, match.Index)) {
                    int insertAt = match.Index + match.Length;
                    return originalHtml.Substring(0, insertAt) + "\r\n" + safeBanner + "\r\n" + originalHtml.Substring(insertAt);
                }
            }
            return safeBanner + "\r\n" + originalHtml;
        }

        private static bool IsInsideHtmlComment(string html, int index) {
            int lastOpen = html.LastIndexOf("<!--", index, StringComparison.Ordinal);
            if (lastOpen < 0) {
                return false;
            }
            int lastClose = html.LastIndexOf("-->", index, StringComparison.Ordinal);
            return lastClose < lastOpen;
        }

        /// <summary>
        /// Creates a forwarded copy of <paramref name="mailItem"/> via <c>.Forward()</c>,
        /// assigns the recipient(s), and either opens it in Outlook (<c>displayInsteadOfSend == true</c>)
        /// or sends it (<c>displayInsteadOfSend == false</c>) with clear COM error handling.
        /// </summary>
        public static MailActionResult ForwardMail(object mailItem, string recipientAddress, bool displayInsteadOfSend) {
            if (!IsMailItem(mailItem)) {
                return MailActionResult.Failure("Kein gültiges Outlook-E-Mail-Element ausgewählt.");
            }

            List<string> addresses;
            string validationError;
            if (!ParseRecipients(recipientAddress, !displayInsteadOfSend, out addresses, out validationError)) {
                return MailActionResult.Failure(validationError);
            }

            object forwarded = null;
            bool handedToOutlook = false;
            try {
                forwarded = ((dynamic)mailItem).Forward();
                if (forwarded == null) {
                    return MailActionResult.Failure("Weiterleitung konnte in Outlook nicht erstellt werden.");
                }

                string unresolved;
                if (!ApplyRecipients(forwarded, addresses, out unresolved)) {
                    if (!displayInsteadOfSend) {
                        return MailActionResult.Failure("Empfänger konnte von Outlook nicht aufgelöst werden: " + unresolved);
                    }
                }

                if (displayInsteadOfSend) {
                    ((dynamic)forwarded).Display(false);
                    handedToOutlook = true;
                    return MailActionResult.Success("Weiterleitung zur Prüfung in Outlook geöffnet", null);
                }

                ((dynamic)forwarded).Send();
                handedToOutlook = true;
                return MailActionResult.Success("E-Mail weitergeleitet an " + String.Join("; ", addresses.ToArray()), null);
            } catch (COMException error) {
                Diagnostics.Write("ForwardMail COM failed", error);
                return MailActionResult.Failure(FormatComError("Weiterleitung fehlgeschlagen", error));
            } catch (Exception error) {
                Diagnostics.Write("ForwardMail failed", error);
                return MailActionResult.Failure("Weiterleitung fehlgeschlagen: " + error.Message);
            } finally {
                if (!handedToOutlook && forwarded != null) {
                    try { ((dynamic)forwarded).Close(OlDiscard); } catch { }
                }
                Release(forwarded);
            }
        }

        /// <summary>
        /// Creates a neutral PlainText notification mail via <c>outlookApp.CreateItem(0)</c>,
        /// attaches any validated local files, and displays or sends it safely.
        /// </summary>
        public static MailActionResult SendNotification(
            object outlookApp,
            string recipientAddress,
            string subject,
            string body,
            IList<string> attachmentPaths,
            bool displayInsteadOfSend) {
            if (outlookApp == null) {
                return MailActionResult.Failure("Outlook-Anwendungsobjekt fehlt.");
            }

            List<string> addresses;
            string validationError;
            if (!ParseRecipients(recipientAddress, !displayInsteadOfSend, out addresses, out validationError)) {
                return MailActionResult.Failure(validationError);
            }

            var validatedAttachments = new List<string>();
            if (attachmentPaths != null && attachmentPaths.Count > 0) {
                if (attachmentPaths.Count > MaxNotificationAttachments) {
                    return MailActionResult.Failure("Zu viele Anhänge für die Benachrichtigung (maximal " + MaxNotificationAttachments + ").");
                }
                for (int i = 0; i < attachmentPaths.Count; i++) {
                    string rawPath = attachmentPaths[i];
                    string fullAttachmentPath;
                    string attachError;
                    if (!ValidateAttachmentFile(rawPath, out fullAttachmentPath, out attachError)) {
                        return MailActionResult.Failure(attachError);
                    }
                    validatedAttachments.Add(fullAttachmentPath);
                }
            }

            string cleanSubject = SanitizeSingleLine(subject);
            if (String.IsNullOrEmpty(cleanSubject)) {
                cleanSubject = ProductInfo.Title + " – Hinweis";
            }

            object mail = null;
            object attachments = null;
            bool handedToOutlook = false;
            try {
                mail = ((dynamic)outlookApp).CreateItem(OlMailItem);
                if (mail == null) {
                    return MailActionResult.Failure("Neue Benachrichtigung konnte in Outlook nicht erstellt werden.");
                }

                string unresolved;
                if (!ApplyRecipients(mail, addresses, out unresolved)) {
                    if (!displayInsteadOfSend) {
                        return MailActionResult.Failure("Empfänger konnte von Outlook nicht aufgelöst werden: " + unresolved);
                    }
                }

                ((dynamic)mail).Subject = cleanSubject;
                ((dynamic)mail).BodyFormat = OlFormatPlain;
                ((dynamic)mail).Body = body ?? "";

                if (validatedAttachments.Count > 0) {
                    attachments = ((dynamic)mail).Attachments;
                    for (int i = 0; i < validatedAttachments.Count; i++) {
                        object added = null;
                        try {
                            string filePath = validatedAttachments[i];
                            added = ((dynamic)attachments).Add(filePath, OlByValue, 1, Path.GetFileName(filePath));
                        } finally {
                            Release(added);
                        }
                    }
                }

                if (displayInsteadOfSend) {
                    ((dynamic)mail).Display(false);
                    handedToOutlook = true;
                    return MailActionResult.Success("Benachrichtigung zur Prüfung in Outlook geöffnet", null);
                }

                ((dynamic)mail).Send();
                handedToOutlook = true;
                return MailActionResult.Success("Benachrichtigung gesendet an " + String.Join("; ", addresses.ToArray()), null);
            } catch (COMException error) {
                Diagnostics.Write("SendNotification COM failed", error);
                return MailActionResult.Failure(FormatComError("Benachrichtigung fehlgeschlagen", error));
            } catch (Exception error) {
                Diagnostics.Write("SendNotification failed", error);
                return MailActionResult.Failure("Benachrichtigung fehlgeschlagen: " + error.Message);
            } finally {
                Release(attachments);
                if (!handedToOutlook && mail != null) {
                    try { ((dynamic)mail).Close(OlDiscard); } catch { }
                }
                Release(mail);
            }
        }

        private static bool IsMailItem(object item) {
            if (item == null) {
                return false;
            }
            try {
                return (int)((dynamic)item).Class == OlMailClass;
            } catch {
                return false;
            }
        }

        private static string ReadSenderDisplay(object mailItem) {
            string name = "";
            string address = "";
            try { name = SafeString(((dynamic)mailItem).SenderName).Trim(); } catch { }
            try { address = SafeString(((dynamic)mailItem).SenderEmailAddress).Trim(); } catch { }
            try {
                if (String.Equals(SafeString(((dynamic)mailItem).SenderEmailType), "EX", StringComparison.OrdinalIgnoreCase)) {
                    object props = null;
                    try {
                        props = ((dynamic)mailItem).PropertyAccessor;
                        if (props != null) {
                            string smtp = SafeString(((dynamic)props).GetProperty(SenderSmtpProperty)).Trim();
                            if (!String.IsNullOrEmpty(smtp)) {
                                address = smtp;
                            }
                        }
                    } finally {
                        Release(props);
                    }
                }
            } catch { }

            if (!String.IsNullOrEmpty(name) && !String.IsNullOrEmpty(address) &&
                !String.Equals(name, address, StringComparison.OrdinalIgnoreCase)) {
                return name + " <" + address + ">";
            }
            return !String.IsNullOrEmpty(address) ? address : name;
        }

        private static string ReadRecipientsDisplay(object mailItem) {
            object recipients = null;
            var entries = new List<string>();
            try {
                recipients = ((dynamic)mailItem).Recipients;
                if (recipients != null) {
                    int count = Math.Min(MaxRecipients, SafeInt(((dynamic)recipients).Count));
                    for (int i = 1; i <= count; i++) {
                        object recipient = null;
                        object addressEntry = null;
                        object props = null;
                        try {
                            recipient = ((dynamic)recipients).Item(i);
                            if (recipient == null) {
                                continue;
                            }
                            string name = SafeString(((dynamic)recipient).Name).Trim();
                            string addr = SafeString(((dynamic)recipient).Address).Trim();
                            try {
                                addressEntry = ((dynamic)recipient).AddressEntry;
                                if (addressEntry != null &&
                                    String.Equals(SafeString(((dynamic)addressEntry).Type), "EX", StringComparison.OrdinalIgnoreCase)) {
                                    props = ((dynamic)addressEntry).PropertyAccessor;
                                    if (props != null) {
                                        string smtp = SafeString(((dynamic)props).GetProperty(RecipientSmtpProperty)).Trim();
                                        if (!String.IsNullOrEmpty(smtp)) {
                                            addr = smtp;
                                        }
                                    }
                                }
                            } catch { }

                            if (!String.IsNullOrEmpty(name) && !String.IsNullOrEmpty(addr) &&
                                !String.Equals(name, addr, StringComparison.OrdinalIgnoreCase)) {
                                entries.Add(name + " <" + addr + ">");
                            } else if (!String.IsNullOrEmpty(addr)) {
                                entries.Add(addr);
                            } else if (!String.IsNullOrEmpty(name)) {
                                entries.Add(name);
                            }
                        } catch { } finally {
                            Release(props);
                            Release(addressEntry);
                            Release(recipient);
                        }
                    }
                }
            } catch { } finally {
                Release(recipients);
            }

            if (entries.Count > 0) {
                return String.Join("; ", entries.ToArray());
            }

            try {
                return SafeString(((dynamic)mailItem).To).Trim();
            } catch {
                return "";
            }
        }

        private static string ReadReceivedDisplay(object mailItem) {
            try {
                DateTime dt = (DateTime)((dynamic)mailItem).ReceivedTime;
                if (dt.Year > 1900 && dt.Year < 4500) {
                    return dt.ToString("dd.MM.yyyy HH:mm", CultureInfo.InvariantCulture);
                }
            } catch { }
            try {
                DateTime created = (DateTime)((dynamic)mailItem).CreationTime;
                if (created.Year > 1900 && created.Year < 4500) {
                    return created.ToString("dd.MM.yyyy HH:mm", CultureInfo.InvariantCulture);
                }
            } catch { }
            return "";
        }

        private static bool HasCryptographicHeader(string headers) {
            if (String.IsNullOrEmpty(headers)) {
                return false;
            }
            return headers.IndexOf("multipart/signed", StringComparison.OrdinalIgnoreCase) >= 0 ||
                headers.IndexOf("multipart/encrypted", StringComparison.OrdinalIgnoreCase) >= 0 ||
                headers.IndexOf("pkcs7", StringComparison.OrdinalIgnoreCase) >= 0 ||
                headers.IndexOf("smime-type", StringComparison.OrdinalIgnoreCase) >= 0 ||
                headers.IndexOf("pgp-signature", StringComparison.OrdinalIgnoreCase) >= 0 ||
                headers.IndexOf("pgp-encrypted", StringComparison.OrdinalIgnoreCase) >= 0 ||
                headers.IndexOf("application/pgp", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static bool IsCryptographicAttachmentName(string name) {
            if (String.IsNullOrEmpty(name)) {
                return false;
            }
            return name.EndsWith(".p7s", StringComparison.OrdinalIgnoreCase) ||
                name.Equals("smime.p7m", StringComparison.OrdinalIgnoreCase) ||
                name.Equals("signature.asc", StringComparison.OrdinalIgnoreCase) ||
                name.Equals("encrypted.asc", StringComparison.OrdinalIgnoreCase);
        }

        private static bool ContainsInlinePgp(string content) {
            if (String.IsNullOrEmpty(content)) {
                return false;
            }
            return content.IndexOf("-----BEGIN PGP SIGNED MESSAGE-----", StringComparison.Ordinal) >= 0 ||
                content.IndexOf("-----BEGIN PGP MESSAGE-----", StringComparison.Ordinal) >= 0;
        }

        private static string EnsurePlainNoteMarker(string plainNote) {
            string trimmed = plainNote.Trim();
            if (trimmed.IndexOf(NoteMarker, StringComparison.Ordinal) < 0) {
                trimmed = NoteMarker + "\r\n" + trimmed;
            }
            return trimmed + "\r\n\r\n";
        }

        private static string BuildSafeHtmlBanner(string plainNote, string htmlBanner) {
            // If caller supplied a pre-formatted HTML banner, accept it only if it passes strict
            // active-content rejection (no scripts, event handlers, iframes, javascript: URIs, etc.).
            if (!String.IsNullOrWhiteSpace(htmlBanner) && !DangerousHtmlPattern.IsMatch(htmlBanner)) {
                string clean = htmlBanner.Trim();
                if (clean.IndexOf(NoteMarker, StringComparison.Ordinal) >= 0) {
                    return clean;
                }
                return "<div data-belegvisier-marker=\"" + EscapeHtml(NoteMarker) + "\" " +
                    "style=\"margin:0 0 12px 0;padding:10px 14px;background:#F9F6EE;border:1px solid #C8BFAB;border-left:4px solid #F1E2BD;color:#191B1F;font-family:Segoe UI,Arial,sans-serif;font-size:12px;\">" +
                    "<div style=\"font-weight:600;margin-bottom:4px;\">" + EscapeHtml(NoteMarker) + "</div>" +
                    clean + "</div>";
            }

            string text = !String.IsNullOrWhiteSpace(plainNote) ? plainNote.Trim() : NoteMarker;
            if (text.IndexOf(NoteMarker, StringComparison.Ordinal) < 0) {
                text = NoteMarker + "\r\n" + text;
            }
            string escapedLines = EscapeHtml(text).Replace("\r\n", "<br/>").Replace("\n", "<br/>");
            return "<div style=\"margin:0 0 12px 0;padding:10px 14px;background:#F9F6EE;border:1px solid #C8BFAB;border-left:4px solid #F1E2BD;color:#191B1F;font-family:Segoe UI,Arial,sans-serif;font-size:12px;line-height:1.45;\">" +
                escapedLines + "</div>";
        }

        private static string EscapeHtml(string text) {
            if (String.IsNullOrEmpty(text)) {
                return "";
            }
            var sb = new StringBuilder(text.Length + 16);
            for (int i = 0; i < text.Length; i++) {
                char c = text[i];
                switch (c) {
                    case '&': sb.Append("&amp;"); break;
                    case '<': sb.Append("&lt;"); break;
                    case '>': sb.Append("&gt;"); break;
                    case '"': sb.Append("&quot;"); break;
                    case '\'': sb.Append("&#39;"); break;
                    default: sb.Append(c); break;
                }
            }
            return sb.ToString();
        }

        private static string DetermineCategorySeparator(string existing) {
            if (!String.IsNullOrEmpty(existing)) {
                if (existing.IndexOf(';') >= 0) {
                    return "; ";
                }
                if (existing.IndexOf(',') >= 0) {
                    return ", ";
                }
            }
            string listSep = CultureInfo.CurrentCulture.TextInfo.ListSeparator;
            if (listSep == "," || listSep == ";") {
                return listSep + " ";
            }
            return "; ";
        }

        private static bool ParseRecipients(string recipientAddress, bool required, out List<string> addresses, out string error) {
            addresses = new List<string>();
            error = null;

            if (String.IsNullOrWhiteSpace(recipientAddress)) {
                if (required) {
                    error = "Empfängeradresse fehlt.";
                    return false;
                }
                return true;
            }

            if (recipientAddress.IndexOfAny(new char[] { '\r', '\n', '\0' }) >= 0) {
                error = "Ungültige Zeichen in der Empfängeradresse.";
                return false;
            }

            string[] parts = recipientAddress.Split(new char[] { ';', ',' }, StringSplitOptions.RemoveEmptyEntries);
            for (int i = 0; i < parts.Length; i++) {
                string part = parts[i].Trim();
                if (part.Length == 0) {
                    continue;
                }
                if (part.Length > 320 || !LooksLikeEmailAddress(part)) {
                    error = "Ungültige Empfängeradresse: " + part;
                    return false;
                }
                addresses.Add(part);
            }

            if (required && addresses.Count == 0) {
                error = "Empfängeradresse fehlt.";
                return false;
            }
            return true;
        }

        private static bool ApplyRecipients(object mailItem, List<string> addresses, out string unresolved) {
            unresolved = null;
            if (addresses == null || addresses.Count == 0) {
                return true;
            }

            object recipients = null;
            try {
                recipients = ((dynamic)mailItem).Recipients;
                for (int i = 0; i < addresses.Count; i++) {
                    object recipient = null;
                    try {
                        recipient = ((dynamic)recipients).Add(addresses[i]);
                        ((dynamic)recipient).Type = OlTo;
                        bool resolved = (bool)((dynamic)recipient).Resolve();
                        if (!resolved) {
                            unresolved = addresses[i];
                            return false;
                        }
                    } finally {
                        Release(recipient);
                    }
                }
                return true;
            } finally {
                Release(recipients);
            }
        }

        private static bool LooksLikeEmailAddress(string value) {
            if (String.IsNullOrWhiteSpace(value)) {
                return false;
            }
            int at = value.IndexOf('@');
            if (at <= 0 || at != value.LastIndexOf('@') || at >= value.Length - 1) {
                return false;
            }
            if (value.IndexOfAny(new char[] { ' ', '\t', '\r', '\n', '\0', '<', '>' }) >= 0) {
                return false;
            }
            string domain = value.Substring(at + 1);
            return domain.IndexOf('.') > 0 && !domain.StartsWith(".", StringComparison.Ordinal) && !domain.EndsWith(".", StringComparison.Ordinal);
        }

        private static void ValidateAndSplitMsgTarget(string targetPath, out string folder, out string safeStem) {
            if (targetPath.IndexOfAny(new char[] { '\r', '\n', '\0' }) >= 0) {
                throw new IOException("Ungültige Zeichen im Zielpfad.");
            }
            string trimmed = targetPath.Trim();
            if (trimmed.StartsWith(@"\\", StringComparison.Ordinal) ||
                !Regex.IsMatch(trimmed, @"^[A-Za-z]:\\")) {
                throw new IOException("Bitte einen lokalen Windows-Pfad mit Laufwerksbuchstaben verwenden.");
            }
            // Reject explicit parent-directory traversal segments before normalization.
            string[] rawSegments = trimmed.Split(new char[] { '\\', '/' });
            for (int i = 0; i < rawSegments.Length; i++) {
                if (rawSegments[i] == "..") {
                    throw new IOException("Relative Pfadnavigation ('..') ist nicht zulässig.");
                }
            }

            string full = Path.GetFullPath(trimmed);
            string rawFolder = Path.GetDirectoryName(full);
            string rawFileName = Path.GetFileName(full);
            if (String.IsNullOrWhiteSpace(rawFolder) || String.IsNullOrWhiteSpace(rawFileName)) {
                throw new IOException("Zielordner oder Dateiname fehlt.");
            }

            folder = EnsureSafeLocalDirectory(rawFolder);
            string rawStem = rawFileName.EndsWith(".msg", StringComparison.OrdinalIgnoreCase)
                ? rawFileName.Substring(0, rawFileName.Length - 4)
                : rawFileName;

            int maxStemLen = MaxWindowsPathLength - folder.TrimEnd('\\').Length - 1 - 4; // "\{stem}.msg"
            if (maxStemLen < 12) {
                throw new PathTooLongException("Der Zielordnerpfad ist zu lang.");
            }
            safeStem = SanitizeAndProtectFileStem(rawStem, Math.Min(120, maxStemLen));
        }

        private static string EnsureSafeLocalDirectory(string path) {
            string full = Path.GetFullPath(path);
            DriveType drive = new DriveInfo(Path.GetPathRoot(full)).DriveType;
            if (drive != DriveType.Fixed && drive != DriveType.Removable && drive != DriveType.Ram) {
                throw new IOException("Netzwerk- oder nicht-lokale Laufwerke sind für die MSG-Ablage nicht zulässig.");
            }

            // Verify every existing ancestor is a real directory and not a reparse point.
            for (DirectoryInfo dir = new DirectoryInfo(full); dir != null; dir = dir.Parent) {
                if (Directory.Exists(dir.FullName)) {
                    FileAttributes attrs = File.GetAttributes(dir.FullName);
                    if ((attrs & FileAttributes.ReparsePoint) != 0 || (attrs & FileAttributes.Directory) == 0) {
                        throw new IOException("Der Zielordner oder ein übergeordneter Ordner ist umgeleitet (Reparse Point).");
                    }
                }
            }

            Directory.CreateDirectory(full);
            return JobProtocol.LocalDirectory(full);
        }

        private static string SanitizeAndProtectFileStem(string raw, int maxLength) {
            if (String.IsNullOrWhiteSpace(raw)) {
                raw = "Nachricht";
            }
            var invalid = new HashSet<char>(Path.GetInvalidFileNameChars());
            foreach (char c in "<>:\"/\\|?*") {
                invalid.Add(c);
            }

            var sb = new StringBuilder(raw.Length);
            bool prevUnderscore = false;
            for (int i = 0; i < raw.Length; i++) {
                char ch = raw[i];
                if (invalid.Contains(ch) || Char.IsControl(ch) || Char.GetUnicodeCategory(ch) == UnicodeCategory.Format) {
                    if (!prevUnderscore) {
                        sb.Append('_');
                        prevUnderscore = true;
                    }
                    continue;
                }
                sb.Append(ch);
                prevUnderscore = (ch == '_');
            }

            string clean = sb.ToString();
            while (clean.Contains("..")) {
                clean = clean.Replace("..", "_");
            }
            clean = clean.Trim(' ', '.', '_');
            if (clean.Length == 0 || clean == ".") {
                clean = "Nachricht";
            }
            if (clean.Length > maxLength) {
                clean = clean.Substring(0, maxLength).TrimEnd(' ', '.', '_');
            }
            if (clean.Length == 0 || ReservedDevicePattern.IsMatch(clean)) {
                string prefixed = "_" + clean;
                if (prefixed.Length > maxLength) {
                    prefixed = prefixed.Substring(0, maxLength).TrimEnd(' ', '.', '_');
                }
                clean = (prefixed.Length > 0 && !ReservedDevicePattern.IsMatch(prefixed)) ? prefixed : "Nachricht";
            }
            return clean;
        }

        private static string ResolveAvailableMsgPath(string folder, string safeStem) {
            string first = Path.Combine(folder, safeStem + ".msg");
            if (!File.Exists(first) && !Directory.Exists(first)) {
                return first;
            }

            int maxStemLen = MaxWindowsPathLength - folder.TrimEnd('\\').Length - 1 - 4;
            for (int i = 2; i <= 1000; i++) {
                string suffix = " (" + i.ToString(CultureInfo.InvariantCulture) + ")";
                int limit = maxStemLen - suffix.Length;
                if (limit < 1) {
                    break;
                }
                string stem = SanitizeAndProtectFileStem(safeStem, limit);
                string candidate = Path.Combine(folder, stem + suffix + ".msg");
                if (!File.Exists(candidate) && !Directory.Exists(candidate)) {
                    return candidate;
                }
            }
            return ResolveUniqueFallbackMsgPath(folder, safeStem);
        }

        private static string ResolveUniqueFallbackMsgPath(string folder, string safeStem) {
            int maxStemLen = MaxWindowsPathLength - folder.TrimEnd('\\').Length - 1 - 4;
            string suffix = "-" + Guid.NewGuid().ToString("N").Substring(0, 8);
            int limit = Math.Max(1, maxStemLen - suffix.Length);
            string stem = SanitizeAndProtectFileStem(safeStem, limit);
            return Path.Combine(folder, stem + suffix + ".msg");
        }

        private static string CreateStageDirectory(string folder) {
            string stage = Path.Combine(folder, ".bs-msg-" + Guid.NewGuid().ToString("N").Substring(0, 12));
            Directory.CreateDirectory(stage);
            if ((File.GetAttributes(stage) & FileAttributes.ReparsePoint) != 0) {
                throw new IOException("Der Zwischenordner für die MSG-Ablage ist umgeleitet.");
            }
            return stage;
        }

        private static void CleanupStage(string stagedFile, string stageDir) {
            try {
                if (!String.IsNullOrEmpty(stagedFile) && File.Exists(stagedFile)) {
                    File.Delete(stagedFile);
                }
            } catch { }
            try {
                if (!String.IsNullOrEmpty(stageDir) && Directory.Exists(stageDir)) {
                    Directory.Delete(stageDir, false);
                }
            } catch { }
        }

        private static bool ValidateAttachmentFile(string rawPath, out string fullPath, out string error) {
            fullPath = null;
            error = null;
            if (String.IsNullOrWhiteSpace(rawPath) || rawPath.IndexOfAny(new char[] { '\r', '\n', '\0' }) >= 0) {
                error = "Ungültiger Anhangspfad.";
                return false;
            }
            string trimmed = rawPath.Trim();
            if (trimmed.StartsWith(@"\\", StringComparison.Ordinal) || !Regex.IsMatch(trimmed, @"^[A-Za-z]:\\")) {
                error = "Nur lokale Dateipfade sind als Benachrichtigungsanhang zulässig.";
                return false;
            }
            string[] segments = trimmed.Split(new char[] { '\\', '/' });
            for (int i = 0; i < segments.Length; i++) {
                if (segments[i] == "..") {
                    error = "Relative Pfadnavigation im Anhangspfad ist nicht zulässig.";
                    return false;
                }
            }

            fullPath = Path.GetFullPath(trimmed);
            string dir = Path.GetDirectoryName(fullPath);
            try {
                JobProtocol.LocalDirectory(dir);
            } catch (Exception ex) {
                error = "Anhangsordner nicht zulässig: " + ex.Message;
                return false;
            }

            if (!File.Exists(fullPath)) {
                error = "Anhangsdatei wurde nicht gefunden: " + Path.GetFileName(fullPath);
                return false;
            }
            FileAttributes attrs = File.GetAttributes(fullPath);
            if ((attrs & (FileAttributes.ReparsePoint | FileAttributes.Directory)) != 0) {
                error = "Verknüpfungen oder Ordner können nicht als Anhang gesendet werden.";
                return false;
            }
            return true;
        }

        private static string FormatComError(string context, COMException error) {
            uint hr = unchecked((uint)error.HResult);
            if (hr == ComAbort) {
                return context + ": Durch Outlook-Sicherheitsabfrage oder Benutzer abgebrochen (0x80004004).";
            }
            return context + " (COM 0x" + hr.ToString("X8", CultureInfo.InvariantCulture) + ").";
        }

        private static string SanitizeSingleLine(string value) {
            if (String.IsNullOrWhiteSpace(value)) {
                return "";
            }
            return value.Replace('\r', ' ').Replace('\n', ' ').Replace('\0', ' ').Trim();
        }

        private static string ClampText(string text, int maxChars) {
            if (String.IsNullOrEmpty(text) || text.Length <= maxChars) {
                return text ?? "";
            }
            return text.Substring(0, maxChars);
        }

        private static string SafeString(object value) {
            return value == null ? "" : Convert.ToString(value, CultureInfo.InvariantCulture) ?? "";
        }

        private static int SafeInt(object value) {
            if (value == null) {
                return 0;
            }
            try {
                return Convert.ToInt32(value, CultureInfo.InvariantCulture);
            } catch {
                return 0;
            }
        }

        /// <summary>
        /// Creates two clearly marked synthetic sample invoice test emails (XRechnung UBL + ZUGFeRD/CII)
        /// strictly locally in an Outlook folder using Save() only — NEVER Send().
        /// </summary>
        public static MailActionResult CreateSampleTestMails(object outlookApp, string targetEntryId, string targetStoreId) {
            if (outlookApp == null) {
                return MailActionResult.Failure("Outlook-Anwendung ist nicht verfügbar.");
            }
            object session = null;
            object targetFolder = null;
            string tempFolder = null;
            string ublPath = null;
            string ciiPath = null;
            try {
                session = ((dynamic)outlookApp).Session;
                if (session == null) {
                    return MailActionResult.Failure("Outlook-Sitzung ist nicht verfügbar.");
                }
                if (!String.IsNullOrEmpty(targetEntryId)) {
                    object storeArg = String.IsNullOrEmpty(targetStoreId) ? Type.Missing : (object)targetStoreId;
                    targetFolder = ((dynamic)session).GetFolderFromID(targetEntryId, storeArg);
                } else {
                    targetFolder = ((dynamic)session).PickFolder();
                    if (targetFolder == null) {
                        var cancelled = new MailActionResult();
                        cancelled.Succeeded = true;
                        return cancelled;
                    }
                }
                if (targetFolder == null) {
                    return MailActionResult.Failure("Der gewählte Outlook-Zielordner konnte nicht geöffnet werden.");
                }

                tempFolder = JobProtocol.CreateFolder();
                UTF8Encoding utf8NoBom = new UTF8Encoding(false);
                ublPath = Path.Combine(tempFolder, SampleInvoices.UblFileName);
                ciiPath = Path.Combine(tempFolder, SampleInvoices.CiiFileName);
                File.WriteAllText(ublPath, SampleInvoices.SampleUblXml, utf8NoBom);
                File.WriteAllText(ciiPath, SampleInvoices.SampleCiiXml, utf8NoBom);

                CreateSingleSampleMail(
                    outlookApp,
                    targetFolder,
                    "[Beispiel] XRechnung UBL · Musterbau GmbH (RE-2026-MUSTER-01)",
                    "SYNTHETISCHE BEISPIEL-TESTMAIL (keine echten Daten, lokal ohne Versand angelegt).\r\n\r\n" +
                    "Diese Nachricht enthält eine fiktive XRechnung (UBL 3.0) zum Ausprobieren von Belegvisier.\r\n" +
                    "Wählen Sie im Menüband „Belegvisier“ die Aktion „Rechnung anzeigen“ oder „Rechnung prüfen“.",
                    ublPath,
                    SampleInvoices.UblFileName);

                CreateSingleSampleMail(
                    outlookApp,
                    targetFolder,
                    "[Beispiel] ZUGFeRD / CII · Musterdienst GmbH (RE-2026-MUSTER-02)",
                    "SYNTHETISCHE BEISPIEL-TESTMAIL (keine echten Daten, lokal ohne Versand angelegt).\r\n\r\n" +
                    "Diese Nachricht enthält eine fiktive EN-16931-Rechnung (CII / ZUGFeRD-XML) zum Ausprobieren von Belegvisier.\r\n" +
                    "Wählen Sie im Menüband „Belegvisier“ die Aktion „Rechnung anzeigen“ oder „Rechnung prüfen“.",
                    ciiPath,
                    SampleInvoices.CiiFileName);

                return MailActionResult.Success(
                    "Zwei synthetische Beispiel-Testmails wurden lokal angelegt (ohne Versand).",
                    null);
            } catch (COMException error) {
                Diagnostics.Write("CreateSampleTestMails COM failed", error);
                return MailActionResult.Failure(FormatComError("Beispiel-Testmails konnten nicht angelegt werden", error));
            } catch (Exception error) {
                Diagnostics.Write("CreateSampleTestMails failed", error);
                return MailActionResult.Failure("Beispiel-Testmails konnten nicht angelegt werden: " + error.Message);
            } finally {
                try { if (!String.IsNullOrEmpty(ublPath) && File.Exists(ublPath)) File.Delete(ublPath); } catch { }
                try { if (!String.IsNullOrEmpty(ciiPath) && File.Exists(ciiPath)) File.Delete(ciiPath); } catch { }
                if (!String.IsNullOrEmpty(tempFolder)) JobProtocol.Clean(tempFolder);
                Release(targetFolder);
                Release(session);
            }
        }

        private static void CreateSingleSampleMail(
            object outlookApp,
            object targetFolder,
            string subject,
            string body,
            string attachmentPath,
            string displayName) {
            object mail = null;
            object attachments = null;
            object addedAttachment = null;
            object moved = null;
            try {
                mail = ((dynamic)outlookApp).CreateItem(OlMailItem);
                if (mail == null) {
                    throw new InvalidOperationException("Outlook hat kein neues E-Mail-Element erstellt.");
                }
                ((dynamic)mail).Subject = subject;
                ((dynamic)mail).BodyFormat = OlFormatPlain;
                ((dynamic)mail).Body = body;
                attachments = ((dynamic)mail).Attachments;
                addedAttachment = ((dynamic)attachments).Add(attachmentPath, OlByValue, 1, displayName);
                // Strictly local save — NEVER call Send().
                ((dynamic)mail).Save();
                if (targetFolder != null) {
                    moved = ((dynamic)mail).Move((dynamic)targetFolder);
                }
            } finally {
                Release(moved);
                Release(addedAttachment);
                Release(attachments);
                Release(mail);
            }
        }

        /// <summary>
        /// Detects hidden Outlook attachments (PR_ATTACHMENT_HIDDEN) and inline CID images
        /// (e.g. signature logos) via MAPI PropertyAccessor so they are not treated as invoices.
        /// </summary>
        internal static bool IsInlineOrHiddenImage(object attachment, string name) {
            if (attachment == null) {
                return false;
            }
            object props = null;
            try {
                props = ((dynamic)attachment).PropertyAccessor;
                if (props == null) {
                    return false;
                }
                try {
                    object hidden = ((dynamic)props).GetProperty(AttachHiddenProperty);
                    if (hidden is bool && (bool)hidden) {
                        return true;
                    }
                } catch (COMException error) {
                    if (unchecked((uint)error.HResult) != MapiNotFound) {
                        Diagnostics.Write("PR_ATTACHMENT_HIDDEN check unavailable", error);
                    }
                } catch {
                }

                if (IsImageFileName(name)) {
                    try {
                        object cidValue = ((dynamic)props).GetProperty(AttachContentIdProperty);
                        string cid = SafeString(cidValue);
                        if (!String.IsNullOrWhiteSpace(cid)) {
                            return true;
                        }
                    } catch (COMException error) {
                        if (unchecked((uint)error.HResult) != MapiNotFound) {
                            Diagnostics.Write("PR_ATTACH_CONTENT_ID check unavailable", error);
                        }
                    } catch {
                    }
                }
                return false;
            } catch {
                return false;
            } finally {
                Release(props);
            }
        }

        private static bool IsImageFileName(string name) {
            if (String.IsNullOrWhiteSpace(name)) {
                return false;
            }
            string ext = Path.GetExtension(name);
            if (String.IsNullOrEmpty(ext)) {
                return false;
            }
            for (int i = 0; i < InlineImageExtensions.Length; i++) {
                if (String.Equals(ext, InlineImageExtensions[i], StringComparison.OrdinalIgnoreCase)) {
                    return true;
                }
            }
            return false;
        }

        private static void Release(object comObject) {
            try {
                if (comObject != null && Marshal.IsComObject(comObject)) {
                    Marshal.ReleaseComObject(comObject);
                }
            } catch (Exception error) {
                Diagnostics.Write("COM release failed", error);
            }
        }
    }
}
