using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization;

namespace EInvoiceViewer.OutlookClassic {
    [DataContract]
    internal sealed class ProcessingLogEntry {
        [DataMember]
        public string TimestampUtc { get; set; }

        [DataMember]
        public string Action { get; set; }

        [DataMember]
        public string Outcome { get; set; }

        [DataMember]
        public string Mailbox { get; set; }

        [DataMember]
        public string Subject { get; set; }

        [DataMember]
        public string Sender { get; set; }

        [DataMember]
        public string AttachmentName { get; set; }

        [DataMember]
        public string InvoiceNumber { get; set; }

        [DataMember]
        public string Details { get; set; }

        [DataMember]
        public string TargetPath { get; set; }

        public ProcessingLogEntry() {
            TimestampUtc = DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture);
            Action = "";
            Outcome = "";
            Mailbox = "";
            Subject = "";
            Sender = "";
            AttachmentName = "";
            InvoiceNumber = "";
            Details = "";
            TargetPath = "";
        }

        internal void Normalize() {
            if (String.IsNullOrWhiteSpace(TimestampUtc)) {
                TimestampUtc = DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture);
            }
            Action = Bound(Action, 120);
            Outcome = Bound(Outcome, 80);
            Mailbox = Bound(Mailbox, 256);
            Subject = Bound(Subject, 300);
            Sender = Bound(Sender, 256);
            AttachmentName = Bound(AttachmentName, 256);
            InvoiceNumber = Bound(InvoiceNumber, 120);
            Details = Bound(Details, 1500);
            TargetPath = Bound(TargetPath, 512);
        }

        internal ProcessingLogEntry Clone() {
            var copy = new ProcessingLogEntry();
            copy.TimestampUtc = TimestampUtc;
            copy.Action = Action;
            copy.Outcome = Outcome;
            copy.Mailbox = Mailbox;
            copy.Subject = Subject;
            copy.Sender = Sender;
            copy.AttachmentName = AttachmentName;
            copy.InvoiceNumber = InvoiceNumber;
            copy.Details = Details;
            copy.TargetPath = TargetPath;
            copy.Normalize();
            return copy;
        }

        private static string Bound(string value, int limit) {
            if (String.IsNullOrEmpty(value)) return "";
            if (value.Length <= limit) return value;
            int len = limit;
            if (len > 0 && Char.IsHighSurrogate(value[len - 1])) len--;
            return value.Substring(0, len);
        }
    }

    internal static class ProcessingLogStore {
        internal const int MaxEntries = 500;
        internal const int MaxLogBytes = 2 * 1024 * 1024;

        private static readonly object Sync = new object();

        internal static string DefaultLogPath {
            get {
                return Path.Combine(WorkflowConfigStore.SettingsDirectory, "processing-log.json");
            }
        }

        internal static void Append(ProcessingLogEntry entry) {
            Append(entry, DefaultLogPath);
        }

        internal static void Append(ProcessingLogEntry entry, string path) {
            if (entry == null) throw new ArgumentNullException("entry");
            ProcessingLogEntry normalized = entry.Clone();
            string fullPath = WorkflowConfigStore.ValidateFilePath(path, true);
            lock (Sync) {
                List<ProcessingLogEntry> entries;
                if (File.Exists(fullPath)) {
                    entries = ReadFromValidatedPath(fullPath);
                } else {
                    entries = new List<ProcessingLogEntry>();
                }
                entries.Add(normalized);
                if (entries.Count > MaxEntries) {
                    int removeCount = entries.Count - MaxEntries;
                    entries.RemoveRange(0, removeCount);
                }
                byte[] payload = WorkflowConfigStore.SerializeJson(entries, MaxLogBytes);
                WorkflowConfigStore.AtomicWriteBytes(fullPath, payload);
            }
        }

        internal static List<ProcessingLogEntry> Load() {
            return Load(DefaultLogPath);
        }

        internal static List<ProcessingLogEntry> Load(string path) {
            string fullPath = WorkflowConfigStore.ValidateFilePath(path, false);
            lock (Sync) {
                if (!File.Exists(fullPath)) {
                    return new List<ProcessingLogEntry>();
                }
                return ReadFromValidatedPath(fullPath);
            }
        }

        internal static void Clear() {
            Clear(DefaultLogPath);
        }

        internal static void Clear(string path) {
            string fullPath = WorkflowConfigStore.ValidateFilePath(path, false);
            lock (Sync) {
                if (File.Exists(fullPath)) {
                    WorkflowConfigStore.EnsureNotReparsePoint(fullPath);
                    File.Delete(fullPath);
                }
            }
        }

        private static List<ProcessingLogEntry> ReadFromValidatedPath(string fullPath) {
            WorkflowConfigStore.EnsureNotReparsePoint(fullPath);
            byte[] bytes = WorkflowConfigStore.ReadBoundedBytes(fullPath, MaxLogBytes);
            if (bytes.Length == 0) {
                return new List<ProcessingLogEntry>();
            }
            List<ProcessingLogEntry> loaded = WorkflowConfigStore.DeserializeJson<List<ProcessingLogEntry>>(bytes);
            if (loaded == null) {
                throw new InvalidDataException("Das Verarbeitungsprotokoll enthält keine gültigen Daten.");
            }
            var result = new List<ProcessingLogEntry>(Math.Min(loaded.Count, MaxEntries));
            int start = loaded.Count > MaxEntries ? loaded.Count - MaxEntries : 0;
            for (int i = start; i < loaded.Count; i++) {
                ProcessingLogEntry item = loaded[i];
                if (item == null) continue;
                item.Normalize();
                result.Add(item);
            }
            return result;
        }
    }
}
