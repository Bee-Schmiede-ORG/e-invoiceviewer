using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace EInvoiceViewer.OutlookClassic {
    /// <summary>
    /// Reusable WinForms editor for subfolder and file name placeholder patterns
    /// with grouped insertion menu and live, exception-safe preview.
    /// </summary>
    internal sealed class PlaceholderEditorControl : UserControl {
        internal const string PreviewFallbackBaseFolder = @"C:\Belege";

        private readonly TextBox _subFolderText;
        private readonly TextBox _fileNameText;
        private readonly Button _insertButton;
        private readonly ContextMenuStrip _insertMenu;
        private readonly Label _previewTitleLabel;
        private readonly Label _previewLabel;
        private readonly ToolTip _toolTip;

        private TextBox _activeInput;
        private string _baseFolder;
        private string _extension;
        private bool _suppressEvents;
        private bool _isPreviewValid;
        private string _previewError;

        internal event EventHandler PatternChanged;

        internal string BaseFolder {
            get { return _baseFolder; }
            set {
                _baseFolder = value ?? "";
                UpdatePreview();
            }
        }

        internal string SubFolderPattern {
            get { return _subFolderText.Text; }
            set {
                string next = value ?? "";
                if (String.Equals(_subFolderText.Text, next, StringComparison.Ordinal)) {
                    return;
                }
                _suppressEvents = true;
                try {
                    _subFolderText.Text = next;
                } finally {
                    _suppressEvents = false;
                }
                UpdatePreview();
                RaisePatternChanged();
            }
        }

        internal string FileNamePattern {
            get { return _fileNameText.Text; }
            set {
                string next = value ?? "";
                if (String.Equals(_fileNameText.Text, next, StringComparison.Ordinal)) {
                    return;
                }
                _suppressEvents = true;
                try {
                    _fileNameText.Text = next;
                } finally {
                    _suppressEvents = false;
                }
                UpdatePreview();
                RaisePatternChanged();
            }
        }

        internal string Extension {
            get { return _extension; }
            set {
                _extension = String.IsNullOrWhiteSpace(value) ? ".xml" : value.Trim();
                UpdatePreview();
            }
        }

        internal bool IsPreviewValid {
            get { return _isPreviewValid; }
        }

        internal string PreviewError {
            get { return _previewError; }
        }

        internal string PreviewText {
            get { return _previewLabel.Text; }
        }

        internal PlaceholderEditorControl() {
            _baseFolder = "";
            _extension = ".xml";
            _isPreviewValid = true;
            _previewError = "";

            SuspendLayout();
            AutoScaleDimensions = new SizeF(96F, 96F);
            AutoScaleMode = AutoScaleMode.Dpi;
            BackColor = Color.Transparent;
            ForeColor = WindowBranding.Ink;
            Margin = new Padding(0);
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;

            _toolTip = new ToolTip();
            _insertMenu = BuildPlaceholderMenu();

            var layout = new TableLayoutPanel();
            layout.ColumnCount = 3;
            layout.RowCount = 3;
            layout.Dock = DockStyle.Fill;
            layout.AutoSize = true;
            layout.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            layout.Margin = new Padding(0);
            layout.Padding = new Padding(0);
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 108F));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var subLabel = new Label();
            subLabel.Text = "Unterordner:";
            subLabel.AutoSize = true;
            subLabel.Anchor = AnchorStyles.Left;
            subLabel.Margin = new Padding(0, 6, 8, 6);

            _subFolderText = new TextBox();
            _subFolderText.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            _subFolderText.Margin = new Padding(0, 3, 6, 4);
            _subFolderText.TabIndex = 0;
            _subFolderText.AccessibleName = "Unterordnermuster";
            _subFolderText.AccessibleDescription = "Optionaler relativer Unterordner mit Platzhaltern, z. B. {Jahr}/{Monat}";
            _subFolderText.Enter += OnInputEnter;
            _subFolderText.TextChanged += OnInputTextChanged;
            _toolTip.SetToolTip(_subFolderText, "Optional, z. B. {Jahr}/{Monat} oder {Lieferant}");

            var subHint = new Label();
            subHint.Text = "z. B. {Jahr}/{Monat}";
            subHint.AutoSize = true;
            subHint.Anchor = AnchorStyles.Left;
            subHint.Margin = new Padding(2, 6, 0, 6);
            subHint.ForeColor = SystemInformation.HighContrast ? SystemColors.GrayText : Color.FromArgb(95, 92, 84);

            var fileLabel = new Label();
            fileLabel.Text = "Dateiname:";
            fileLabel.AutoSize = true;
            fileLabel.Anchor = AnchorStyles.Left;
            fileLabel.Margin = new Padding(0, 6, 8, 6);

            _fileNameText = new TextBox();
            _fileNameText.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            _fileNameText.Margin = new Padding(0, 3, 6, 4);
            _fileNameText.TabIndex = 1;
            _fileNameText.AccessibleName = "Dateinamensmuster";
            _fileNameText.AccessibleDescription = "Dateinamensmuster ohne Dateiendung mit Platzhaltern";
            _fileNameText.Text = StorageTemplate.DefaultFileNamePattern;
            _fileNameText.Enter += OnInputEnter;
            _fileNameText.TextChanged += OnInputTextChanged;
            _toolTip.SetToolTip(_fileNameText, "Dateiname ohne Endung, z. B. {Rechnungsdatum}_{Lieferant}_{Rechnungsnummer}");

            _insertButton = new Button();
            _insertButton.Text = "Platzhalter einfügen …";
            _insertButton.AutoSize = true;
            _insertButton.Anchor = AnchorStyles.Right;
            _insertButton.Margin = new Padding(2, 2, 0, 3);
            _insertButton.TabIndex = 2;
            _insertButton.AccessibleName = "Platzhalter einfügen";
            _insertButton.Click += OnInsertButtonClick;
            WindowBranding.StyleButton(_insertButton, false);

            _previewTitleLabel = new Label();
            _previewTitleLabel.Text = "Vorschau:";
            _previewTitleLabel.AutoSize = true;
            _previewTitleLabel.Anchor = AnchorStyles.Left | AnchorStyles.Top;
            _previewTitleLabel.Margin = new Padding(0, 6, 8, 2);

            _previewLabel = new Label();
            _previewLabel.AutoSize = true;
            _previewLabel.MaximumSize = new Size(760, 0);
            _previewLabel.Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top;
            _previewLabel.Margin = new Padding(0, 6, 0, 2);
            _previewLabel.AccessibleName = "Vorschau des Zielpfads";
            _previewLabel.Text = "";

            layout.Controls.Add(subLabel, 0, 0);
            layout.Controls.Add(_subFolderText, 1, 0);
            layout.Controls.Add(subHint, 2, 0);

            layout.Controls.Add(fileLabel, 0, 1);
            layout.Controls.Add(_fileNameText, 1, 1);
            layout.Controls.Add(_insertButton, 2, 1);

            layout.Controls.Add(_previewTitleLabel, 0, 2);
            layout.Controls.Add(_previewLabel, 1, 2);
            layout.SetColumnSpan(_previewLabel, 2);

            Controls.Add(layout);
            _activeInput = _fileNameText;
            ResumeLayout(false);
            PerformLayout();

            UpdatePreview();
        }

        internal void InsertToken(string token) {
            if (String.IsNullOrEmpty(token)) {
                return;
            }
            TextBox target = _activeInput ?? _fileNameText;
            int start = target.SelectionStart;
            int length = target.SelectionLength;
            string current = target.Text ?? "";
            if (start < 0) start = current.Length;
            if (start > current.Length) start = current.Length;
            if (length < 0) length = 0;
            if (start + length > current.Length) length = current.Length - start;

            string updated = current.Substring(0, start) + token + current.Substring(start + length);
            target.Text = updated;
            target.SelectionStart = start + token.Length;
            target.SelectionLength = 0;
            target.Focus();
        }

        internal static string BuildSafePreview(
            string baseFolder,
            string subFolderPattern,
            string fileNamePattern,
            string extension,
            out bool isValid,
            out string error) {
            bool usingFallback = String.IsNullOrWhiteSpace(baseFolder);
            string effectiveBase = usingFallback ? PreviewFallbackBaseFolder : baseFolder.Trim();
            string effectiveExt = String.IsNullOrWhiteSpace(extension) ? ".xml" : extension.Trim();
            try {
                string preview = InvoicePlaceholders.BuildPreview(
                    effectiveBase,
                    subFolderPattern ?? "",
                    fileNamePattern ?? "",
                    effectiveExt,
                    null);
                isValid = true;
                error = "";
                if (usingFallback) {
                    return preview + " (Beispiel-Basisordner)";
                }
                return preview;
            } catch (ArgumentException ex) {
                isValid = false;
                error = ex.Message;
                return "Ungültiges Muster: " + ex.Message;
            } catch (PathTooLongException ex) {
                isValid = false;
                error = ex.Message;
                return "Pfad zu lang: " + ex.Message;
            } catch (IOException ex) {
                isValid = false;
                error = ex.Message;
                return "Pfad nicht zulässig: " + ex.Message;
            } catch (Exception ex) {
                isValid = false;
                error = ex.Message;
                return "Vorschau nicht verfügbar: " + ex.Message;
            }
        }

        protected override void OnEnabledChanged(EventArgs e) {
            base.OnEnabledChanged(e);
            if (_subFolderText != null) _subFolderText.Enabled = Enabled;
            if (_fileNameText != null) _fileNameText.Enabled = Enabled;
            if (_insertButton != null) _insertButton.Enabled = Enabled;
            UpdatePreview();
        }

        protected override void Dispose(bool disposing) {
            if (disposing) {
                if (_insertMenu != null) {
                    _insertMenu.Dispose();
                }
                if (_toolTip != null) {
                    _toolTip.Dispose();
                }
            }
            base.Dispose(disposing);
        }

        private ContextMenuStrip BuildPlaceholderMenu() {
            var menu = new ContextMenuStrip();
            menu.ShowImageMargin = false;
            menu.AccessibleName = "Platzhaltergruppen";

            var groupOrder = new List<string>();
            var grouped = new Dictionary<string, List<PlaceholderInfo>>(StringComparer.Ordinal);
            IList<PlaceholderInfo> catalog = InvoicePlaceholders.All;
            for (int i = 0; i < catalog.Count; i++) {
                PlaceholderInfo info = catalog[i];
                if (info == null) continue;
                string groupName = String.IsNullOrWhiteSpace(info.Group) ? "Weitere" : info.Group;
                List<PlaceholderInfo> items;
                if (!grouped.TryGetValue(groupName, out items)) {
                    items = new List<PlaceholderInfo>();
                    grouped[groupName] = items;
                    groupOrder.Add(groupName);
                }
                items.Add(info);
            }

            for (int g = 0; g < groupOrder.Count; g++) {
                string groupName = groupOrder[g];
                var groupItem = new ToolStripMenuItem(groupName);
                List<PlaceholderInfo> items = grouped[groupName];
                for (int i = 0; i < items.Count; i++) {
                    PlaceholderInfo info = items[i];
                    string token = info.Token;
                    var item = new ToolStripMenuItem(info.Token + "  —  " + info.Description);
                    item.ToolTipText = "Beispiel: " + info.Example;
                    item.Tag = token;
                    item.Click += OnPlaceholderMenuItemClick;
                    groupItem.DropDownItems.Add(item);
                }
                menu.Items.Add(groupItem);
            }

            return menu;
        }

        private void OnInputEnter(object sender, EventArgs e) {
            TextBox box = sender as TextBox;
            if (box != null) {
                _activeInput = box;
            }
        }

        private void OnInputTextChanged(object sender, EventArgs e) {
            if (_suppressEvents) {
                return;
            }
            UpdatePreview();
            RaisePatternChanged();
        }

        private void OnInsertButtonClick(object sender, EventArgs e) {
            if (_insertMenu.Items.Count == 0) {
                return;
            }
            _insertMenu.Show(_insertButton, new Point(0, _insertButton.Height));
        }

        private void OnPlaceholderMenuItemClick(object sender, EventArgs e) {
            ToolStripMenuItem item = sender as ToolStripMenuItem;
            if (item == null) return;
            string token = item.Tag as string;
            if (!String.IsNullOrEmpty(token)) {
                InsertToken(token);
            }
        }

        private void UpdatePreview() {
            if (_previewLabel == null) return;
            bool valid;
            string error;
            string text = BuildSafePreview(
                _baseFolder,
                _subFolderText != null ? _subFolderText.Text : "",
                _fileNameText != null ? _fileNameText.Text : "",
                _extension,
                out valid,
                out error);
            _isPreviewValid = valid;
            _previewError = error;
            _previewLabel.Text = text;
            if (SystemInformation.HighContrast) {
                _previewLabel.ForeColor = Enabled ? SystemColors.WindowText : SystemColors.GrayText;
            } else if (!Enabled) {
                _previewLabel.ForeColor = Color.FromArgb(130, 126, 118);
            } else if (!valid) {
                _previewLabel.ForeColor = Color.FromArgb(156, 36, 28);
            } else {
                _previewLabel.ForeColor = Color.FromArgb(72, 68, 60);
            }
        }

        private void RaisePatternChanged() {
            EventHandler handler = PatternChanged;
            if (handler != null) {
                handler(this, EventArgs.Empty);
            }
        }
    }
}
