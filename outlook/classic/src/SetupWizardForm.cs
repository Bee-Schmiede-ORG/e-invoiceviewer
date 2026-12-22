using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;

namespace EInvoiceViewer.OutlookClassic {
    /// <summary>
    /// Guided 5-step wizard to configure a new Belegvisier mailbox profile.
    /// Automatic monitoring stays unchecked (disabled) by default.
    /// </summary>
    internal sealed class SetupWizardForm : Form {
        private const int StepCount = 5;

        private static readonly string[] StepLabels = new string[] {
            "1 Postfach",
            "2 Gültige",
            "3 Fehlerhafte",
            "4 Sonstige",
            "5 Fertig"
        };

        private readonly List<OutlookMailboxInfo> _mailboxes;
        private readonly string _defaultDatevAddress;
        private readonly string _defaultStorageFolder;
        private readonly Func<FolderPickResult> _pickFolder;

        private readonly Label[] _stepHeaderLabels;
        private readonly Panel[] _stepPanels;
        private readonly Label _titleLabel;
        private readonly Label _subtitleLabel;
        private readonly Button _backButton;
        private readonly Button _nextButton;
        private readonly Button _cancelButton;

        // Step 0: Mailbox
        private RadioButton _singleMailboxRadio;
        private ComboBox _mailboxCombo;
        private RadioButton _allMailboxesRadio;
        private TextBox _profileNameText;
        private TextBox _recipientFilterText;
        private bool _profileNameTouched;

        // Step 1: Valid invoices
        private CheckBox _validSaveInvoiceCheck;
        private TextBox _validInvoiceFolderText;
        private Button _validInvoiceBrowseButton;
        private CheckBox _validSaveReportPdfCheck;
        private CheckBox _validSaveVizPdfCheck;
        private CheckBox _validSaveXmlCheck;
        private CheckBox _validSaveMailPdfCheck;
        private TextBox _validMailFolderText;
        private Button _validMailBrowseButton;
        private CheckBox _validCategoryCheck;
        private TextBox _validCategoryText;
        private CheckBox _validMoveCheck;
        private TextBox _validMovePathText;
        private Button _validMovePickButton;
        private string _validMoveEntryId;
        private string _validMoveStoreId;
        private CheckBox _validWriteResultCheck;
        private CheckBox _validForwardDatevCheck;
        private TextBox _validForwardAddressText;

        // Step 2: Invalid invoices
        private CheckBox _invalidSaveInvoiceCheck;
        private TextBox _invalidInvoiceFolderText;
        private Button _invalidInvoiceBrowseButton;
        private CheckBox _invalidCategoryCheck;
        private TextBox _invalidCategoryText;
        private CheckBox _invalidMoveCheck;
        private TextBox _invalidMovePathText;
        private Button _invalidMovePickButton;
        private string _invalidMoveEntryId;
        private string _invalidMoveStoreId;
        private CheckBox _invalidWriteResultCheck;
        private CheckBox _invalidNotifyCheck;
        private TextBox _invalidNotifyAddressText;
        private CheckBox _invalidNotifyReportsCheck;

        // Step 3: Non-invoice mails
        private RadioButton _otherNoneRadio;
        private RadioButton _otherMoveRadio;
        private TextBox _otherMovePathText;
        private Button _otherMovePickButton;
        private string _otherMoveEntryId;
        private string _otherMoveStoreId;
        private RadioButton _otherPdfRadio;
        private TextBox _otherPdfFolderText;
        private Button _otherPdfBrowseButton;

        // Step 4: Summary & opt-in
        private TextBox _summaryText;
        private CheckBox _autoMonitorCheck;

        private Font _headerFont;
        private Font _headerActiveFont;
        private Font _titleFont;
        private Font _boldFont;

        private int _currentStep;
        private bool _initializing;

        internal MailboxProfile CreatedProfile { get; private set; }

        internal SetupWizardForm(
            IList<OutlookMailboxInfo> mailboxes,
            string defaultDatevAddress,
            string defaultStorageFolder,
            Func<FolderPickResult> pickFolder) {
            _initializing = true;
            _mailboxes = new List<OutlookMailboxInfo>();
            if (mailboxes != null) {
                for (int i = 0; i < mailboxes.Count; i++) {
                    if (mailboxes[i] != null) {
                        _mailboxes.Add(mailboxes[i]);
                    }
                }
            }
            _defaultDatevAddress = defaultDatevAddress ?? "";
            _defaultStorageFolder = defaultStorageFolder ?? "";
            _pickFolder = pickFolder;

            _validMoveEntryId = "";
            _validMoveStoreId = "";
            _invalidMoveEntryId = "";
            _invalidMoveStoreId = "";
            _otherMoveEntryId = "";
            _otherMoveStoreId = "";

            _stepHeaderLabels = new Label[StepCount];
            _stepPanels = new Panel[StepCount];

            SuspendLayout();
            Text = ProductInfo.Title + " – Einrichtungsassistent";
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.Sizable;
            MinimumSize = new Size(700, 560);
            Size = new Size(790, 620);
            MaximizeBox = true;
            MinimizeBox = false;
            ShowInTaskbar = false;
            KeyPreview = true;
            WindowBranding.Apply(this);

            _headerFont = new Font(Font.FontFamily, Math.Max(8.5F, Font.Size), FontStyle.Regular);
            _headerActiveFont = new Font(Font.FontFamily, Math.Max(8.5F, Font.Size), FontStyle.Bold);
            _titleFont = new Font(Font.FontFamily, Font.Size + 4F, FontStyle.Bold);
            _boldFont = new Font(Font.FontFamily, Font.Size, FontStyle.Bold);

            var root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 1;
            root.RowCount = 4;
            root.Margin = new Padding(0);
            root.Padding = new Padding(0);
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            // Step header bar
            Panel progressBar = BuildProgressHeader();

            // Page heading
            var headingPanel = new Panel();
            headingPanel.Dock = DockStyle.Fill;
            headingPanel.AutoSize = true;
            headingPanel.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            headingPanel.Padding = new Padding(20, 14, 20, 8);
            headingPanel.BackColor = WindowBranding.Surface;

            var headingStack = new TableLayoutPanel();
            headingStack.ColumnCount = 1;
            headingStack.RowCount = 2;
            headingStack.Dock = DockStyle.Top;
            headingStack.AutoSize = true;
            headingStack.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            headingStack.Margin = new Padding(0);

            _titleLabel = new Label();
            _titleLabel.Font = _titleFont;
            _titleLabel.AutoSize = true;
            _titleLabel.Margin = new Padding(0, 0, 0, 2);

            _subtitleLabel = new Label();
            _subtitleLabel.AutoSize = true;
            _subtitleLabel.MaximumSize = new Size(730, 0);
            _subtitleLabel.Margin = new Padding(0);
            _subtitleLabel.ForeColor = SystemInformation.HighContrast ? SystemColors.WindowText : Color.FromArgb(80, 76, 68);

            headingStack.Controls.Add(_titleLabel, 0, 0);
            headingStack.Controls.Add(_subtitleLabel, 0, 1);
            headingPanel.Controls.Add(headingStack);

            // Step host
            var contentHost = new Panel();
            contentHost.Dock = DockStyle.Fill;
            contentHost.Padding = new Padding(20, 4, 20, 10);
            contentHost.BackColor = WindowBranding.Surface;

            _stepPanels[0] = BuildStep0Mailbox();
            _stepPanels[1] = BuildStep1Valid();
            _stepPanels[2] = BuildStep2Invalid();
            _stepPanels[3] = BuildStep3Other();
            _stepPanels[4] = BuildStep4Finish();

            for (int i = 0; i < StepCount; i++) {
                _stepPanels[i].Dock = DockStyle.Fill;
                _stepPanels[i].AutoScroll = true;
                _stepPanels[i].Visible = false;
                contentHost.Controls.Add(_stepPanels[i]);
            }

            // Bottom footer bar
            var footer = new Panel();
            footer.Dock = DockStyle.Fill;
            footer.AutoSize = true;
            footer.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            footer.Padding = new Padding(20, 10, 20, 14);
            footer.BackColor = SystemInformation.HighContrast ? SystemColors.Control : Color.FromArgb(244, 239, 228);

            var footerLine = new Panel();
            footerLine.Dock = DockStyle.Top;
            footerLine.Height = 1;
            footerLine.BackColor = WindowBranding.Line;

            var footerButtons = new TableLayoutPanel();
            footerButtons.Dock = DockStyle.Fill;
            footerButtons.AutoSize = true;
            footerButtons.ColumnCount = 4;
            footerButtons.RowCount = 1;
            footerButtons.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            footerButtons.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            footerButtons.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            footerButtons.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            footerButtons.Padding = new Padding(0, 8, 0, 0);

            _cancelButton = new Button();
            _cancelButton.Text = "Abbrechen";
            _cancelButton.DialogResult = DialogResult.Cancel;
            _cancelButton.AutoSize = true;
            _cancelButton.MinimumSize = new Size(96, 30);
            _cancelButton.Margin = new Padding(0);
            _cancelButton.TabIndex = 10;
            WindowBranding.StyleButton(_cancelButton, false);

            _backButton = new Button();
            _backButton.Text = "< Zurück";
            _backButton.AutoSize = true;
            _backButton.MinimumSize = new Size(96, 30);
            _backButton.Margin = new Padding(0, 0, 8, 0);
            _backButton.TabIndex = 11;
            _backButton.Click += OnBackClick;
            WindowBranding.StyleButton(_backButton, false);

            _nextButton = new Button();
            _nextButton.Text = "Weiter >";
            _nextButton.AutoSize = true;
            _nextButton.MinimumSize = new Size(116, 30);
            _nextButton.Margin = new Padding(0);
            _nextButton.TabIndex = 12;
            _nextButton.Click += OnNextClick;
            WindowBranding.StyleButton(_nextButton, true);

            footerButtons.Controls.Add(_cancelButton, 0, 0);
            footerButtons.Controls.Add(_backButton, 2, 0);
            footerButtons.Controls.Add(_nextButton, 3, 0);

            footer.Controls.Add(footerButtons);
            footer.Controls.Add(footerLine);

            root.Controls.Add(progressBar, 0, 0);
            root.Controls.Add(headingPanel, 0, 1);
            root.Controls.Add(contentHost, 0, 2);
            root.Controls.Add(footer, 0, 3);
            Controls.Add(root);

            AcceptButton = _nextButton;
            CancelButton = _cancelButton;

            _initializing = false;
            UpdateEnabledStates();
            ShowStep(0);
            ResumeLayout(false);
            PerformLayout();
        }

        protected override void Dispose(bool disposing) {
            if (disposing) {
                if (_headerFont != null) _headerFont.Dispose();
                if (_headerActiveFont != null) _headerActiveFont.Dispose();
                if (_titleFont != null) _titleFont.Dispose();
                if (_boldFont != null) _boldFont.Dispose();
            }
            base.Dispose(disposing);
        }

        private Panel BuildProgressHeader() {
            bool hc = SystemInformation.HighContrast;
            var bar = new Panel();
            bar.Dock = DockStyle.Fill;
            bar.AutoSize = true;
            bar.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            bar.BackColor = hc ? SystemColors.ControlDarkDark : WindowBranding.Dark;
            bar.Padding = new Padding(20, 12, 20, 12);

            var flow = new FlowLayoutPanel();
            flow.Dock = DockStyle.Fill;
            flow.AutoSize = true;
            flow.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            flow.WrapContents = true;
            flow.Margin = new Padding(0);
            flow.BackColor = Color.Transparent;

            for (int i = 0; i < StepCount; i++) {
                var stepLabel = new Label();
                stepLabel.Text = StepLabels[i];
                stepLabel.AutoSize = true;
                stepLabel.Font = _headerFont;
                stepLabel.Margin = new Padding(0, 2, 6, 2);
                stepLabel.AccessibleName = "Schritt " + (i + 1) + ": " + StepLabels[i];
                _stepHeaderLabels[i] = stepLabel;
                flow.Controls.Add(stepLabel);

                if (i < StepCount - 1) {
                    var arrow = new Label();
                    arrow.Text = "→";
                    arrow.AutoSize = true;
                    arrow.Font = _headerFont;
                    arrow.Margin = new Padding(0, 2, 6, 2);
                    arrow.ForeColor = hc ? SystemColors.HighlightText : Color.FromArgb(145, 140, 130);
                    flow.Controls.Add(arrow);
                }
            }

            bar.Controls.Add(flow);
            return bar;
        }

        private Panel BuildStep0Mailbox() {
            var panel = CreateStepContainer();
            int row = 0;

            _singleMailboxRadio = new RadioButton();
            _singleMailboxRadio.Text = "Bestimmtes Outlook-Postfach auswählen:";
            _singleMailboxRadio.AutoSize = true;
            _singleMailboxRadio.Margin = new Padding(0, 6, 0, 4);
            _singleMailboxRadio.TabIndex = 0;
            _singleMailboxRadio.CheckedChanged += OnStep0SelectionChanged;
            panel.Controls.Add(_singleMailboxRadio, 0, row++);
            panel.SetColumnSpan(_singleMailboxRadio, 2);

            _mailboxCombo = new ComboBox();
            _mailboxCombo.DropDownStyle = ComboBoxStyle.DropDownList;
            _mailboxCombo.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            _mailboxCombo.Margin = new Padding(22, 2, 0, 8);
            _mailboxCombo.TabIndex = 1;
            _mailboxCombo.AccessibleName = "Erkanntes Outlook-Postfach";
            for (int i = 0; i < _mailboxes.Count; i++) {
                _mailboxCombo.Items.Add(_mailboxes[i]);
            }
            if (_mailboxes.Count > 0) {
                int defaultIdx = 0;
                for (int i = 0; i < _mailboxes.Count; i++) {
                    if (_mailboxes[i].IsDefaultStore) {
                        defaultIdx = i;
                        break;
                    }
                }
                _mailboxCombo.SelectedIndex = defaultIdx;
                _singleMailboxRadio.Checked = true;
            } else {
                _mailboxCombo.Items.Add("(Keine Outlook-Postfächer erkannt)");
                _mailboxCombo.SelectedIndex = 0;
                _mailboxCombo.Enabled = false;
                _singleMailboxRadio.Enabled = false;
            }
            _mailboxCombo.SelectedIndexChanged += OnMailboxComboChanged;
            panel.Controls.Add(_mailboxCombo, 0, row++);
            panel.SetColumnSpan(_mailboxCombo, 2);

            _allMailboxesRadio = new RadioButton();
            _allMailboxesRadio.Text = "Posteingänge aller Postfächer";
            _allMailboxesRadio.AutoSize = true;
            _allMailboxesRadio.Margin = new Padding(0, 4, 0, 12);
            _allMailboxesRadio.TabIndex = 2;
            if (_mailboxes.Count == 0) {
                _allMailboxesRadio.Checked = true;
            }
            _allMailboxesRadio.CheckedChanged += OnStep0SelectionChanged;
            panel.Controls.Add(_allMailboxesRadio, 0, row++);
            panel.SetColumnSpan(_allMailboxesRadio, 2);

            var nameLabel = new Label();
            nameLabel.Text = "Profilname:";
            nameLabel.AutoSize = true;
            nameLabel.Anchor = AnchorStyles.Left;
            nameLabel.Margin = new Padding(0, 6, 8, 6);

            _profileNameText = new TextBox();
            _profileNameText.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            _profileNameText.Margin = new Padding(0, 3, 0, 6);
            _profileNameText.TabIndex = 3;
            _profileNameText.AccessibleName = "Profilname";
            _profileNameText.Text = SuggestProfileName();
            _profileNameText.TextChanged += OnProfileNameChanged;

            panel.Controls.Add(nameLabel, 0, row);
            panel.Controls.Add(_profileNameText, 1, row++);

            var filterLabel = new Label();
            filterLabel.Text = "Empfängerfilter (optional):";
            filterLabel.AutoSize = true;
            filterLabel.Anchor = AnchorStyles.Left;
            filterLabel.Margin = new Padding(0, 6, 8, 6);

            _recipientFilterText = new TextBox();
            _recipientFilterText.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            _recipientFilterText.Margin = new Padding(0, 3, 0, 4);
            _recipientFilterText.TabIndex = 4;
            _recipientFilterText.AccessibleName = "Empfängerfilter";

            panel.Controls.Add(filterLabel, 0, row);
            panel.Controls.Add(_recipientFilterText, 1, row++);

            Label filterHint = CreateHintLabel("Optional: Nur E-Mails bearbeiten, deren Empfänger diese Adresse enthält (z. B. rechnungen@beispiel.invalid).");
            panel.Controls.Add(filterHint, 1, row++);

            return WrapInScrollPanel(panel);
        }

        private Panel BuildStep1Valid() {
            var panel = CreateStepContainer();
            int row = 0;

            _validSaveInvoiceCheck = new CheckBox();
            _validSaveInvoiceCheck.Text = "Gültige E-Rechnungen lokal ablegen";
            _validSaveInvoiceCheck.AutoSize = true;
            _validSaveInvoiceCheck.Checked = !String.IsNullOrWhiteSpace(_defaultStorageFolder);
            _validSaveInvoiceCheck.Margin = new Padding(0, 4, 0, 4);
            _validSaveInvoiceCheck.CheckedChanged += OnAnyOptionChanged;
            panel.Controls.Add(_validSaveInvoiceCheck, 0, row++);
            panel.SetColumnSpan(_validSaveInvoiceCheck, 2);

            panel.Controls.Add(CreateFolderRow(out _validInvoiceFolderText, out _validInvoiceBrowseButton, _defaultStorageFolder, "Zielordner für gültige Rechnungen", OnBrowseValidInvoiceFolder), 0, row++);
            panel.SetColumnSpan(panel.GetControlFromPosition(0, row - 1), 2);

            _validSaveReportPdfCheck = CreateIndentedCheck("Prüfbericht als PDF mitspeichern", true);
            panel.Controls.Add(_validSaveReportPdfCheck, 0, row++);
            panel.SetColumnSpan(_validSaveReportPdfCheck, 2);

            _validSaveVizPdfCheck = CreateIndentedCheck("Datenvisualisierung als PDF mitspeichern", true);
            panel.Controls.Add(_validSaveVizPdfCheck, 0, row++);
            panel.SetColumnSpan(_validSaveVizPdfCheck, 2);

            _validSaveXmlCheck = CreateIndentedCheck("Eingebettetes ZUGFeRD-XML separat speichern", false);
            panel.Controls.Add(_validSaveXmlCheck, 0, row++);
            panel.SetColumnSpan(_validSaveXmlCheck, 2);

            _validSaveMailPdfCheck = new CheckBox();
            _validSaveMailPdfCheck.Text = "Zugehörige E-Mail als PDF ablegen";
            _validSaveMailPdfCheck.AutoSize = true;
            _validSaveMailPdfCheck.Margin = new Padding(0, 8, 0, 4);
            _validSaveMailPdfCheck.CheckedChanged += OnAnyOptionChanged;
            panel.Controls.Add(_validSaveMailPdfCheck, 0, row++);
            panel.SetColumnSpan(_validSaveMailPdfCheck, 2);

            panel.Controls.Add(CreateFolderRow(out _validMailFolderText, out _validMailBrowseButton, _defaultStorageFolder, "Zielordner für E-Mail-PDF", OnBrowseValidMailFolder), 0, row++);
            panel.SetColumnSpan(panel.GetControlFromPosition(0, row - 1), 2);

            _validCategoryCheck = new CheckBox();
            _validCategoryCheck.Text = "Outlook-Kategorie zuweisen:";
            _validCategoryCheck.AutoSize = true;
            _validCategoryCheck.Anchor = AnchorStyles.Left;
            _validCategoryCheck.Margin = new Padding(0, 8, 8, 4);
            _validCategoryCheck.CheckedChanged += OnAnyOptionChanged;

            _validCategoryText = new TextBox();
            _validCategoryText.Text = "E-Rechnung gültig";
            _validCategoryText.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            _validCategoryText.Margin = new Padding(0, 6, 0, 4);
            _validCategoryText.AccessibleName = "Kategorie für gültige Rechnungen";

            panel.Controls.Add(_validCategoryCheck, 0, row);
            panel.Controls.Add(_validCategoryText, 1, row++);

            _validMoveCheck = new CheckBox();
            _validMoveCheck.Text = "In Outlook-Ordner verschieben:";
            _validMoveCheck.AutoSize = true;
            _validMoveCheck.Anchor = AnchorStyles.Left;
            _validMoveCheck.Margin = new Padding(0, 6, 8, 4);
            _validMoveCheck.CheckedChanged += OnAnyOptionChanged;

            panel.Controls.Add(_validMoveCheck, 0, row);
            panel.Controls.Add(CreateOutlookPickerRow(out _validMovePathText, out _validMovePickButton, OnPickValidMoveFolder), 1, row++);

            _validWriteResultCheck = new CheckBox();
            _validWriteResultCheck.Text = "Prüfvermerk in E-Mail schreiben (nur ungeschützte, unsignierte E-Mails)";
            _validWriteResultCheck.AutoSize = true;
            _validWriteResultCheck.Margin = new Padding(0, 8, 0, 4);
            panel.Controls.Add(_validWriteResultCheck, 0, row++);
            panel.SetColumnSpan(_validWriteResultCheck, 2);

            _validForwardDatevCheck = new CheckBox();
            _validForwardDatevCheck.Text = "An DATEV weiterleiten:";
            _validForwardDatevCheck.AutoSize = true;
            _validForwardDatevCheck.Anchor = AnchorStyles.Left;
            _validForwardDatevCheck.Margin = new Padding(0, 6, 8, 4);
            _validForwardDatevCheck.CheckedChanged += OnAnyOptionChanged;

            _validForwardAddressText = new TextBox();
            _validForwardAddressText.Text = _defaultDatevAddress;
            _validForwardAddressText.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            _validForwardAddressText.Margin = new Padding(0, 4, 0, 4);
            _validForwardAddressText.AccessibleName = "DATEV-Empfängeradresse";

            panel.Controls.Add(_validForwardDatevCheck, 0, row);
            panel.Controls.Add(_validForwardAddressText, 1, row++);

            return WrapInScrollPanel(panel);
        }

        private Panel BuildStep2Invalid() {
            var panel = CreateStepContainer();
            int row = 0;

            _invalidSaveInvoiceCheck = new CheckBox();
            _invalidSaveInvoiceCheck.Text = "Fehlerhafte E-Rechnungen in einem separaten Ordner ablegen";
            _invalidSaveInvoiceCheck.AutoSize = true;
            _invalidSaveInvoiceCheck.Margin = new Padding(0, 4, 0, 4);
            _invalidSaveInvoiceCheck.CheckedChanged += OnAnyOptionChanged;
            panel.Controls.Add(_invalidSaveInvoiceCheck, 0, row++);
            panel.SetColumnSpan(_invalidSaveInvoiceCheck, 2);

            panel.Controls.Add(CreateFolderRow(out _invalidInvoiceFolderText, out _invalidInvoiceBrowseButton, "", "Separater Ordner für fehlerhafte Rechnungen", OnBrowseInvalidInvoiceFolder), 0, row++);
            panel.SetColumnSpan(panel.GetControlFromPosition(0, row - 1), 2);

            _invalidCategoryCheck = new CheckBox();
            _invalidCategoryCheck.Text = "Outlook-Kategorie zuweisen:";
            _invalidCategoryCheck.AutoSize = true;
            _invalidCategoryCheck.Checked = true;
            _invalidCategoryCheck.Anchor = AnchorStyles.Left;
            _invalidCategoryCheck.Margin = new Padding(0, 10, 8, 4);
            _invalidCategoryCheck.CheckedChanged += OnAnyOptionChanged;

            _invalidCategoryText = new TextBox();
            _invalidCategoryText.Text = "E-Rechnung prüfen";
            _invalidCategoryText.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            _invalidCategoryText.Margin = new Padding(0, 8, 0, 4);
            _invalidCategoryText.AccessibleName = "Kategorie für fehlerhafte Rechnungen";

            panel.Controls.Add(_invalidCategoryCheck, 0, row);
            panel.Controls.Add(_invalidCategoryText, 1, row++);

            _invalidMoveCheck = new CheckBox();
            _invalidMoveCheck.Text = "In Outlook-Ordner verschieben:";
            _invalidMoveCheck.AutoSize = true;
            _invalidMoveCheck.Anchor = AnchorStyles.Left;
            _invalidMoveCheck.Margin = new Padding(0, 8, 8, 4);
            _invalidMoveCheck.CheckedChanged += OnAnyOptionChanged;

            panel.Controls.Add(_invalidMoveCheck, 0, row);
            panel.Controls.Add(CreateOutlookPickerRow(out _invalidMovePathText, out _invalidMovePickButton, OnPickInvalidMoveFolder), 1, row++);

            _invalidWriteResultCheck = new CheckBox();
            _invalidWriteResultCheck.Text = "Prüfvermerk mit Fehlerhinweis in E-Mail schreiben";
            _invalidWriteResultCheck.AutoSize = true;
            _invalidWriteResultCheck.Margin = new Padding(0, 10, 0, 4);
            panel.Controls.Add(_invalidWriteResultCheck, 0, row++);
            panel.SetColumnSpan(_invalidWriteResultCheck, 2);

            _invalidNotifyCheck = new CheckBox();
            _invalidNotifyCheck.Text = "Benachrichtigung senden an:";
            _invalidNotifyCheck.AutoSize = true;
            _invalidNotifyCheck.Anchor = AnchorStyles.Left;
            _invalidNotifyCheck.Margin = new Padding(0, 8, 8, 4);
            _invalidNotifyCheck.CheckedChanged += OnAnyOptionChanged;

            _invalidNotifyAddressText = new TextBox();
            _invalidNotifyAddressText.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            _invalidNotifyAddressText.Margin = new Padding(0, 6, 0, 4);
            _invalidNotifyAddressText.AccessibleName = "Benachrichtigungsadresse";

            panel.Controls.Add(_invalidNotifyCheck, 0, row);
            panel.Controls.Add(_invalidNotifyAddressText, 1, row++);

            _invalidNotifyReportsCheck = CreateIndentedCheck("Prüfberichte an Benachrichtigung anhängen", true);
            panel.Controls.Add(_invalidNotifyReportsCheck, 0, row++);
            panel.SetColumnSpan(_invalidNotifyReportsCheck, 2);

            return WrapInScrollPanel(panel);
        }

        private Panel BuildStep3Other() {
            var panel = CreateStepContainer();
            int row = 0;

            _otherNoneRadio = new RadioButton();
            _otherNoneRadio.Text = "Nichts tun (E-Mail bleibt unverändert im Posteingang)";
            _otherNoneRadio.AutoSize = true;
            _otherNoneRadio.Checked = true;
            _otherNoneRadio.Margin = new Padding(0, 8, 0, 10);
            _otherNoneRadio.CheckedChanged += OnAnyOptionChanged;
            panel.Controls.Add(_otherNoneRadio, 0, row++);
            panel.SetColumnSpan(_otherNoneRadio, 2);

            _otherMoveRadio = new RadioButton();
            _otherMoveRadio.Text = "In einen Outlook-Ordner verschieben";
            _otherMoveRadio.AutoSize = true;
            _otherMoveRadio.Margin = new Padding(0, 4, 0, 4);
            _otherMoveRadio.CheckedChanged += OnAnyOptionChanged;
            panel.Controls.Add(_otherMoveRadio, 0, row++);
            panel.SetColumnSpan(_otherMoveRadio, 2);

            Control moveRow = CreateOutlookPickerRow(out _otherMovePathText, out _otherMovePickButton, OnPickOtherMoveFolder);
            moveRow.Margin = new Padding(22, 2, 0, 10);
            panel.Controls.Add(moveRow, 0, row++);
            panel.SetColumnSpan(moveRow, 2);

            _otherPdfRadio = new RadioButton();
            _otherPdfRadio.Text = "Als PDF in einem Ordner ablegen";
            _otherPdfRadio.AutoSize = true;
            _otherPdfRadio.Margin = new Padding(0, 4, 0, 4);
            _otherPdfRadio.CheckedChanged += OnAnyOptionChanged;
            panel.Controls.Add(_otherPdfRadio, 0, row++);
            panel.SetColumnSpan(_otherPdfRadio, 2);

            Control pdfRow = CreateFolderRow(out _otherPdfFolderText, out _otherPdfBrowseButton, "", "Zielordner für sonstige E-Mails (PDF)", OnBrowseOtherPdfFolder);
            panel.Controls.Add(pdfRow, 0, row++);
            panel.SetColumnSpan(pdfRow, 2);

            return WrapInScrollPanel(panel);
        }

        private Panel BuildStep4Finish() {
            var panel = new TableLayoutPanel();
            panel.Dock = DockStyle.Fill;
            panel.ColumnCount = 1;
            panel.RowCount = 3;
            panel.Margin = new Padding(0);
            panel.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            panel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            panel.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            _summaryText = new TextBox();
            _summaryText.Multiline = true;
            _summaryText.ReadOnly = true;
            _summaryText.ScrollBars = ScrollBars.Vertical;
            _summaryText.Dock = DockStyle.Fill;
            _summaryText.BackColor = SystemInformation.HighContrast ? SystemColors.Window : Color.White;
            _summaryText.ForeColor = WindowBranding.Ink;
            _summaryText.Margin = new Padding(0, 4, 0, 12);
            _summaryText.AccessibleName = "Zusammenfassung der Einrichtung";

            var safetyBox = new Panel();
            safetyBox.Dock = DockStyle.Fill;
            safetyBox.AutoSize = true;
            safetyBox.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            safetyBox.Padding = new Padding(12, 10, 12, 10);
            safetyBox.BorderStyle = BorderStyle.FixedSingle;
            safetyBox.BackColor = SystemInformation.HighContrast ? SystemColors.Control : WindowBranding.AccentSoft;

            var safetyStack = new TableLayoutPanel();
            safetyStack.ColumnCount = 1;
            safetyStack.RowCount = 2;
            safetyStack.Dock = DockStyle.Fill;
            safetyStack.AutoSize = true;
            safetyStack.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            safetyStack.Margin = new Padding(0);

            _autoMonitorCheck = new CheckBox();
            _autoMonitorCheck.Text = "Neue E-Mails ab sofort automatisch verarbeiten";
            _autoMonitorCheck.Font = _boldFont;
            _autoMonitorCheck.AutoSize = true;
            _autoMonitorCheck.Checked = false; // Explicitly unchecked by default!
            _autoMonitorCheck.Margin = new Padding(0, 0, 0, 4);
            _autoMonitorCheck.AccessibleName = "Neue E-Mails ab sofort automatisch verarbeiten";

            var safetyHint = new Label();
            safetyHint.Text = "Empfehlung: Erst deaktiviert lassen und das Profil manuell testen. Bei aktivierter Automatik werden neue E-Mails dieses Postfachs ohne weitere Rückfrage lokal geprüft und gemäß Ihren Regeln bearbeitet.";
            safetyHint.AutoSize = true;
            safetyHint.MaximumSize = new Size(690, 0);
            safetyHint.Margin = new Padding(22, 0, 0, 0);
            safetyHint.ForeColor = SystemInformation.HighContrast ? SystemColors.ControlText : WindowBranding.Ink;

            safetyStack.Controls.Add(_autoMonitorCheck, 0, 0);
            safetyStack.Controls.Add(safetyHint, 0, 1);
            safetyBox.Controls.Add(safetyStack);

            panel.Controls.Add(_summaryText, 0, 0);
            panel.Controls.Add(safetyBox, 0, 1);

            return panel;
        }

        private TableLayoutPanel CreateStepContainer() {
            var panel = new TableLayoutPanel();
            panel.ColumnCount = 2;
            panel.Dock = DockStyle.Top;
            panel.AutoSize = true;
            panel.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            panel.Margin = new Padding(0);
            panel.Padding = new Padding(0, 4, 8, 8);
            panel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            return panel;
        }

        private static Panel WrapInScrollPanel(Control inner) {
            var host = new Panel();
            host.Dock = DockStyle.Fill;
            host.AutoScroll = true;
            host.Controls.Add(inner);
            return host;
        }

        private static CheckBox CreateIndentedCheck(string text, bool defaultChecked) {
            var check = new CheckBox();
            check.Text = text;
            check.AutoSize = true;
            check.Checked = defaultChecked;
            check.Margin = new Padding(22, 2, 0, 2);
            return check;
        }

        private static Label CreateHintLabel(string text) {
            var label = new Label();
            label.Text = text;
            label.AutoSize = true;
            label.MaximumSize = new Size(520, 0);
            label.Margin = new Padding(0, 0, 0, 6);
            label.ForeColor = SystemInformation.HighContrast ? SystemColors.GrayText : Color.FromArgb(95, 92, 84);
            return label;
        }

        private Control CreateFolderRow(out TextBox folderText, out Button browseButton, string initialValue, string accessibleName, EventHandler onBrowse) {
            var row = new TableLayoutPanel();
            row.ColumnCount = 2;
            row.RowCount = 1;
            row.Dock = DockStyle.Fill;
            row.AutoSize = true;
            row.Margin = new Padding(22, 2, 0, 4);
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            folderText = new TextBox();
            folderText.Text = initialValue ?? "";
            folderText.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            folderText.Margin = new Padding(0, 2, 6, 2);
            folderText.AccessibleName = accessibleName;

            browseButton = new Button();
            browseButton.Text = "Ordner …";
            browseButton.AutoSize = true;
            browseButton.Margin = new Padding(0);
            browseButton.Click += onBrowse;
            WindowBranding.StyleButton(browseButton, false);

            row.Controls.Add(folderText, 0, 0);
            row.Controls.Add(browseButton, 1, 0);
            return row;
        }

        private Control CreateOutlookPickerRow(out TextBox pathText, out Button pickButton, EventHandler onPick) {
            var row = new TableLayoutPanel();
            row.ColumnCount = 2;
            row.RowCount = 1;
            row.Dock = DockStyle.Fill;
            row.AutoSize = true;
            row.Margin = new Padding(0, 2, 0, 4);
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            pathText = new TextBox();
            pathText.ReadOnly = true;
            pathText.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            pathText.Margin = new Padding(0, 2, 6, 2);
            pathText.AccessibleName = "Gewählter Outlook-Ordner";

            pickButton = new Button();
            pickButton.Text = "Ordner wählen …";
            pickButton.AutoSize = true;
            pickButton.Margin = new Padding(0);
            pickButton.Click += onPick;
            WindowBranding.StyleButton(pickButton, false);

            row.Controls.Add(pathText, 0, 0);
            row.Controls.Add(pickButton, 1, 0);
            return row;
        }

        private void ShowStep(int step) {
            if (step < 0) step = 0;
            if (step >= StepCount) step = StepCount - 1;
            _currentStep = step;

            for (int i = 0; i < StepCount; i++) {
                _stepPanels[i].Visible = (i == step);
                bool hc = SystemInformation.HighContrast;
                if (i == step) {
                    _stepHeaderLabels[i].Font = _headerActiveFont;
                    _stepHeaderLabels[i].ForeColor = hc ? SystemColors.HighlightText : WindowBranding.AccentSoft;
                } else if (i < step) {
                    _stepHeaderLabels[i].Font = _headerFont;
                    _stepHeaderLabels[i].ForeColor = hc ? SystemColors.HighlightText : Color.FromArgb(228, 224, 214);
                } else {
                    _stepHeaderLabels[i].Font = _headerFont;
                    _stepHeaderLabels[i].ForeColor = hc ? SystemColors.GrayText : Color.FromArgb(145, 140, 130);
                }
            }

            switch (step) {
                case 0:
                    _titleLabel.Text = "Postfach auswählen";
                    _subtitleLabel.Text = "Legen Sie fest, für welches Outlook-Postfach dieses Profil gelten soll.";
                    break;
                case 1:
                    _titleLabel.Text = "Gültige E-Rechnungen";
                    _subtitleLabel.Text = "Welche Aktionen sollen bei erfolgreich geprüften E-Rechnungen ausgeführt werden?";
                    break;
                case 2:
                    _titleLabel.Text = "Fehlerhafte E-Rechnungen";
                    _subtitleLabel.Text = "Wie sollen E-Rechnungen mit Prüfungsfehlern markiert oder weitergeleitet werden?";
                    break;
                case 3:
                    _titleLabel.Text = "Sonstige E-Mails";
                    _subtitleLabel.Text = "Was soll mit E-Mails ohne erkannte E-Rechnung geschehen?";
                    break;
                default:
                    _titleLabel.Text = "Fertig!";
                    _subtitleLabel.Text = "Prüfen Sie Ihre Auswahl und entscheiden Sie, ob die automatische Verarbeitung eingeschaltet werden soll.";
                    _summaryText.Text = BuildSummaryText();
                    break;
            }

            _backButton.Enabled = (step > 0);
            _nextButton.Text = (step == StepCount - 1) ? "Fertigstellen" : "Weiter >";
        }

        private void UpdateEnabledStates() {
            if (_initializing) {
                return;
            }
            bool single = _singleMailboxRadio.Checked && _mailboxes.Count > 0;
            _mailboxCombo.Enabled = single;

            bool validSave = _validSaveInvoiceCheck.Checked;
            _validInvoiceFolderText.Enabled = validSave;
            _validInvoiceBrowseButton.Enabled = validSave;
            _validSaveReportPdfCheck.Enabled = validSave;
            _validSaveVizPdfCheck.Enabled = validSave;
            _validSaveXmlCheck.Enabled = validSave;

            bool validMailPdf = _validSaveMailPdfCheck.Checked;
            _validMailFolderText.Enabled = validMailPdf;
            _validMailBrowseButton.Enabled = validMailPdf;

            _validCategoryText.Enabled = _validCategoryCheck.Checked;
            _validMovePathText.Enabled = _validMoveCheck.Checked;
            _validMovePickButton.Enabled = _validMoveCheck.Checked;
            _validForwardAddressText.Enabled = _validForwardDatevCheck.Checked;

            bool invalidSave = _invalidSaveInvoiceCheck.Checked;
            _invalidInvoiceFolderText.Enabled = invalidSave;
            _invalidInvoiceBrowseButton.Enabled = invalidSave;
            _invalidCategoryText.Enabled = _invalidCategoryCheck.Checked;
            _invalidMovePathText.Enabled = _invalidMoveCheck.Checked;
            _invalidMovePickButton.Enabled = _invalidMoveCheck.Checked;
            _invalidNotifyAddressText.Enabled = _invalidNotifyCheck.Checked;
            _invalidNotifyReportsCheck.Enabled = _invalidNotifyCheck.Checked;

            bool otherMove = _otherMoveRadio.Checked;
            _otherMovePathText.Enabled = otherMove;
            _otherMovePickButton.Enabled = otherMove;

            bool otherPdf = _otherPdfRadio.Checked;
            _otherPdfFolderText.Enabled = otherPdf;
            _otherPdfBrowseButton.Enabled = otherPdf;
        }

        private bool ValidateCurrentStep() {
            switch (_currentStep) {
                case 0:
                    if (String.IsNullOrWhiteSpace(_profileNameText.Text)) {
                        MessageBox.Show(this, "Bitte geben Sie einen Profilnamen an.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        _profileNameText.Focus();
                        return false;
                    }
                    return true;
                case 1:
                    if (_validSaveInvoiceCheck.Checked && String.IsNullOrWhiteSpace(_validInvoiceFolderText.Text)) {
                        MessageBox.Show(this, "Bitte wählen Sie einen Zielordner für gültige E-Rechnungen.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return false;
                    }
                    if (_validSaveMailPdfCheck.Checked && String.IsNullOrWhiteSpace(_validMailFolderText.Text)) {
                        MessageBox.Show(this, "Bitte wählen Sie einen Zielordner für die E-Mail-PDF-Ablage.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return false;
                    }
                    if (_validCategoryCheck.Checked && String.IsNullOrWhiteSpace(_validCategoryText.Text)) {
                        MessageBox.Show(this, "Bitte geben Sie eine Outlook-Kategorie für gültige Rechnungen an.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return false;
                    }
                    if (_validMoveCheck.Checked && String.IsNullOrWhiteSpace(_validMoveEntryId)) {
                        MessageBox.Show(this, "Bitte wählen Sie einen Outlook-Zielordner oder deaktivieren Sie das Verschieben.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return false;
                    }
                    if (_validForwardDatevCheck.Checked && String.IsNullOrWhiteSpace(_validForwardAddressText.Text)) {
                        MessageBox.Show(this, "Bitte geben Sie eine DATEV-E-Mail-Adresse an.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return false;
                    }
                    return true;
                case 2:
                    if (_invalidSaveInvoiceCheck.Checked && String.IsNullOrWhiteSpace(_invalidInvoiceFolderText.Text)) {
                        MessageBox.Show(this, "Bitte wählen Sie einen separaten Zielordner für fehlerhafte E-Rechnungen.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return false;
                    }
                    if (_invalidCategoryCheck.Checked && String.IsNullOrWhiteSpace(_invalidCategoryText.Text)) {
                        MessageBox.Show(this, "Bitte geben Sie eine Outlook-Kategorie für fehlerhafte Rechnungen an.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return false;
                    }
                    if (_invalidMoveCheck.Checked && String.IsNullOrWhiteSpace(_invalidMoveEntryId)) {
                        MessageBox.Show(this, "Bitte wählen Sie einen Outlook-Zielordner oder deaktivieren Sie das Verschieben.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return false;
                    }
                    if (_invalidNotifyCheck.Checked && String.IsNullOrWhiteSpace(_invalidNotifyAddressText.Text)) {
                        MessageBox.Show(this, "Bitte geben Sie eine Empfängeradresse für die Benachrichtigung an.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return false;
                    }
                    return true;
                case 3:
                    if (_otherMoveRadio.Checked && String.IsNullOrWhiteSpace(_otherMoveEntryId)) {
                        MessageBox.Show(this, "Bitte wählen Sie einen Outlook-Zielordner oder wählen Sie eine andere Aktion.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return false;
                    }
                    if (_otherPdfRadio.Checked && String.IsNullOrWhiteSpace(_otherPdfFolderText.Text)) {
                        MessageBox.Show(this, "Bitte wählen Sie einen Zielordner für sonstige E-Mails (PDF).", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return false;
                    }
                    return true;
                default:
                    return true;
            }
        }

        private MailboxProfile BuildProfile() {
            var profile = new MailboxProfile();
            profile.Id = Guid.NewGuid().ToString("N");
            profile.Name = _profileNameText.Text.Trim();
            profile.RecipientAddressFilter = _recipientFilterText.Text.Trim();
            profile.AutomaticMonitoring = _autoMonitorCheck.Checked;

            if (_allMailboxesRadio.Checked || _mailboxes.Count == 0) {
                profile.AllMailboxes = true;
            } else {
                OutlookMailboxInfo selected = _mailboxCombo.SelectedItem as OutlookMailboxInfo;
                if (selected != null) {
                    profile.StoreId = selected.StoreId ?? "";
                    profile.AccountSmtp = selected.SmtpAddress ?? "";
                }
            }

            // Valid actions
            profile.ValidActions.SaveInvoice.Enabled = _validSaveInvoiceCheck.Checked;
            profile.ValidActions.SaveInvoice.FolderPath = _validInvoiceFolderText.Text.Trim();
            profile.ValidActions.SaveInvoice.FileNamePattern = StorageTemplate.DefaultFileNamePattern;
            profile.ValidActions.SaveInvoice.SaveValidationReportPdf = _validSaveReportPdfCheck.Checked;
            profile.ValidActions.SaveInvoice.SaveDataVisualizationPdf = _validSaveVizPdfCheck.Checked;
            profile.ValidActions.SaveInvoice.SaveEmbeddedZugferdXml = _validSaveXmlCheck.Checked;

            profile.ValidActions.SaveMail.Enabled = _validSaveMailPdfCheck.Checked;
            profile.ValidActions.SaveMail.FolderPath = _validMailFolderText.Text.Trim();
            profile.ValidActions.SaveMail.SaveAsPdf = _validSaveMailPdfCheck.Checked;

            profile.ValidActions.AssignCategory = _validCategoryCheck.Checked;
            profile.ValidActions.CategoryName = _validCategoryText.Text.Trim();
            profile.ValidActions.MoveToOutlookFolder = _validMoveCheck.Checked;
            profile.ValidActions.MoveTargetFolderPath = _validMovePathText.Text.Trim();
            profile.ValidActions.MoveTargetEntryId = _validMoveEntryId;
            profile.ValidActions.MoveTargetStoreId = _validMoveStoreId;
            profile.ValidActions.WriteResultToMail = _validWriteResultCheck.Checked;
            profile.ValidActions.ForwardMail = _validForwardDatevCheck.Checked;
            profile.ValidActions.ForwardToDatev = _validForwardDatevCheck.Checked &&
                String.Equals(_validForwardAddressText.Text.Trim(), _defaultDatevAddress.Trim(), StringComparison.OrdinalIgnoreCase) &&
                !String.IsNullOrEmpty(_defaultDatevAddress.Trim());
            profile.ValidActions.ForwardAddress = _validForwardAddressText.Text.Trim();

            // Invalid actions
            profile.InvalidActions.SaveInvoice.Enabled = _invalidSaveInvoiceCheck.Checked;
            profile.InvalidActions.SaveInvoice.FolderPath = _invalidInvoiceFolderText.Text.Trim();
            profile.InvalidActions.SaveInvoice.FileNamePattern = StorageTemplate.DefaultFileNamePattern;
            profile.InvalidActions.AssignCategory = _invalidCategoryCheck.Checked;
            profile.InvalidActions.CategoryName = _invalidCategoryText.Text.Trim();
            profile.InvalidActions.MoveToOutlookFolder = _invalidMoveCheck.Checked;
            profile.InvalidActions.MoveTargetFolderPath = _invalidMovePathText.Text.Trim();
            profile.InvalidActions.MoveTargetEntryId = _invalidMoveEntryId;
            profile.InvalidActions.MoveTargetStoreId = _invalidMoveStoreId;
            profile.InvalidActions.WriteResultToMail = _invalidWriteResultCheck.Checked;
            profile.InvalidActions.WriteResultWithDetails = _invalidWriteResultCheck.Checked;
            profile.InvalidActions.SendNotification = _invalidNotifyCheck.Checked;
            profile.InvalidActions.NotificationAddress = _invalidNotifyAddressText.Text.Trim();
            profile.InvalidActions.NotificationWithReports = _invalidNotifyReportsCheck.Checked;

            // Other (non-invoice) actions
            if (_otherMoveRadio.Checked) {
                profile.NoInvoiceActions.MoveToOutlookFolder = true;
                profile.NoInvoiceActions.MoveTargetFolderPath = _otherMovePathText.Text.Trim();
                profile.NoInvoiceActions.MoveTargetEntryId = _otherMoveEntryId;
                profile.NoInvoiceActions.MoveTargetStoreId = _otherMoveStoreId;
            } else if (_otherPdfRadio.Checked) {
                profile.NoInvoiceActions.SaveMail.Enabled = true;
                profile.NoInvoiceActions.SaveMail.SaveAsPdf = true;
                profile.NoInvoiceActions.SaveMail.FolderPath = _otherPdfFolderText.Text.Trim();
            }

            profile.EnsureDefaults();
            return profile;
        }

        private string BuildSummaryText() {
            var lines = new List<string>();
            lines.Add("Postfach-Profil: " + _profileNameText.Text.Trim());
            if (_allMailboxesRadio.Checked || _mailboxes.Count == 0) {
                lines.Add("Geltungsbereich: Posteingänge aller Postfächer");
            } else {
                lines.Add("Geltungsbereich: " + (_mailboxCombo.SelectedItem != null ? _mailboxCombo.SelectedItem.ToString() : ""));
            }
            if (!String.IsNullOrWhiteSpace(_recipientFilterText.Text)) {
                lines.Add("Empfängerfilter: " + _recipientFilterText.Text.Trim());
            }

            lines.Add("");
            lines.Add("Gültige E-Rechnungen:");
            AddBulletIf(lines, _validSaveInvoiceCheck.Checked, "Rechnung ablegen in " + _validInvoiceFolderText.Text.Trim());
            if (_validSaveInvoiceCheck.Checked) {
                AddBulletIf(lines, _validSaveReportPdfCheck.Checked, "  inkl. Prüfbericht (PDF)");
                AddBulletIf(lines, _validSaveVizPdfCheck.Checked, "  inkl. Datenvisualisierung (PDF)");
                AddBulletIf(lines, _validSaveXmlCheck.Checked, "  inkl. eingebettetem ZUGFeRD-XML");
            }
            AddBulletIf(lines, _validSaveMailPdfCheck.Checked, "E-Mail als PDF ablegen in " + _validMailFolderText.Text.Trim());
            AddBulletIf(lines, _validCategoryCheck.Checked, "Kategorie: " + _validCategoryText.Text.Trim());
            AddBulletIf(lines, _validMoveCheck.Checked, "Verschieben nach: " + _validMovePathText.Text.Trim());
            AddBulletIf(lines, _validWriteResultCheck.Checked, "Prüfvermerk in E-Mail schreiben");
            AddBulletIf(lines, _validForwardDatevCheck.Checked, "Weiterleiten an: " + _validForwardAddressText.Text.Trim());
            if (!_validSaveInvoiceCheck.Checked && !_validSaveMailPdfCheck.Checked && !_validCategoryCheck.Checked &&
                !_validMoveCheck.Checked && !_validWriteResultCheck.Checked && !_validForwardDatevCheck.Checked) {
                lines.Add("  • Keine automatischen Aktionen ausgewählt");
            }

            lines.Add("");
            lines.Add("Fehlerhafte E-Rechnungen:");
            AddBulletIf(lines, _invalidSaveInvoiceCheck.Checked, "Separat ablegen in " + _invalidInvoiceFolderText.Text.Trim());
            AddBulletIf(lines, _invalidCategoryCheck.Checked, "Kategorie: " + _invalidCategoryText.Text.Trim());
            AddBulletIf(lines, _invalidMoveCheck.Checked, "Verschieben nach: " + _invalidMovePathText.Text.Trim());
            AddBulletIf(lines, _invalidWriteResultCheck.Checked, "Prüfvermerk mit Fehlerhinweis schreiben");
            AddBulletIf(lines, _invalidNotifyCheck.Checked, "Benachrichtigung an: " + _invalidNotifyAddressText.Text.Trim() +
                (_invalidNotifyReportsCheck.Checked ? " (mit Prüfberichten)" : ""));
            if (!_invalidSaveInvoiceCheck.Checked && !_invalidCategoryCheck.Checked && !_invalidMoveCheck.Checked &&
                !_invalidWriteResultCheck.Checked && !_invalidNotifyCheck.Checked) {
                lines.Add("  • Keine automatischen Aktionen ausgewählt");
            }

            lines.Add("");
            lines.Add("Sonstige E-Mails:");
            if (_otherMoveRadio.Checked) {
                lines.Add("  • In Outlook-Ordner verschieben: " + _otherMovePathText.Text.Trim());
            } else if (_otherPdfRadio.Checked) {
                lines.Add("  • Als PDF ablegen in: " + _otherPdfFolderText.Text.Trim());
            } else {
                lines.Add("  • Nichts tun");
            }

            return String.Join(Environment.NewLine, lines.ToArray());
        }

        private static void AddBulletIf(List<string> lines, bool condition, string text) {
            if (condition) {
                lines.Add("  • " + text);
            }
        }

        private string SuggestProfileName() {
            if (_allMailboxesRadio != null && _allMailboxesRadio.Checked) {
                return "Alle Postfächer";
            }
            if (_mailboxCombo != null && _mailboxCombo.SelectedItem is OutlookMailboxInfo) {
                var info = (OutlookMailboxInfo)_mailboxCombo.SelectedItem;
                if (!String.IsNullOrWhiteSpace(info.DisplayName)) {
                    return info.DisplayName;
                }
                if (!String.IsNullOrWhiteSpace(info.SmtpAddress)) {
                    return info.SmtpAddress;
                }
            }
            return "Alle Postfächer";
        }

        private void BrowseLocalFolder(TextBox target, string description) {
            using (var dialog = new FolderBrowserDialog()) {
                dialog.Description = description;
                dialog.ShowNewFolderButton = true;
                if (!String.IsNullOrWhiteSpace(target.Text)) {
                    dialog.SelectedPath = target.Text.Trim();
                }
                if (dialog.ShowDialog(this) == DialogResult.OK && !String.IsNullOrWhiteSpace(dialog.SelectedPath)) {
                    target.Text = dialog.SelectedPath;
                }
            }
        }

        private void PickOutlookFolderInto(TextBox pathText, out string entryId, out string storeId, string existingEntry, string existingStore) {
            entryId = existingEntry ?? "";
            storeId = existingStore ?? "";
            if (_pickFolder == null) {
                MessageBox.Show(
                    this,
                    "Die Auswahl von Outlook-Ordnern steht nur direkt innerhalb von Outlook zur Verfügung.",
                    Text,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return;
            }
            FolderPickResult picked = _pickFolder();
            if (picked == null || picked.Cancelled || String.IsNullOrWhiteSpace(picked.EntryId)) {
                return;
            }
            pathText.Text = picked.FolderPath ?? "";
            entryId = picked.EntryId;
            storeId = picked.StoreId ?? "";
        }

        private void OnStep0SelectionChanged(object sender, EventArgs e) {
            if (_initializing) {
                return;
            }
            UpdateEnabledStates();
            if (!_profileNameTouched && _profileNameText != null) {
                _profileNameText.Text = SuggestProfileName();
                _profileNameTouched = false;
            }
        }

        private void OnMailboxComboChanged(object sender, EventArgs e) {
            if (_initializing) {
                return;
            }
            if (!_profileNameTouched && _profileNameText != null) {
                _profileNameText.Text = SuggestProfileName();
                _profileNameTouched = false;
            }
        }

        private void OnProfileNameChanged(object sender, EventArgs e) {
            if (_initializing) {
                return;
            }
            if (_profileNameText.Focused) {
                _profileNameTouched = true;
            }
        }

        private void OnAnyOptionChanged(object sender, EventArgs e) {
            if (_initializing) {
                return;
            }
            UpdateEnabledStates();
        }

        private void OnBrowseValidInvoiceFolder(object sender, EventArgs e) {
            BrowseLocalFolder(_validInvoiceFolderText, "Zielordner für gültige E-Rechnungen wählen");
        }

        private void OnBrowseValidMailFolder(object sender, EventArgs e) {
            BrowseLocalFolder(_validMailFolderText, "Zielordner für E-Mail-PDFs wählen");
        }

        private void OnBrowseInvalidInvoiceFolder(object sender, EventArgs e) {
            BrowseLocalFolder(_invalidInvoiceFolderText, "Separaten Ordner für fehlerhafte E-Rechnungen wählen");
        }

        private void OnBrowseOtherPdfFolder(object sender, EventArgs e) {
            BrowseLocalFolder(_otherPdfFolderText, "Zielordner für sonstige E-Mails (PDF) wählen");
        }

        private void OnPickValidMoveFolder(object sender, EventArgs e) {
            string entryId;
            string storeId;
            PickOutlookFolderInto(_validMovePathText, out entryId, out storeId, _validMoveEntryId, _validMoveStoreId);
            _validMoveEntryId = entryId;
            _validMoveStoreId = storeId;
        }

        private void OnPickInvalidMoveFolder(object sender, EventArgs e) {
            string entryId;
            string storeId;
            PickOutlookFolderInto(_invalidMovePathText, out entryId, out storeId, _invalidMoveEntryId, _invalidMoveStoreId);
            _invalidMoveEntryId = entryId;
            _invalidMoveStoreId = storeId;
        }

        private void OnPickOtherMoveFolder(object sender, EventArgs e) {
            string entryId;
            string storeId;
            PickOutlookFolderInto(_otherMovePathText, out entryId, out storeId, _otherMoveEntryId, _otherMoveStoreId);
            _otherMoveEntryId = entryId;
            _otherMoveStoreId = storeId;
        }

        private void OnBackClick(object sender, EventArgs e) {
            if (_currentStep > 0) {
                ShowStep(_currentStep - 1);
            }
        }

        private void OnNextClick(object sender, EventArgs e) {
            if (!ValidateCurrentStep()) {
                return;
            }
            if (_currentStep < StepCount - 1) {
                ShowStep(_currentStep + 1);
                return;
            }
            CreatedProfile = BuildProfile();
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
