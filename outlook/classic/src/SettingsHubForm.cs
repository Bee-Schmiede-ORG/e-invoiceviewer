using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Text;
using System.Windows.Forms;

namespace EInvoiceViewer.OutlookClassic {
    /// <summary>
    /// Result returned by an optional Outlook folder picker delegate.
    /// </summary>
    internal sealed class FolderPickResult {
        public string FolderPath { get; set; }
        public string EntryId { get; set; }
        public string StoreId { get; set; }
        public bool Cancelled { get; set; }

        public FolderPickResult() {
            FolderPath = "";
            EntryId = "";
            StoreId = "";
        }

        public FolderPickResult(string folderPath, string entryId, string storeId) {
            FolderPath = folderPath ?? "";
            EntryId = entryId ?? "";
            StoreId = storeId ?? "";
            Cancelled = String.IsNullOrEmpty(EntryId);
        }
    }

    /// <summary>
    /// BEE-SCHMIEDE Settings Hub for Belegvisier: overview, mailbox profiles,
    /// validation criteria, default storage, processing log, and local help.
    /// </summary>
    internal sealed class SettingsHubForm : Form {
        private const int PageOverview = 0;
        private const int PageMailboxes = 1;
        private const int PageGeneral = 2;
        private const int PageLog = 3;
        private const int PageHelp = 4;
        private const int PageCount = 5;

        private readonly Func<IList<OutlookMailboxInfo>> _listMailboxes;
        private readonly Func<FolderPickResult> _pickFolder;
        private readonly Func<MailActionResult> _createSampleMails;

        private readonly Button[] _navButtons;
        private readonly Panel[] _pages;
        private readonly Label _pageTitleLabel;
        private readonly Label _pageSubtitleLabel;
        private readonly Label _dirtyBadgeLabel;
        private readonly Label _statusLabel;
        private readonly Button _saveButton;
        private readonly Button _closeButton;

        // Overview controls
        private Panel _welcomeBanner;
        private Label _monitoringCardValue;
        private Label _monitoringCardDetail;
        private Label _mailboxCardValue;
        private Label _mailboxCardDetail;
        private Label _criteriaCardValue;
        private Label _criteriaCardDetail;

        // Mailboxes controls
        private DataGridView _mailboxGrid;
        private Button _editMailboxButton;
        private Button _removeMailboxButton;

        // General controls
        private TextBox _datevAddressText;
        private CheckBox _expertModeCheck;
        private ComboBox _outgoingCheckModeCombo;
        private CheckBox _warningsAsErrorsCheck;
        private CheckBox _basicAsErrorsCheck;
        private CheckBox _unsupportedAsErrorsCheck;
        private TextBox _ignoredRulesText;
        private TextBox _defaultFolderText;
        private PlaceholderEditorControl _defaultPlaceholders;
        private CheckBox _defaultSaveReportCheck;
        private CheckBox _defaultSaveVizCheck;
        private CheckBox _defaultSaveXmlCheck;

        // Log controls
        private DataGridView _logGrid;
        private Label _logCountLabel;

        private Font _brandFont;
        private Font _navFont;
        private Font _navActiveFont;
        private Font _titleFont;
        private Font _cardValueFont;
        private Font _sectionFont;

        private bool _dirty;
        private bool _loadingControls;
        private bool _savedOnce;
        private int _currentPage;

        internal WorkflowSettings Settings { get; private set; }
        internal bool Changed { get; private set; }

        internal SettingsHubForm(
            WorkflowSettings settings,
            Func<IList<OutlookMailboxInfo>> listMailboxes,
            Func<FolderPickResult> pickFolder)
            : this(settings, listMailboxes, pickFolder, PageOverview, null) {
        }

        internal SettingsHubForm(
            WorkflowSettings settings,
            Func<IList<OutlookMailboxInfo>> listMailboxes,
            Func<FolderPickResult> pickFolder,
            int initialPage,
            Func<MailActionResult> createSampleMails) {
            Settings = settings != null ? settings.Clone() : new WorkflowSettings();
            Settings.EnsureDefaults();
            _listMailboxes = listMailboxes;
            _pickFolder = pickFolder;
            _createSampleMails = createSampleMails;
            _currentPage = (initialPage >= 0 && initialPage < PageCount) ? initialPage : PageOverview;

            _navButtons = new Button[PageCount];
            _pages = new Panel[PageCount];

            SuspendLayout();
            Text = ProductInfo.Title + " – Einstellungen & Workflow";
            StartPosition = FormStartPosition.CenterParent;
            MinimumSize = new Size(880, 620);
            Size = new Size(1040, 720);
            KeyPreview = true;
            WindowBranding.Apply(this);

            _brandFont = new Font(Font.FontFamily, Math.Max(8F, Font.Size - 1F), FontStyle.Bold);
            _navFont = new Font(Font.FontFamily, Font.Size, FontStyle.Regular);
            _navActiveFont = new Font(Font.FontFamily, Font.Size, FontStyle.Bold);
            _titleFont = new Font(Font.FontFamily, Font.Size + 5F, FontStyle.Bold);
            _cardValueFont = new Font(Font.FontFamily, Font.Size + 4F, FontStyle.Bold);
            _sectionFont = new Font(Font.FontFamily, Font.Size + 1F, FontStyle.Bold);

            var root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 2;
            root.RowCount = 1;
            root.Margin = new Padding(0);
            root.Padding = new Padding(0);
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 206F));
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            Panel sidebar = BuildSidebar();

            var rightShell = new TableLayoutPanel();
            rightShell.Dock = DockStyle.Fill;
            rightShell.ColumnCount = 1;
            rightShell.RowCount = 3;
            rightShell.Margin = new Padding(0);
            rightShell.Padding = new Padding(0);
            rightShell.BackColor = WindowBranding.Surface;
            rightShell.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            rightShell.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            rightShell.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            // Header
            var headerPanel = new TableLayoutPanel();
            headerPanel.Dock = DockStyle.Fill;
            headerPanel.AutoSize = true;
            headerPanel.ColumnCount = 2;
            headerPanel.RowCount = 2;
            headerPanel.Padding = new Padding(24, 18, 24, 10);
            headerPanel.Margin = new Padding(0);
            headerPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            headerPanel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            _pageTitleLabel = new Label();
            _pageTitleLabel.Font = _titleFont;
            _pageTitleLabel.AutoSize = true;
            _pageTitleLabel.Margin = new Padding(0, 0, 8, 2);

            _dirtyBadgeLabel = new Label();
            _dirtyBadgeLabel.Text = "Ungespeicherte Änderungen";
            _dirtyBadgeLabel.AutoSize = true;
            _dirtyBadgeLabel.Visible = false;
            _dirtyBadgeLabel.Anchor = AnchorStyles.Right | AnchorStyles.Top;
            _dirtyBadgeLabel.Padding = new Padding(8, 3, 8, 3);
            _dirtyBadgeLabel.Margin = new Padding(0, 4, 0, 0);
            if (!SystemInformation.HighContrast) {
                _dirtyBadgeLabel.BackColor = WindowBranding.AccentSoft;
                _dirtyBadgeLabel.ForeColor = WindowBranding.Ink;
            } else {
                _dirtyBadgeLabel.BorderStyle = BorderStyle.FixedSingle;
            }

            _pageSubtitleLabel = new Label();
            _pageSubtitleLabel.AutoSize = true;
            _pageSubtitleLabel.MaximumSize = new Size(760, 0);
            _pageSubtitleLabel.Margin = new Padding(0);
            _pageSubtitleLabel.ForeColor = SystemInformation.HighContrast ? SystemColors.WindowText : Color.FromArgb(84, 80, 72);

            headerPanel.Controls.Add(_pageTitleLabel, 0, 0);
            headerPanel.Controls.Add(_dirtyBadgeLabel, 1, 0);
            headerPanel.Controls.Add(_pageSubtitleLabel, 0, 1);
            headerPanel.SetColumnSpan(_pageSubtitleLabel, 2);

            // Page host
            var pageHost = new Panel();
            pageHost.Dock = DockStyle.Fill;
            pageHost.Padding = new Padding(24, 4, 24, 12);

            _pages[PageOverview] = BuildOverviewPage();
            _pages[PageMailboxes] = BuildMailboxesPage();
            _pages[PageGeneral] = BuildGeneralPage();
            _pages[PageLog] = BuildLogPage();
            _pages[PageHelp] = BuildHelpPage();

            for (int i = 0; i < PageCount; i++) {
                _pages[i].Dock = DockStyle.Fill;
                _pages[i].Visible = false;
                pageHost.Controls.Add(_pages[i]);
            }

            // Footer
            var footer = new Panel();
            footer.Dock = DockStyle.Fill;
            footer.AutoSize = true;
            footer.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            footer.Padding = new Padding(24, 10, 24, 14);
            footer.BackColor = SystemInformation.HighContrast ? SystemColors.Control : Color.FromArgb(244, 239, 228);

            var footerLine = new Panel();
            footerLine.Dock = DockStyle.Top;
            footerLine.Height = 1;
            footerLine.BackColor = WindowBranding.Line;

            var footerLayout = new TableLayoutPanel();
            footerLayout.Dock = DockStyle.Fill;
            footerLayout.AutoSize = true;
            footerLayout.ColumnCount = 3;
            footerLayout.RowCount = 1;
            footerLayout.Padding = new Padding(0, 8, 0, 0);
            footerLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            footerLayout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            footerLayout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            _statusLabel = new Label();
            _statusLabel.Text = "Bereit – Einstellungen werden ausschließlich lokal gespeichert.";
            _statusLabel.AutoSize = true;
            _statusLabel.Anchor = AnchorStyles.Left;
            _statusLabel.Margin = new Padding(0, 0, 12, 0);
            _statusLabel.ForeColor = SystemInformation.HighContrast ? SystemColors.ControlText : Color.FromArgb(80, 76, 68);

            _saveButton = new Button();
            _saveButton.Text = "Einstellungen speichern";
            _saveButton.AutoSize = true;
            _saveButton.MinimumSize = new Size(165, 31);
            _saveButton.Margin = new Padding(0, 0, 8, 0);
            _saveButton.Click += OnSaveClick;
            WindowBranding.StyleButton(_saveButton, true);

            _closeButton = new Button();
            _closeButton.Text = "Schließen";
            _closeButton.AutoSize = true;
            _closeButton.MinimumSize = new Size(96, 31);
            _closeButton.Margin = new Padding(0);
            _closeButton.Click += OnCloseClick;
            WindowBranding.StyleButton(_closeButton, false);

            footerLayout.Controls.Add(_statusLabel, 0, 0);
            footerLayout.Controls.Add(_saveButton, 1, 0);
            footerLayout.Controls.Add(_closeButton, 2, 0);
            footer.Controls.Add(footerLayout);
            footer.Controls.Add(footerLine);

            rightShell.Controls.Add(headerPanel, 0, 0);
            rightShell.Controls.Add(pageHost, 0, 1);
            rightShell.Controls.Add(footer, 0, 2);

            root.Controls.Add(sidebar, 0, 0);
            root.Controls.Add(rightShell, 1, 0);
            Controls.Add(root);

            CancelButton = _closeButton;
            FormClosing += OnHubFormClosing;

            PopulateGeneralControls();
            RefreshMailboxGrid();
            RefreshOverviewCards();
            ShowPage(_currentPage);

            ResumeLayout(false);
            PerformLayout();
        }

        internal static bool ShowHub(
            IWin32Window owner,
            WorkflowSettings settings,
            Func<IList<OutlookMailboxInfo>> listMailboxes,
            Func<FolderPickResult> pickFolder) {
            return ShowHub(owner, settings, listMailboxes, pickFolder, PageOverview, null);
        }

        internal static bool ShowHub(
            IWin32Window owner,
            WorkflowSettings settings,
            Func<IList<OutlookMailboxInfo>> listMailboxes,
            Func<FolderPickResult> pickFolder,
            int initialPage,
            Func<MailActionResult> createSampleMails) {
            using (var form = new SettingsHubForm(settings, listMailboxes, pickFolder, initialPage, createSampleMails)) {
                form.ShowDialog(owner);
                return form.Changed;
            }
        }

        protected override void Dispose(bool disposing) {
            if (disposing) {
                if (_brandFont != null) _brandFont.Dispose();
                if (_navFont != null) _navFont.Dispose();
                if (_navActiveFont != null) _navActiveFont.Dispose();
                if (_titleFont != null) _titleFont.Dispose();
                if (_cardValueFont != null) _cardValueFont.Dispose();
                if (_sectionFont != null) _sectionFont.Dispose();
            }
            base.Dispose(disposing);
        }

        private Panel BuildSidebar() {
            bool hc = SystemInformation.HighContrast;
            var sidebar = new Panel();
            sidebar.Dock = DockStyle.Fill;
            sidebar.BackColor = hc ? SystemColors.ControlDarkDark : WindowBranding.Dark;
            sidebar.Padding = new Padding(0, 18, 0, 14);

            var brandPanel = new Panel();
            brandPanel.Dock = DockStyle.Top;
            brandPanel.Height = 64;
            brandPanel.Padding = new Padding(18, 4, 14, 10);

            var publisherLabel = new Label();
            publisherLabel.Text = ProductInfo.Publisher;
            publisherLabel.Font = _brandFont;
            publisherLabel.AutoSize = true;
            publisherLabel.Location = new Point(18, 2);
            publisherLabel.ForeColor = hc ? SystemColors.HighlightText : WindowBranding.AccentSoft;

            var productLabel = new Label();
            productLabel.Text = ProductInfo.Title;
            productLabel.Font = _sectionFont;
            productLabel.AutoSize = true;
            productLabel.Location = new Point(18, 22);
            productLabel.ForeColor = hc ? SystemColors.HighlightText : Color.White;

            brandPanel.Controls.Add(publisherLabel);
            brandPanel.Controls.Add(productLabel);

            var navHost = new Panel();
            navHost.Dock = DockStyle.Top;
            navHost.AutoSize = true;
            navHost.AutoSizeMode = AutoSizeMode.GrowAndShrink;

            string[] titles = new string[] {
                "Übersicht",
                "Postfächer",
                "Allgemein",
                "Protokoll",
                "Hilfe"
            };

            for (int i = titles.Length - 1; i >= 0; i--) {
                var button = new Button();
                button.Text = "   " + titles[i];
                button.Tag = i;
                button.Dock = DockStyle.Top;
                button.Height = 42;
                button.TextAlign = ContentAlignment.MiddleLeft;
                button.FlatStyle = FlatStyle.Flat;
                button.FlatAppearance.BorderSize = 0;
                button.UseVisualStyleBackColor = false;
                button.TabIndex = i;
                button.AccessibleName = titles[i];
                button.Click += OnNavButtonClick;
                _navButtons[i] = button;
                navHost.Controls.Add(button);
            }

            var footerPanel = new Panel();
            footerPanel.Dock = DockStyle.Bottom;
            footerPanel.Height = 44;
            footerPanel.Padding = new Padding(18, 4, 12, 4);

            var versionLabel = new Label();
            versionLabel.Text = "Version " + ProductInfo.Version + "\r\nLokal & ohne Telemetrie";
            versionLabel.AutoSize = true;
            versionLabel.ForeColor = hc ? SystemColors.HighlightText : Color.FromArgb(165, 160, 150);
            footerPanel.Controls.Add(versionLabel);

            sidebar.Controls.Add(navHost);
            sidebar.Controls.Add(brandPanel);
            sidebar.Controls.Add(footerPanel);
            return sidebar;
        }

        private Panel BuildOverviewPage() {
            var page = new Panel();
            page.AutoScroll = true;

            var stack = new TableLayoutPanel();
            stack.ColumnCount = 1;
            stack.Dock = DockStyle.Top;
            stack.AutoSize = true;
            stack.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            stack.Margin = new Padding(0);

            // Cards row
            var cards = new TableLayoutPanel();
            cards.ColumnCount = 3;
            cards.RowCount = 1;
            cards.Dock = DockStyle.Top;
            cards.AutoSize = true;
            cards.Margin = new Padding(0, 4, 0, 16);
            cards.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 33.33F));
            cards.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 33.33F));
            cards.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 33.34F));

            cards.Controls.Add(CreateCard("Überwachung", out _monitoringCardValue, out _monitoringCardDetail, new Padding(0, 0, 10, 0)), 0, 0);
            cards.Controls.Add(CreateCard("Postfächer", out _mailboxCardValue, out _mailboxCardDetail, new Padding(5, 0, 5, 0)), 1, 0);
            cards.Controls.Add(CreateCard("Prüfkriterien", out _criteriaCardValue, out _criteriaCardDetail, new Padding(10, 0, 0, 0)), 2, 0);

            // Quick actions
            var actionsBox = new Panel();
            actionsBox.Dock = DockStyle.Top;
            actionsBox.AutoSize = true;
            actionsBox.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            actionsBox.Padding = new Padding(16, 14, 16, 14);
            actionsBox.Margin = new Padding(0, 0, 0, 16);
            actionsBox.BorderStyle = BorderStyle.FixedSingle;
            actionsBox.BackColor = SystemInformation.HighContrast ? SystemColors.Window : Color.White;

            var actionsLayout = new TableLayoutPanel();
            actionsLayout.ColumnCount = 1;
            actionsLayout.RowCount = 2;
            actionsLayout.Dock = DockStyle.Fill;
            actionsLayout.AutoSize = true;

            var actionsTitle = new Label();
            actionsTitle.Text = "Schnellaktionen";
            actionsTitle.Font = _sectionFont;
            actionsTitle.AutoSize = true;
            actionsTitle.Margin = new Padding(0, 0, 0, 10);

            var buttonRow = new FlowLayoutPanel();
            buttonRow.AutoSize = true;
            buttonRow.WrapContents = true;
            buttonRow.Margin = new Padding(0);

            var wizardBtn = new Button();
            wizardBtn.Text = "Assistent starten";
            wizardBtn.AutoSize = true;
            wizardBtn.MinimumSize = new Size(140, 32);
            wizardBtn.Margin = new Padding(0, 0, 10, 6);
            wizardBtn.Click += OnLaunchWizardClick;
            WindowBranding.StyleButton(wizardBtn, true);

            var logBtn = new Button();
            logBtn.Text = "Protokoll anzeigen";
            logBtn.AutoSize = true;
            logBtn.MinimumSize = new Size(140, 32);
            logBtn.Margin = new Padding(0, 0, 10, 6);
            logBtn.Click += OnShowLogClick;
            WindowBranding.StyleButton(logBtn, false);

            var saveBtn = new Button();
            saveBtn.Text = "Einstellungen speichern";
            saveBtn.AutoSize = true;
            saveBtn.MinimumSize = new Size(160, 32);
            saveBtn.Margin = new Padding(0, 0, 0, 6);
            saveBtn.Click += OnSaveClick;
            WindowBranding.StyleButton(saveBtn, false);

            buttonRow.Controls.Add(wizardBtn);
            buttonRow.Controls.Add(logBtn);
            buttonRow.Controls.Add(saveBtn);

            actionsLayout.Controls.Add(actionsTitle, 0, 0);
            actionsLayout.Controls.Add(buttonRow, 0, 1);
            actionsBox.Controls.Add(actionsLayout);

            // Safety hint banner
            var safetyBanner = new Panel();
            safetyBanner.Dock = DockStyle.Top;
            safetyBanner.AutoSize = true;
            safetyBanner.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            safetyBanner.Padding = new Padding(16, 12, 16, 12);
            safetyBanner.BorderStyle = BorderStyle.FixedSingle;
            safetyBanner.BackColor = SystemInformation.HighContrast ? SystemColors.Control : WindowBranding.AccentSoft;

            var safetyText = new Label();
            safetyText.Text = "Sicherheitsprinzip: Neue Postfach-Profile starten standardmäßig ohne automatische Hintergrundverarbeitung. " +
                "E-Mails werden erst automatisch geprüft, wenn Sie dies im jeweiligen Profil ausdrücklich aktivieren. " +
                "Originalrechnungen bleiben bytegleich unverändert; alle Prüfungen laufen lokal auf diesem PC.";
            safetyText.AutoSize = true;
            safetyText.MaximumSize = new Size(730, 0);
            safetyText.ForeColor = SystemInformation.HighContrast ? SystemColors.ControlText : WindowBranding.Ink;
            safetyBanner.Controls.Add(safetyText);

            // First-run welcome card (#77)
            _welcomeBanner = new Panel();
            _welcomeBanner.Dock = DockStyle.Top;
            _welcomeBanner.AutoSize = true;
            _welcomeBanner.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            _welcomeBanner.Padding = new Padding(16, 12, 16, 12);
            _welcomeBanner.Margin = new Padding(0, 4, 0, 14);
            _welcomeBanner.BorderStyle = BorderStyle.FixedSingle;
            _welcomeBanner.BackColor = SystemInformation.HighContrast ? SystemColors.Window : WindowBranding.AccentSoft;

            var welcomeLayout = new TableLayoutPanel();
            welcomeLayout.ColumnCount = 1;
            welcomeLayout.RowCount = 3;
            welcomeLayout.Dock = DockStyle.Fill;
            welcomeLayout.AutoSize = true;

            var welcomeTitle = new Label();
            welcomeTitle.Text = "Willkommen bei " + ProductInfo.Title + " – in wenigen Schritten startklar";
            welcomeTitle.Font = _sectionFont;
            welcomeTitle.AutoSize = true;
            welcomeTitle.Margin = new Padding(0, 0, 0, 4);
            welcomeTitle.ForeColor = SystemInformation.HighContrast ? SystemColors.WindowText : WindowBranding.Ink;

            var welcomeText = new Label();
            welcomeText.Text = "Es ist noch kein Postfach-Profil eingerichtet. Starten Sie den geführten 5-Schritt-Assistenten oder testen Sie Belegvisier sofort mit synthetischen Beispielrechnungen.";
            welcomeText.AutoSize = true;
            welcomeText.MaximumSize = new Size(730, 0);
            welcomeText.Margin = new Padding(0, 0, 0, 10);
            welcomeText.ForeColor = SystemInformation.HighContrast ? SystemColors.WindowText : WindowBranding.Ink;

            var welcomeButtons = new FlowLayoutPanel();
            welcomeButtons.AutoSize = true;
            welcomeButtons.WrapContents = true;
            welcomeButtons.Margin = new Padding(0);

            var welcomeWizardBtn = new Button();
            welcomeWizardBtn.Text = "5-Schritt-Einrichtungsassistent starten";
            welcomeWizardBtn.AutoSize = true;
            welcomeWizardBtn.MinimumSize = new Size(230, 32);
            welcomeWizardBtn.Margin = new Padding(0, 0, 10, 4);
            welcomeWizardBtn.Click += OnLaunchWizardClick;
            WindowBranding.StyleButton(welcomeWizardBtn, true);

            var welcomeSampleBtn = new Button();
            welcomeSampleBtn.Text = "Beispielrechnungen ausprobieren";
            welcomeSampleBtn.AutoSize = true;
            welcomeSampleBtn.MinimumSize = new Size(210, 32);
            welcomeSampleBtn.Margin = new Padding(0, 0, 0, 4);
            welcomeSampleBtn.Click += OnTrySampleInvoicesClick;
            WindowBranding.StyleButton(welcomeSampleBtn, false);

            welcomeButtons.Controls.Add(welcomeWizardBtn);
            welcomeButtons.Controls.Add(welcomeSampleBtn);
            welcomeLayout.Controls.Add(welcomeTitle, 0, 0);
            welcomeLayout.Controls.Add(welcomeText, 0, 1);
            welcomeLayout.Controls.Add(welcomeButtons, 0, 2);
            _welcomeBanner.Controls.Add(welcomeLayout);

            stack.Controls.Add(_welcomeBanner, 0, 0);
            stack.Controls.Add(cards, 0, 1);
            stack.Controls.Add(actionsBox, 0, 2);
            stack.Controls.Add(safetyBanner, 0, 3);
            page.Controls.Add(stack);
            return page;
        }

        private Panel CreateCard(string title, out Label valueLabel, out Label detailLabel, Padding outerMargin) {
            var card = new Panel();
            card.Dock = DockStyle.Fill;
            card.AutoSize = true;
            card.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            card.MinimumSize = new Size(180, 118);
            card.Margin = outerMargin;
            card.Padding = new Padding(14, 12, 14, 12);
            card.BorderStyle = BorderStyle.FixedSingle;
            card.BackColor = SystemInformation.HighContrast ? SystemColors.Window : Color.White;

            var stack = new TableLayoutPanel();
            stack.ColumnCount = 1;
            stack.RowCount = 3;
            stack.Dock = DockStyle.Fill;
            stack.AutoSize = true;

            var titleLbl = new Label();
            titleLbl.Text = title;
            titleLbl.AutoSize = true;
            titleLbl.ForeColor = SystemInformation.HighContrast ? SystemColors.GrayText : Color.FromArgb(95, 92, 84);
            titleLbl.Margin = new Padding(0, 0, 0, 6);

            valueLabel = new Label();
            valueLabel.Font = _cardValueFont;
            valueLabel.AutoSize = true;
            valueLabel.Margin = new Padding(0, 0, 0, 4);

            detailLabel = new Label();
            detailLabel.AutoSize = true;
            detailLabel.MaximumSize = new Size(210, 0);
            detailLabel.ForeColor = SystemInformation.HighContrast ? SystemColors.WindowText : Color.FromArgb(80, 76, 68);
            detailLabel.Margin = new Padding(0);

            stack.Controls.Add(titleLbl, 0, 0);
            stack.Controls.Add(valueLabel, 0, 1);
            stack.Controls.Add(detailLabel, 0, 2);
            card.Controls.Add(stack);
            return card;
        }

        private Panel BuildMailboxesPage() {
            var page = new TableLayoutPanel();
            page.ColumnCount = 1;
            page.RowCount = 2;
            page.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            page.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            var toolbar = new FlowLayoutPanel();
            toolbar.Dock = DockStyle.Fill;
            toolbar.AutoSize = true;
            toolbar.WrapContents = true;
            toolbar.Margin = new Padding(0, 2, 0, 10);

            var addBtn = new Button();
            addBtn.Text = "+ Postfach hinzufügen";
            addBtn.AutoSize = true;
            addBtn.MinimumSize = new Size(148, 30);
            addBtn.Margin = new Padding(0, 0, 8, 4);
            addBtn.Click += OnAddMailboxClick;
            WindowBranding.StyleButton(addBtn, true);

            var wizardBtn = new Button();
            wizardBtn.Text = "Mit Assistent einrichten …";
            wizardBtn.AutoSize = true;
            wizardBtn.MinimumSize = new Size(170, 30);
            wizardBtn.Margin = new Padding(0, 0, 8, 4);
            wizardBtn.Click += OnLaunchWizardClick;
            WindowBranding.StyleButton(wizardBtn, false);

            _editMailboxButton = new Button();
            _editMailboxButton.Text = "Bearbeiten";
            _editMailboxButton.AutoSize = true;
            _editMailboxButton.MinimumSize = new Size(100, 30);
            _editMailboxButton.Margin = new Padding(0, 0, 8, 4);
            _editMailboxButton.Click += OnEditMailboxClick;
            WindowBranding.StyleButton(_editMailboxButton, false);

            _removeMailboxButton = new Button();
            _removeMailboxButton.Text = "Entfernen";
            _removeMailboxButton.AutoSize = true;
            _removeMailboxButton.MinimumSize = new Size(100, 30);
            _removeMailboxButton.Margin = new Padding(0, 0, 0, 4);
            _removeMailboxButton.Click += OnRemoveMailboxClick;
            WindowBranding.StyleButton(_removeMailboxButton, false);

            toolbar.Controls.Add(addBtn);
            toolbar.Controls.Add(wizardBtn);
            toolbar.Controls.Add(_editMailboxButton);
            toolbar.Controls.Add(_removeMailboxButton);

            var gridFrame = new Panel();
            gridFrame.Dock = DockStyle.Fill;
            gridFrame.BorderStyle = BorderStyle.FixedSingle;
            gridFrame.BackColor = SystemInformation.HighContrast ? SystemColors.Window : Color.White;

            _mailboxGrid = new DataGridView();
            _mailboxGrid.Dock = DockStyle.Fill;
            _mailboxGrid.ReadOnly = true;
            _mailboxGrid.AllowUserToAddRows = false;
            _mailboxGrid.AllowUserToDeleteRows = false;
            _mailboxGrid.AllowUserToResizeRows = false;
            _mailboxGrid.MultiSelect = false;
            _mailboxGrid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            _mailboxGrid.RowHeadersVisible = false;
            _mailboxGrid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            _mailboxGrid.BackgroundColor = SystemInformation.HighContrast ? SystemColors.Window : Color.White;
            _mailboxGrid.AccessibleName = "Konfigurierte Postfach-Profile";
            WindowBranding.StyleGrid(_mailboxGrid);

            _mailboxGrid.Columns.Add("Name", "Profilname");
            _mailboxGrid.Columns.Add("Mailbox", "Postfach / Konto");
            _mailboxGrid.Columns.Add("Monitoring", "Überwachung");
            _mailboxGrid.Columns.Add("Filter", "Empfängerfilter");
            _mailboxGrid.Columns.Add("Valid", "Gültige");
            _mailboxGrid.Columns.Add("Invalid", "Fehlerhafte");
            _mailboxGrid.Columns.Add("Other", "Sonstige");

            _mailboxGrid.SelectionChanged += OnMailboxSelectionChanged;
            _mailboxGrid.CellDoubleClick += OnMailboxCellDoubleClick;
            _mailboxGrid.KeyDown += OnMailboxGridKeyDown;

            gridFrame.Controls.Add(_mailboxGrid);
            page.Controls.Add(toolbar, 0, 0);
            page.Controls.Add(gridFrame, 0, 1);
            return page;
        }

        private Panel BuildGeneralPage() {
            var page = new Panel();
            page.AutoScroll = true;

            var stack = new TableLayoutPanel();
            stack.ColumnCount = 1;
            stack.Dock = DockStyle.Top;
            stack.AutoSize = true;
            stack.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            stack.Margin = new Padding(0);
            stack.Padding = new Padding(0, 0, 8, 12);

            // Section 1: Basic
            var basicBox = CreateSectionBox("Allgemeine Optionen");
            var basicGrid = CreateFormGrid();
            int bRow = 0;

            var datevLabel = new Label();
            datevLabel.Text = "DATEV-E-Mail-Adresse:";
            datevLabel.AutoSize = true;
            datevLabel.Anchor = AnchorStyles.Left;
            datevLabel.Margin = new Padding(0, 6, 10, 6);

            _datevAddressText = new TextBox();
            _datevAddressText.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            _datevAddressText.Margin = new Padding(0, 3, 0, 6);
            _datevAddressText.AccessibleName = "DATEV-E-Mail-Adresse";
            _datevAddressText.TextChanged += OnGeneralFieldChanged;

            basicGrid.Controls.Add(datevLabel, 0, bRow);
            basicGrid.Controls.Add(_datevAddressText, 1, bRow++);

            var outgoingLabel = new Label();
            outgoingLabel.Text = "Ausgangsprüfung vor dem Senden:";
            outgoingLabel.AutoSize = true;
            outgoingLabel.Anchor = AnchorStyles.Left;
            outgoingLabel.Margin = new Padding(0, 6, 10, 6);

            _outgoingCheckModeCombo = new ComboBox();
            _outgoingCheckModeCombo.DropDownStyle = ComboBoxStyle.DropDownList;
            _outgoingCheckModeCombo.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            _outgoingCheckModeCombo.Margin = new Padding(0, 3, 0, 6);
            _outgoingCheckModeCombo.AccessibleName = "Ausgangsprüfung vor dem Senden";
            _outgoingCheckModeCombo.Items.Add("Aus (keine automatische Prüfung beim Senden)");
            _outgoingCheckModeCombo.Items.Add("Nur bei Fehlern warnen");
            _outgoingCheckModeCombo.Items.Add("Bei Fehlern und Warnungen warnen");
            _outgoingCheckModeCombo.SelectedIndexChanged += OnGeneralFieldChanged;

            basicGrid.Controls.Add(outgoingLabel, 0, bRow);
            basicGrid.Controls.Add(_outgoingCheckModeCombo, 1, bRow++);

            _expertModeCheck = new CheckBox();
            _expertModeCheck.Text = "Expertenmodus aktivieren (erweiterte Einstellungen anzeigen)";
            _expertModeCheck.AutoSize = true;
            _expertModeCheck.Margin = new Padding(0, 4, 0, 2);
            _expertModeCheck.CheckedChanged += OnGeneralFieldChanged;
            basicGrid.Controls.Add(_expertModeCheck, 0, bRow++);
            basicGrid.SetColumnSpan(_expertModeCheck, 2);

            basicBox.Controls.Add(basicGrid);

            // Section 2: Validation Criteria
            var criteriaBox = CreateSectionBox("Prüfkriterien");
            var criteriaGrid = CreateFormGrid();
            int cRow = 0;

            _warningsAsErrorsCheck = new CheckBox();
            _warningsAsErrorsCheck.Text = "Warnungen wie Fehler werten";
            _warningsAsErrorsCheck.AutoSize = true;
            _warningsAsErrorsCheck.Margin = new Padding(0, 2, 0, 4);
            _warningsAsErrorsCheck.CheckedChanged += OnGeneralFieldChanged;
            criteriaGrid.Controls.Add(_warningsAsErrorsCheck, 0, cRow++);
            criteriaGrid.SetColumnSpan(_warningsAsErrorsCheck, 2);

            _basicAsErrorsCheck = new CheckBox();
            _basicAsErrorsCheck.Text = "ZUGFeRD MINIMUM/BASIC WL als fehlerhaft werten";
            _basicAsErrorsCheck.AutoSize = true;
            _basicAsErrorsCheck.Margin = new Padding(0, 2, 0, 4);
            _basicAsErrorsCheck.CheckedChanged += OnGeneralFieldChanged;
            criteriaGrid.Controls.Add(_basicAsErrorsCheck, 0, cRow++);
            criteriaGrid.SetColumnSpan(_basicAsErrorsCheck, 2);

            _unsupportedAsErrorsCheck = new CheckBox();
            _unsupportedAsErrorsCheck.Text = "Nicht prüfbare Rechnungen als fehlerhaft werten";
            _unsupportedAsErrorsCheck.AutoSize = true;
            _unsupportedAsErrorsCheck.Margin = new Padding(0, 2, 0, 8);
            _unsupportedAsErrorsCheck.CheckedChanged += OnGeneralFieldChanged;
            criteriaGrid.Controls.Add(_unsupportedAsErrorsCheck, 0, cRow++);
            criteriaGrid.SetColumnSpan(_unsupportedAsErrorsCheck, 2);

            var ignoredLabel = new Label();
            ignoredLabel.Text = "Ignorierte Regel-IDs:";
            ignoredLabel.AutoSize = true;
            ignoredLabel.Anchor = AnchorStyles.Left | AnchorStyles.Top;
            ignoredLabel.Margin = new Padding(0, 4, 10, 4);

            _ignoredRulesText = new TextBox();
            _ignoredRulesText.Multiline = true;
            _ignoredRulesText.ScrollBars = ScrollBars.Vertical;
            _ignoredRulesText.Height = 68;
            _ignoredRulesText.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            _ignoredRulesText.Margin = new Padding(0, 0, 0, 4);
            _ignoredRulesText.AccessibleName = "Ignorierte Regel-IDs";
            _ignoredRulesText.TextChanged += OnGeneralFieldChanged;

            criteriaGrid.Controls.Add(ignoredLabel, 0, cRow);
            criteriaGrid.Controls.Add(_ignoredRulesText, 1, cRow++);

            var criteriaHint = new Label();
            criteriaHint.Text = "Mehrere Regel-IDs durch Komma oder Zeilenumbruch trennen (z. B. BR-DE-15, BR-CO-10). " +
                "Diese Kriterien steuern nur die Workflow-Einordnung; der offizielle Prüfstatus im Prüfbericht bleibt unverändert.";
            criteriaHint.AutoSize = true;
            criteriaHint.MaximumSize = new Size(560, 0);
            criteriaHint.ForeColor = SystemInformation.HighContrast ? SystemColors.GrayText : Color.FromArgb(95, 92, 84);
            criteriaGrid.Controls.Add(criteriaHint, 1, cRow++);

            criteriaBox.Controls.Add(criteriaGrid);

            // Section 3: Default Storage
            var storageBox = CreateSectionBox("Standard-Ablage");
            var storageStack = new TableLayoutPanel();
            storageStack.ColumnCount = 1;
            storageStack.Dock = DockStyle.Top;
            storageStack.AutoSize = true;
            storageStack.Margin = new Padding(0);

            var folderRow = new TableLayoutPanel();
            folderRow.ColumnCount = 3;
            folderRow.RowCount = 1;
            folderRow.Dock = DockStyle.Top;
            folderRow.AutoSize = true;
            folderRow.Margin = new Padding(0, 0, 0, 6);
            folderRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 108F));
            folderRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            folderRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            var folderLabel = new Label();
            folderLabel.Text = "Basisordner:";
            folderLabel.AutoSize = true;
            folderLabel.Anchor = AnchorStyles.Left;
            folderLabel.Margin = new Padding(0, 5, 8, 5);

            _defaultFolderText = new TextBox();
            _defaultFolderText.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            _defaultFolderText.Margin = new Padding(0, 2, 6, 2);
            _defaultFolderText.AccessibleName = "Standard-Ablageordner";
            _defaultFolderText.TextChanged += OnDefaultFolderTextChanged;

            var folderBrowse = new Button();
            folderBrowse.Text = "Ordner …";
            folderBrowse.AutoSize = true;
            folderBrowse.Margin = new Padding(0);
            folderBrowse.Click += OnBrowseDefaultFolderClick;
            WindowBranding.StyleButton(folderBrowse, false);

            folderRow.Controls.Add(folderLabel, 0, 0);
            folderRow.Controls.Add(_defaultFolderText, 1, 0);
            folderRow.Controls.Add(folderBrowse, 2, 0);

            _defaultPlaceholders = new PlaceholderEditorControl();
            _defaultPlaceholders.Dock = DockStyle.Top;
            _defaultPlaceholders.Extension = ".xml";
            _defaultPlaceholders.Margin = new Padding(0, 0, 0, 8);
            _defaultPlaceholders.PatternChanged += OnGeneralFieldChanged;

            var extrasFlow = new FlowLayoutPanel();
            extrasFlow.Dock = DockStyle.Top;
            extrasFlow.AutoSize = true;
            extrasFlow.WrapContents = true;

            _defaultSaveReportCheck = new CheckBox();
            _defaultSaveReportCheck.Text = "Prüfbericht als PDF speichern";
            _defaultSaveReportCheck.AutoSize = true;
            _defaultSaveReportCheck.Margin = new Padding(0, 2, 16, 2);
            _defaultSaveReportCheck.CheckedChanged += OnGeneralFieldChanged;

            _defaultSaveVizCheck = new CheckBox();
            _defaultSaveVizCheck.Text = "Datenvisualisierung als PDF speichern";
            _defaultSaveVizCheck.AutoSize = true;
            _defaultSaveVizCheck.Margin = new Padding(0, 2, 16, 2);
            _defaultSaveVizCheck.CheckedChanged += OnGeneralFieldChanged;

            _defaultSaveXmlCheck = new CheckBox();
            _defaultSaveXmlCheck.Text = "Eingebettetes ZUGFeRD-XML speichern";
            _defaultSaveXmlCheck.AutoSize = true;
            _defaultSaveXmlCheck.Margin = new Padding(0, 2, 0, 2);
            _defaultSaveXmlCheck.CheckedChanged += OnGeneralFieldChanged;

            extrasFlow.Controls.Add(_defaultSaveReportCheck);
            extrasFlow.Controls.Add(_defaultSaveVizCheck);
            extrasFlow.Controls.Add(_defaultSaveXmlCheck);

            storageStack.Controls.Add(folderRow, 0, 0);
            storageStack.Controls.Add(_defaultPlaceholders, 0, 1);
            storageStack.Controls.Add(extrasFlow, 0, 2);
            storageBox.Controls.Add(storageStack);

            // Section 4: Backup
            var backupBox = CreateSectionBox("Sicherung");
            var backupFlow = new FlowLayoutPanel();
            backupFlow.Dock = DockStyle.Top;
            backupFlow.AutoSize = true;
            backupFlow.WrapContents = true;

            var exportBtn = new Button();
            exportBtn.Text = "Exportieren …";
            exportBtn.AutoSize = true;
            exportBtn.MinimumSize = new Size(125, 30);
            exportBtn.Margin = new Padding(0, 0, 8, 4);
            exportBtn.Click += OnExportClick;
            WindowBranding.StyleButton(exportBtn, false);

            var importBtn = new Button();
            importBtn.Text = "Importieren …";
            importBtn.AutoSize = true;
            importBtn.MinimumSize = new Size(125, 30);
            importBtn.Margin = new Padding(0, 0, 12, 4);
            importBtn.Click += OnImportClick;
            WindowBranding.StyleButton(importBtn, false);

            var backupHint = new Label();
            backupHint.Text = "Speichert oder lädt alle Einstellungen als lokale JSON-Datei.";
            backupHint.AutoSize = true;
            backupHint.Margin = new Padding(0, 7, 0, 4);
            backupHint.ForeColor = SystemInformation.HighContrast ? SystemColors.GrayText : Color.FromArgb(95, 92, 84);

            backupFlow.Controls.Add(exportBtn);
            backupFlow.Controls.Add(importBtn);
            backupFlow.Controls.Add(backupHint);
            backupBox.Controls.Add(backupFlow);

            stack.Controls.Add(basicBox, 0, 0);
            stack.Controls.Add(criteriaBox, 0, 1);
            stack.Controls.Add(storageBox, 0, 2);
            stack.Controls.Add(backupBox, 0, 3);
            page.Controls.Add(stack);
            return page;
        }

        private Panel BuildLogPage() {
            var page = new TableLayoutPanel();
            page.ColumnCount = 1;
            page.RowCount = 2;
            page.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            page.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            var toolbar = new TableLayoutPanel();
            toolbar.Dock = DockStyle.Fill;
            toolbar.AutoSize = true;
            toolbar.ColumnCount = 3;
            toolbar.RowCount = 1;
            toolbar.Margin = new Padding(0, 2, 0, 10);
            toolbar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            toolbar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            toolbar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            var refreshBtn = new Button();
            refreshBtn.Text = "Aktualisieren";
            refreshBtn.AutoSize = true;
            refreshBtn.MinimumSize = new Size(116, 30);
            refreshBtn.Margin = new Padding(0, 0, 8, 0);
            refreshBtn.Click += OnRefreshLogClick;
            WindowBranding.StyleButton(refreshBtn, false);

            var clearBtn = new Button();
            clearBtn.Text = "Protokoll leeren";
            clearBtn.AutoSize = true;
            clearBtn.MinimumSize = new Size(130, 30);
            clearBtn.Margin = new Padding(0, 0, 12, 0);
            clearBtn.Click += OnClearLogClick;
            WindowBranding.StyleButton(clearBtn, false);

            _logCountLabel = new Label();
            _logCountLabel.AutoSize = true;
            _logCountLabel.Anchor = AnchorStyles.Right;
            _logCountLabel.ForeColor = SystemInformation.HighContrast ? SystemColors.GrayText : Color.FromArgb(95, 92, 84);

            toolbar.Controls.Add(refreshBtn, 0, 0);
            toolbar.Controls.Add(clearBtn, 1, 0);
            toolbar.Controls.Add(_logCountLabel, 2, 0);

            var gridFrame = new Panel();
            gridFrame.Dock = DockStyle.Fill;
            gridFrame.BorderStyle = BorderStyle.FixedSingle;
            gridFrame.BackColor = SystemInformation.HighContrast ? SystemColors.Window : Color.White;

            _logGrid = new DataGridView();
            _logGrid.Dock = DockStyle.Fill;
            _logGrid.ReadOnly = true;
            _logGrid.AllowUserToAddRows = false;
            _logGrid.AllowUserToDeleteRows = false;
            _logGrid.AllowUserToResizeRows = false;
            _logGrid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            _logGrid.RowHeadersVisible = false;
            _logGrid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            _logGrid.BackgroundColor = SystemInformation.HighContrast ? SystemColors.Window : Color.White;
            _logGrid.AccessibleName = "Verarbeitungsprotokoll";
            WindowBranding.StyleGrid(_logGrid);

            _logGrid.Columns.Add("Time", "Zeit");
            _logGrid.Columns.Add("Source", "Quelle");
            _logGrid.Columns.Add("Mailbox", "Postfach");
            _logGrid.Columns.Add("Sender", "Absender");
            _logGrid.Columns.Add("Subject", "Betreff");
            _logGrid.Columns.Add("Outcome", "Ergebnis");
            _logGrid.Columns.Add("Actions", "Aktionen");
            _logGrid.Columns.Add("Error", "Fehler / Details");

            gridFrame.Controls.Add(_logGrid);
            page.Controls.Add(toolbar, 0, 0);
            page.Controls.Add(gridFrame, 0, 1);
            return page;
        }

        private Panel BuildHelpPage() {
            var page = new Panel();
            page.AutoScroll = true;

            var stack = new TableLayoutPanel();
            stack.ColumnCount = 1;
            stack.Dock = DockStyle.Top;
            stack.AutoSize = true;
            stack.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            stack.Padding = new Padding(0, 0, 8, 12);

            stack.Controls.Add(CreateHelpSection(
                "Erste Schritte",
                "1. Richten Sie unter „Postfächer“ mit dem Assistenten ein Profil für Ihr E-Mail-Konto ein.\r\n" +
                "2. Prüfen Sie unter „Allgemein“ die Standard-Ablage und optionale Prüfkriterien.\r\n" +
                "3. Testen Sie den Ablauf zunächst manuell an einer synthetischen oder bekannten Rechnung.\r\n" +
                "4. Aktivieren Sie die automatische Verarbeitung nur dann pro Postfach, wenn alle Regeln wie gewünscht arbeiten."), 0, 0);

            stack.Controls.Add(CreateHelpSection(
                "Datenschutz & Sicherheit",
                "• Keine Cloud, keine Telemetrie, keine Übertragung von Rechnungsdaten an externe Dienste.\r\n" +
                "• Originalrechnungen werden bytegleich gespeichert und niemals ungefragt überschrieben oder gelöscht.\r\n" +
                "• Signierte, verschlüsselte, IRM-geschützte oder schreibgeschützte E-Mails werden niemals verändert.\r\n" +
                "• Die Verarbeitung erfolgt ausschließlich lokal auf diesem Windows-Computer."), 0, 1);

            stack.Controls.Add(CreateHelpSection(
                "Lokale Validierung & Open-Source-Komponenten",
                "Die formale E-Rechnungsprüfung nutzt lokal eingebundene, offene Prüfwerkzeuge:\r\n" +
                "• KoSIT-Validator / XRechnung-Prüfkonfiguration (EN 16931 / XRechnung)\r\n" +
                "• FeRD / ZUGFeRD / Factur-X-Regeln für hybride PDF-Rechnungen\r\n" +
                "• veraPDF für die lokale PDF/A-Strukturprüfung\r\n\r\n" +
                "Herausgeber: " + ProductInfo.Publisher + " (" + ProductInfo.Website + ")"), 0, 2);

            stack.Controls.Add(CreateHelpSection(
                "Lokale Speicherorte",
                "Einstellungen: " + WorkflowConfigStore.SettingsPath + "\r\n" +
                "Verarbeitungsprotokoll: " + ProcessingLogStore.DefaultLogPath + "\r\n\r\n" +
                "Das Protokoll behält die letzten " + ProcessingLogStore.MaxEntries + " Einträge als lokale JSON-Datei."), 0, 3);

            Panel samplesBox = CreateSectionBox("Beispielrechnungen");
            var samplesLayout = new TableLayoutPanel();
            samplesLayout.ColumnCount = 1;
            samplesLayout.Dock = DockStyle.Top;
            samplesLayout.AutoSize = true;
            samplesLayout.Margin = new Padding(0);

            var samplesHint = new Label();
            samplesHint.Text = "Speichert zwei 100 % synthetische, fiktive Musterrechnungen (XRechnung UBL 3.0 und ZUGFeRD/CII EN 16931, keine echten Daten) ohne Überschreibung vorhandener Dateien in einen lokalen Ordner.";
            samplesHint.AutoSize = true;
            samplesHint.MaximumSize = new Size(710, 0);
            samplesHint.Margin = new Padding(0, 0, 0, 10);
            samplesHint.ForeColor = WindowBranding.Ink;

            var sampleBtnRow = new FlowLayoutPanel();
            sampleBtnRow.AutoSize = true;
            sampleBtnRow.WrapContents = true;
            sampleBtnRow.Margin = new Padding(0);

            var saveSamplesBtn = new Button();
            saveSamplesBtn.Text = "Beispielrechnungen speichern …";
            saveSamplesBtn.AutoSize = true;
            saveSamplesBtn.MinimumSize = new Size(210, 31);
            saveSamplesBtn.Margin = new Padding(0, 0, 10, 4);
            saveSamplesBtn.Click += OnSaveSampleInvoicesClick;
            WindowBranding.StyleButton(saveSamplesBtn, false);
            sampleBtnRow.Controls.Add(saveSamplesBtn);

            if (_createSampleMails != null) {
                var createMailsBtn = new Button();
                createMailsBtn.Text = "Beispiel-Testmails in Outlook anlegen …";
                createMailsBtn.AutoSize = true;
                createMailsBtn.MinimumSize = new Size(250, 31);
                createMailsBtn.Margin = new Padding(0, 0, 0, 4);
                createMailsBtn.Click += OnCreateSampleMailsClick;
                WindowBranding.StyleButton(createMailsBtn, true);
                sampleBtnRow.Controls.Add(createMailsBtn);
            }

            samplesLayout.Controls.Add(samplesHint, 0, 0);
            samplesLayout.Controls.Add(sampleBtnRow, 0, 1);
            samplesBox.Controls.Add(samplesLayout);
            samplesBox.Controls.SetChildIndex(samplesLayout, 0);
            stack.Controls.Add(samplesBox, 0, 4);

            page.Controls.Add(stack);
            return page;
        }

        private Panel CreateSectionBox(string title) {
            var outer = new Panel();
            outer.Dock = DockStyle.Top;
            outer.AutoSize = true;
            outer.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            outer.Margin = new Padding(0, 0, 0, 14);
            outer.Padding = new Padding(16, 12, 16, 12);
            outer.BorderStyle = BorderStyle.FixedSingle;
            outer.BackColor = SystemInformation.HighContrast ? SystemColors.Window : Color.White;

            var titleLabel = new Label();
            titleLabel.Text = title;
            titleLabel.Font = _sectionFont;
            titleLabel.Dock = DockStyle.Top;
            titleLabel.AutoSize = true;
            titleLabel.Padding = new Padding(0, 0, 0, 8);
            outer.Controls.Add(titleLabel);
            return outer;
        }

        private Panel CreateHelpSection(string title, string body) {
            Panel box = CreateSectionBox(title);
            var text = new Label();
            text.Text = body;
            text.Dock = DockStyle.Top;
            text.AutoSize = true;
            text.MaximumSize = new Size(710, 0);
            text.ForeColor = WindowBranding.Ink;
            box.Controls.Add(text);
            box.Controls.SetChildIndex(text, 0);
            return box;
        }

        private static TableLayoutPanel CreateFormGrid() {
            var grid = new TableLayoutPanel();
            grid.ColumnCount = 2;
            grid.Dock = DockStyle.Top;
            grid.AutoSize = true;
            grid.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            grid.Margin = new Padding(0);
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            return grid;
        }

        private void ShowPage(int pageIndex) {
            if (pageIndex < 0 || pageIndex >= PageCount) return;
            _currentPage = pageIndex;

            bool hc = SystemInformation.HighContrast;
            for (int i = 0; i < PageCount; i++) {
                _pages[i].Visible = (i == pageIndex);
                if (i == pageIndex) {
                    _navButtons[i].Font = _navActiveFont;
                    _navButtons[i].BackColor = hc ? SystemColors.Highlight : Color.FromArgb(42, 46, 54);
                    _navButtons[i].ForeColor = hc ? SystemColors.HighlightText : WindowBranding.AccentSoft;
                } else {
                    _navButtons[i].Font = _navFont;
                    _navButtons[i].BackColor = hc ? SystemColors.ControlDarkDark : WindowBranding.Dark;
                    _navButtons[i].ForeColor = hc ? SystemColors.HighlightText : Color.FromArgb(228, 224, 214);
                }
            }

            switch (pageIndex) {
                case PageOverview:
                    _pageTitleLabel.Text = "Übersicht";
                    _pageSubtitleLabel.Text = "Status der lokalen Verarbeitung, konfigurierte Postfächer und Schnellzugriff.";
                    RefreshOverviewCards();
                    break;
                case PageMailboxes:
                    _pageTitleLabel.Text = "Postfächer";
                    _pageSubtitleLabel.Text = "Legen Sie pro Postfach fest, wie gültige, fehlerhafte und sonstige E-Mails behandelt werden.";
                    RefreshMailboxGrid();
                    break;
                case PageGeneral:
                    _pageTitleLabel.Text = "Allgemein";
                    _pageSubtitleLabel.Text = "DATEV-Adresse, Prüfkriterien, Standard-Ablage und Sicherung der Einstellungen.";
                    break;
                case PageLog:
                    _pageTitleLabel.Text = "Protokoll";
                    _pageSubtitleLabel.Text = "Chronologische Übersicht der letzten lokalen Verarbeitungsereignisse (neueste zuerst).";
                    RefreshLogGrid();
                    break;
                case PageHelp:
                    _pageTitleLabel.Text = "Hilfe";
                    _pageSubtitleLabel.Text = "Kurzanleitung, Datenschutzgrundsätze und verwendete Open-Source-Komponenten.";
                    break;
            }
        }

        private void PopulateGeneralControls() {
            _loadingControls = true;
            try {
                Settings.EnsureDefaults();
                _datevAddressText.Text = Settings.DatevAddress;
                int modeIndex = Settings.OutgoingCheckMode;
                if (modeIndex < 0 || modeIndex > 2) modeIndex = 0;
                _outgoingCheckModeCombo.SelectedIndex = modeIndex;
                _expertModeCheck.Checked = Settings.ExpertMode;
                _warningsAsErrorsCheck.Checked = Settings.Criteria.TreatWarningsAsErrors;
                _basicAsErrorsCheck.Checked = Settings.Criteria.TreatBasicProfilesAsErrors;
                _unsupportedAsErrorsCheck.Checked = Settings.Criteria.TreatUnsupportedAsErrors;
                _ignoredRulesText.Text = String.Join(Environment.NewLine, Settings.Criteria.IgnoredRuleIds.ToArray());

                _defaultFolderText.Text = Settings.DefaultStorage.FolderPath;
                _defaultPlaceholders.BaseFolder = Settings.DefaultStorage.FolderPath;
                _defaultPlaceholders.SubFolderPattern = Settings.DefaultStorage.SubFolderPattern;
                _defaultPlaceholders.FileNamePattern = Settings.DefaultStorage.FileNamePattern;
                _defaultSaveReportCheck.Checked = Settings.DefaultStorage.SaveValidationReportPdf;
                _defaultSaveVizCheck.Checked = Settings.DefaultStorage.SaveDataVisualizationPdf;
                _defaultSaveXmlCheck.Checked = Settings.DefaultStorage.SaveEmbeddedZugferdXml;
            } finally {
                _loadingControls = false;
            }
        }

        private void PullGeneralControlsIntoSettings() {
            Settings.DatevAddress = _datevAddressText.Text.Trim();
            Settings.OutgoingCheckMode = (_outgoingCheckModeCombo.SelectedIndex >= 0 && _outgoingCheckModeCombo.SelectedIndex <= 2)
                ? _outgoingCheckModeCombo.SelectedIndex
                : WorkflowSettings.OutgoingCheckOff;
            Settings.ExpertMode = _expertModeCheck.Checked;
            Settings.Criteria.TreatWarningsAsErrors = _warningsAsErrorsCheck.Checked;
            Settings.Criteria.TreatBasicProfilesAsErrors = _basicAsErrorsCheck.Checked;
            Settings.Criteria.TreatUnsupportedAsErrors = _unsupportedAsErrorsCheck.Checked;
            Settings.Criteria.IgnoredRuleIds = ParseRuleIds(_ignoredRulesText.Text);
            Settings.Criteria.EnsureDefaults();

            Settings.DefaultStorage.FolderPath = _defaultFolderText.Text.Trim();
            Settings.DefaultStorage.Enabled = !String.IsNullOrWhiteSpace(Settings.DefaultStorage.FolderPath);
            Settings.DefaultStorage.SubFolderPattern = _defaultPlaceholders.SubFolderPattern.Trim();
            Settings.DefaultStorage.FileNamePattern = _defaultPlaceholders.FileNamePattern.Trim();
            Settings.DefaultStorage.SaveValidationReportPdf = _defaultSaveReportCheck.Checked;
            Settings.DefaultStorage.SaveDataVisualizationPdf = _defaultSaveVizCheck.Checked;
            Settings.DefaultStorage.SaveEmbeddedZugferdXml = _defaultSaveXmlCheck.Checked;
            Settings.DefaultStorage.EnsureDefaults();
        }

        private static List<string> ParseRuleIds(string raw) {
            var list = new List<string>();
            if (String.IsNullOrWhiteSpace(raw)) return list;
            string[] parts = raw.Split(new char[] { ',', ';', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            for (int i = 0; i < parts.Length; i++) {
                string trimmed = parts[i].Trim();
                if (trimmed.Length > 0) list.Add(trimmed);
            }
            return list;
        }

        private void RefreshOverviewCards() {
            int total = Settings.Mailboxes.Count;
            if (_welcomeBanner != null) {
                _welcomeBanner.Visible = (total == 0);
            }
            int active = 0;
            for (int i = 0; i < total; i++) {
                if (Settings.Mailboxes[i].AutomaticMonitoring) active++;
            }

            if (active > 0) {
                _monitoringCardValue.Text = "Aktiv";
                _monitoringCardDetail.Text = active + " von " + total + " Profil(en) mit automatischer Verarbeitung.";
            } else {
                _monitoringCardValue.Text = "Ausgeschaltet";
                _monitoringCardDetail.Text = "Keine automatische Verarbeitung. E-Mails werden nur auf Klick geprüft.";
            }

            _mailboxCardValue.Text = total.ToString(CultureInfo.InvariantCulture);
            _mailboxCardDetail.Text = total == 0
                ? "Noch kein Profil angelegt. Starten Sie den Assistenten."
                : (total == 1 ? "1 Postfach-Profil eingerichtet." : total + " Postfach-Profile eingerichtet.");

            var deviations = new List<string>();
            if (Settings.Criteria.TreatWarningsAsErrors) deviations.Add("Warnungen = Fehler");
            if (Settings.Criteria.TreatBasicProfilesAsErrors) deviations.Add("MINIMUM/BASIC = Fehler");
            if (Settings.Criteria.TreatUnsupportedAsErrors) deviations.Add("Nicht prüfbar = Fehler");
            if (Settings.Criteria.IgnoredRuleIds.Count > 0) {
                deviations.Add(Settings.Criteria.IgnoredRuleIds.Count + " Regel(n) ignoriert");
            }

            if (deviations.Count == 0) {
                _criteriaCardValue.Text = "Standard";
                _criteriaCardDetail.Text = "Unveränderte EN-16931-/KoSIT-/FeRD-Bewertung.";
            } else {
                _criteriaCardValue.Text = "Angepasst";
                _criteriaCardDetail.Text = String.Join(", ", deviations.ToArray());
            }
        }

        private void RefreshMailboxGrid() {
            _mailboxGrid.Rows.Clear();
            for (int i = 0; i < Settings.Mailboxes.Count; i++) {
                MailboxProfile profile = Settings.Mailboxes[i];
                string target = profile.AllMailboxes
                    ? "Alle Postfächer"
                    : (!String.IsNullOrWhiteSpace(profile.AccountSmtp) ? profile.AccountSmtp : "(Postfach)");
                string monitoring = profile.AutomaticMonitoring ? "Aktiv" : "Aus";
                string filter = String.IsNullOrWhiteSpace(profile.RecipientAddressFilter) ? "–" : profile.RecipientAddressFilter;
                _mailboxGrid.Rows.Add(
                    profile.Name,
                    target,
                    monitoring,
                    filter,
                    SummarizeCase(profile.ValidActions, true),
                    SummarizeCase(profile.InvalidActions, true),
                    SummarizeCase(profile.NoInvoiceActions, false));
            }
            UpdateMailboxActionButtons();
        }

        private void UpdateMailboxActionButtons() {
            bool hasSelection = _mailboxGrid.SelectedRows.Count > 0 && _mailboxGrid.SelectedRows[0].Index >= 0 &&
                _mailboxGrid.SelectedRows[0].Index < Settings.Mailboxes.Count;
            _editMailboxButton.Enabled = hasSelection;
            _removeMailboxButton.Enabled = hasSelection;
        }

        private static string SummarizeCase(CaseActions actions, bool includeInvoice) {
            if (actions == null) return "Nichts";
            var parts = new List<string>();
            if (includeInvoice && actions.SaveInvoice != null && actions.SaveInvoice.Enabled) parts.Add("Ablage");
            if (actions.SaveMail != null && actions.SaveMail.Enabled) {
                if (actions.SaveMail.SaveAsMsg && actions.SaveMail.SaveAsPdf) parts.Add("MSG/PDF");
                else if (actions.SaveMail.SaveAsMsg) parts.Add("MSG");
                else if (actions.SaveMail.SaveAsPdf) parts.Add("PDF");
                else parts.Add("E-Mail");
            }
            if (actions.AssignCategory) parts.Add("Kategorie");
            if (actions.MoveToOutlookFolder) parts.Add("Verschieben");
            if (actions.WriteResultToMail) parts.Add("Vermerk");
            if (actions.ForwardMail) parts.Add(actions.ForwardToDatev ? "DATEV" : "Weiterl.");
            if (actions.SendNotification) parts.Add("Hinweis");
            return parts.Count == 0 ? "Nichts" : String.Join(", ", parts.ToArray());
        }

        private void RefreshLogGrid() {
            _logGrid.Rows.Clear();
            List<ProcessingLogEntry> entries;
            try {
                entries = ProcessingLogStore.Load();
            } catch (Exception ex) {
                _logCountLabel.Text = "Protokoll konnte nicht gelesen werden.";
                SetStatus("Fehler beim Lesen des Protokolls: " + ex.Message);
                return;
            }

            for (int i = entries.Count - 1; i >= 0; i--) {
                ProcessingLogEntry entry = entries[i];
                if (entry == null) continue;
                string timeText = FormatTimestamp(entry.TimestampUtc);
                string actionsText = BuildLogActionsSummary(entry);
                _logGrid.Rows.Add(
                    timeText,
                    entry.Action,
                    entry.Mailbox,
                    entry.Sender,
                    entry.Subject,
                    entry.Outcome,
                    actionsText,
                    entry.Details);
            }
            _logCountLabel.Text = entries.Count + " Einträge (max. " + ProcessingLogStore.MaxEntries + ")";
        }

        private static string FormatTimestamp(string utcIso) {
            if (String.IsNullOrWhiteSpace(utcIso)) return "";
            DateTime parsed;
            if (DateTime.TryParse(utcIso, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out parsed)) {
                return parsed.ToLocalTime().ToString("dd.MM.yyyy HH:mm:ss", CultureInfo.InvariantCulture);
            }
            return utcIso;
        }

        private static string BuildLogActionsSummary(ProcessingLogEntry entry) {
            var parts = new List<string>();
            if (!String.IsNullOrWhiteSpace(entry.AttachmentName)) parts.Add(entry.AttachmentName);
            if (!String.IsNullOrWhiteSpace(entry.InvoiceNumber)) parts.Add("Nr. " + entry.InvoiceNumber);
            if (!String.IsNullOrWhiteSpace(entry.TargetPath)) parts.Add(entry.TargetPath);
            return String.Join(" | ", parts.ToArray());
        }

        private IList<OutlookMailboxInfo> SafeListMailboxes() {
            if (_listMailboxes == null) return new List<OutlookMailboxInfo>();
            try {
                IList<OutlookMailboxInfo> list = _listMailboxes();
                return list ?? new List<OutlookMailboxInfo>();
            } catch (Exception ex) {
                SetStatus("Postfächer konnten nicht aus Outlook geladen werden: " + ex.Message);
                return new List<OutlookMailboxInfo>();
            }
        }

        private void MarkDirty() {
            _dirty = true;
            _dirtyBadgeLabel.Visible = true;
            SetStatus("Ungespeicherte Änderungen vorhanden.");
        }

        private void ClearDirty() {
            _dirty = false;
            _dirtyBadgeLabel.Visible = false;
        }

        private void SetStatus(string text) {
            if (_statusLabel != null) {
                _statusLabel.Text = text ?? "";
            }
        }

        private bool SaveSettings() {
            PullGeneralControlsIntoSettings();
            if (!_defaultPlaceholders.IsPreviewValid) {
                ShowPage(PageGeneral);
                MessageBox.Show(
                    this,
                    "Die Standard-Ablage enthält ein ungültiges Muster oder einen nicht zulässigen Ordner:\r\n" + _defaultPlaceholders.PreviewError,
                    Text,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                SetStatus("Speichern abgebrochen: ungültige Standard-Ablage.");
                return false;
            }
            try {
                WorkflowConfigStore.Save(Settings);
                _savedOnce = true;
                Changed = true;
                ClearDirty();
                RefreshOverviewCards();
                SetStatus("Einstellungen erfolgreich gespeichert.");
                return true;
            } catch (Exception ex) {
                MessageBox.Show(
                    this,
                    "Die Einstellungen konnten nicht gespeichert werden:\r\n" + ex.Message,
                    Text,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                SetStatus("Speichern fehlgeschlagen.");
                return false;
            }
        }

        private void OpenWizard() {
            PullGeneralControlsIntoSettings();
            IList<OutlookMailboxInfo> mailboxes = SafeListMailboxes();
            using (var wizard = new SetupWizardForm(mailboxes, Settings.DatevAddress, Settings.DefaultStorage.FolderPath, _pickFolder)) {
                if (wizard.ShowDialog(this) == DialogResult.OK && wizard.CreatedProfile != null) {
                    Settings.Mailboxes.Add(wizard.CreatedProfile);
                    MarkDirty();
                    RefreshMailboxGrid();
                    RefreshOverviewCards();
                    ShowPage(PageMailboxes);
                    SelectMailboxRow(Settings.Mailboxes.Count - 1);
                    SetStatus("Neues Postfach-Profil hinzugefügt. Bitte speichern nicht vergessen.");
                }
            }
        }

        private void EditMailboxAt(int index) {
            if (index < 0 || index >= Settings.Mailboxes.Count) return;
            PullGeneralControlsIntoSettings();
            MailboxProfile original = Settings.Mailboxes[index];
            using (var editor = new MailboxProfileEditorDialog(original, SafeListMailboxes(), Settings.DatevAddress, _pickFolder)) {
                if (editor.ShowDialog(this) == DialogResult.OK && editor.ResultProfile != null) {
                    Settings.Mailboxes[index] = editor.ResultProfile;
                    MarkDirty();
                    RefreshMailboxGrid();
                    RefreshOverviewCards();
                    SelectMailboxRow(index);
                }
            }
        }

        private void SelectMailboxRow(int index) {
            if (index < 0 || index >= _mailboxGrid.Rows.Count) return;
            _mailboxGrid.ClearSelection();
            _mailboxGrid.Rows[index].Selected = true;
            _mailboxGrid.CurrentCell = _mailboxGrid.Rows[index].Cells[0];
            UpdateMailboxActionButtons();
        }

        private void OnNavButtonClick(object sender, EventArgs e) {
            Button btn = sender as Button;
            if (btn == null || !(btn.Tag is int)) return;
            ShowPage((int)btn.Tag);
        }

        private void OnLaunchWizardClick(object sender, EventArgs e) {
            OpenWizard();
        }

        private void OnShowLogClick(object sender, EventArgs e) {
            ShowPage(PageLog);
        }

        private void OnSaveClick(object sender, EventArgs e) {
            SaveSettings();
        }

        private void OnCloseClick(object sender, EventArgs e) {
            Close();
        }

        private void OnHubFormClosing(object sender, FormClosingEventArgs e) {
            if (!_dirty) {
                DialogResult = _savedOnce ? DialogResult.OK : DialogResult.Cancel;
                return;
            }
            DialogResult choice = MessageBox.Show(
                this,
                "Es gibt ungespeicherte Änderungen. Möchten Sie diese vor dem Schließen speichern?",
                Text,
                MessageBoxButtons.YesNoCancel,
                MessageBoxIcon.Question);
            if (choice == DialogResult.Cancel) {
                e.Cancel = true;
                return;
            }
            if (choice == DialogResult.Yes) {
                if (!SaveSettings()) {
                    e.Cancel = true;
                    return;
                }
            }
            DialogResult = _savedOnce ? DialogResult.OK : DialogResult.Cancel;
        }

        private void OnAddMailboxClick(object sender, EventArgs e) {
            PullGeneralControlsIntoSettings();
            var profile = new MailboxProfile();
            profile.Id = Guid.NewGuid().ToString("N");
            profile.Name = "Neues Postfach";
            profile.AllMailboxes = true;
            profile.AutomaticMonitoring = false;
            using (var editor = new MailboxProfileEditorDialog(profile, SafeListMailboxes(), Settings.DatevAddress, _pickFolder)) {
                if (editor.ShowDialog(this) == DialogResult.OK && editor.ResultProfile != null) {
                    Settings.Mailboxes.Add(editor.ResultProfile);
                    MarkDirty();
                    RefreshMailboxGrid();
                    RefreshOverviewCards();
                    SelectMailboxRow(Settings.Mailboxes.Count - 1);
                }
            }
        }

        private void OnEditMailboxClick(object sender, EventArgs e) {
            if (_mailboxGrid.SelectedRows.Count == 0) return;
            EditMailboxAt(_mailboxGrid.SelectedRows[0].Index);
        }

        private void OnRemoveMailboxClick(object sender, EventArgs e) {
            if (_mailboxGrid.SelectedRows.Count == 0) return;
            int idx = _mailboxGrid.SelectedRows[0].Index;
            if (idx < 0 || idx >= Settings.Mailboxes.Count) return;
            string name = Settings.Mailboxes[idx].Name;
            DialogResult confirm = MessageBox.Show(
                this,
                "Soll das Profil „" + name + "“ wirklich entfernt werden?",
                Text,
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);
            if (confirm != DialogResult.Yes) return;
            Settings.Mailboxes.RemoveAt(idx);
            MarkDirty();
            RefreshMailboxGrid();
            RefreshOverviewCards();
        }

        private void OnMailboxSelectionChanged(object sender, EventArgs e) {
            UpdateMailboxActionButtons();
        }

        private void OnMailboxCellDoubleClick(object sender, DataGridViewCellEventArgs e) {
            if (e.RowIndex >= 0) {
                EditMailboxAt(e.RowIndex);
            }
        }

        private void OnMailboxGridKeyDown(object sender, KeyEventArgs e) {
            if (e.KeyCode == Keys.Enter && _mailboxGrid.SelectedRows.Count > 0) {
                e.Handled = true;
                EditMailboxAt(_mailboxGrid.SelectedRows[0].Index);
            } else if (e.KeyCode == Keys.Delete && _mailboxGrid.SelectedRows.Count > 0) {
                e.Handled = true;
                OnRemoveMailboxClick(sender, EventArgs.Empty);
            }
        }

        private void OnGeneralFieldChanged(object sender, EventArgs e) {
            if (_loadingControls) return;
            MarkDirty();
        }

        private void OnDefaultFolderTextChanged(object sender, EventArgs e) {
            if (_loadingControls) return;
            _defaultPlaceholders.BaseFolder = _defaultFolderText.Text.Trim();
            MarkDirty();
        }

        private void OnBrowseDefaultFolderClick(object sender, EventArgs e) {
            using (var dialog = new FolderBrowserDialog()) {
                dialog.Description = "Standard-Ablageordner für E-Rechnungen wählen";
                dialog.ShowNewFolderButton = true;
                if (!String.IsNullOrWhiteSpace(_defaultFolderText.Text)) {
                    dialog.SelectedPath = _defaultFolderText.Text.Trim();
                }
                if (dialog.ShowDialog(this) == DialogResult.OK && !String.IsNullOrWhiteSpace(dialog.SelectedPath)) {
                    _defaultFolderText.Text = dialog.SelectedPath;
                }
            }
        }

        private void OnExportClick(object sender, EventArgs e) {
            PullGeneralControlsIntoSettings();
            using (var dialog = new SaveFileDialog()) {
                dialog.Title = "Einstellungen exportieren";
                dialog.Filter = "JSON-Konfiguration (*.json)|*.json|Alle Dateien (*.*)|*.*";
                dialog.FileName = "belegvisier-einstellungen.json";
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                try {
                    WorkflowConfigStore.ExportToFile(Settings, dialog.FileName);
                    SetStatus("Konfiguration exportiert: " + Path.GetFileName(dialog.FileName));
                } catch (Exception ex) {
                    MessageBox.Show(this, "Export fehlgeschlagen:\r\n" + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void OnImportClick(object sender, EventArgs e) {
            using (var dialog = new OpenFileDialog()) {
                dialog.Title = "Einstellungen importieren";
                dialog.Filter = "JSON-Konfiguration (*.json)|*.json|Alle Dateien (*.*)|*.*";
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                try {
                    WorkflowSettings imported = WorkflowConfigStore.ImportFromFile(dialog.FileName);
                    DialogResult confirm = MessageBox.Show(
                        this,
                        "Möchten Sie die aktuellen Einstellungen durch die importierte Datei ersetzen? Die Änderungen werden erst beim Speichern dauerhaft übernommen.",
                        Text,
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question);
                    if (confirm != DialogResult.Yes) return;
                    Settings = imported;
                    PopulateGeneralControls();
                    RefreshMailboxGrid();
                    RefreshOverviewCards();
                    MarkDirty();
                    SetStatus("Konfiguration importiert. Bitte klicken Sie auf „Einstellungen speichern“.");
                } catch (Exception ex) {
                    MessageBox.Show(this, "Import fehlgeschlagen:\r\n" + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void OnRefreshLogClick(object sender, EventArgs e) {
            RefreshLogGrid();
            SetStatus("Protokoll aktualisiert.");
        }

        private void OnClearLogClick(object sender, EventArgs e) {
            DialogResult confirm = MessageBox.Show(
                this,
                "Möchten Sie das gesamte lokale Verarbeitungsprotokoll unwiderruflich leeren?",
                Text,
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning);
            if (confirm != DialogResult.Yes) return;
            try {
                ProcessingLogStore.Clear();
                RefreshLogGrid();
                SetStatus("Verarbeitungsprotokoll geleert.");
            } catch (Exception ex) {
                MessageBox.Show(this, "Das Protokoll konnte nicht geleert werden:\r\n" + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void OnTrySampleInvoicesClick(object sender, EventArgs e) {
            try {
                string folder = Path.GetDirectoryName(typeof(SettingsHubForm).Assembly.Location);
                string exe = folder != null ? Path.Combine(folder, "OutlookPreview.exe") : null;
                if (!String.IsNullOrEmpty(exe) && File.Exists(exe)) {
                    System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(exe, "--samples") { UseShellExecute = false });
                    SetStatus("Beispielrechnungen im Viewer geöffnet.");
                    return;
                }
            } catch (Exception ex) {
                Diagnostics.Write("Launch sample viewer failed", ex);
            }
            OnSaveSampleInvoicesClick(sender, e);
        }

        private void OnCreateSampleMailsClick(object sender, EventArgs e) {
            if (_createSampleMails == null) return;
            try {
                MailActionResult res = _createSampleMails();
                if (res == null) return;
                if (!res.Succeeded) {
                    string err = res.Errors.Count > 0 ? String.Join("\r\n", res.Errors.ToArray()) : "Beispiel-Testmails konnten nicht angelegt werden.";
                    MessageBox.Show(this, err, "Beispiel-Testmails", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                if (res.ExecutedActions.Count > 0) {
                    string msg = String.Join("\r\n", res.ExecutedActions.ToArray());
                    SetStatus(msg);
                    MessageBox.Show(this, msg, "Beispiel-Testmails", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            } catch (Exception ex) {
                MessageBox.Show(this, "Die Beispiel-Testmails konnten nicht angelegt werden:\r\n" + ex.Message, "Beispiel-Testmails", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void OnSaveSampleInvoicesClick(object sender, EventArgs e) {
            using (var dialog = new FolderBrowserDialog()) {
                dialog.Description = "Lokalen Zielordner für Beispielrechnungen wählen";
                dialog.ShowNewFolderButton = true;
                if (dialog.ShowDialog(this) != DialogResult.OK || String.IsNullOrWhiteSpace(dialog.SelectedPath)) return;
                try {
                    string[] savedPaths = SampleInvoices.SaveSamplesToFolder(dialog.SelectedPath);
                    var names = new List<string>(savedPaths.Length);
                    for (int i = 0; i < savedPaths.Length; i++) {
                        names.Add(Path.GetFileName(savedPaths[i]));
                    }
                    SetStatus("Beispielrechnungen gespeichert: " + String.Join(", ", names.ToArray()));
                    MessageBox.Show(
                        this,
                        "Synthetische Beispielrechnungen gespeichert (keine Überschreibung):\r\n\r\n• " + String.Join("\r\n• ", names.ToArray()),
                        "Beispielrechnungen",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                } catch (Exception ex) {
                    MessageBox.Show(
                        this,
                        "Die Beispielrechnungen konnten nicht gespeichert werden:\r\n" + ex.Message,
                        "Beispielrechnungen",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                }
            }
        }

        // --- Nested Mailbox Profile Editor Dialog ---
        private sealed class MailboxProfileEditorDialog : Form {
            private readonly List<OutlookMailboxInfo> _mailboxes;
            private readonly string _defaultDatevAddress;
            private readonly Func<FolderPickResult> _pickFolder;

            private readonly TextBox _nameText;
            private readonly CheckBox _allMailboxesCheck;
            private readonly ComboBox _mailboxCombo;
            private readonly TextBox _recipientFilterText;
            private readonly CheckBox _autoMonitorCheck;

            private readonly CaseActionsEditorPanel _validEditor;
            private readonly CaseActionsEditorPanel _invalidEditor;
            private readonly CaseActionsEditorPanel _otherEditor;

            private readonly Font _boldFont;
            private readonly MailboxProfile _workingCopy;

            internal MailboxProfile ResultProfile { get; private set; }

            internal MailboxProfileEditorDialog(
                MailboxProfile profile,
                IList<OutlookMailboxInfo> mailboxes,
                string defaultDatevAddress,
                Func<FolderPickResult> pickFolder) {
                _workingCopy = profile != null ? profile.Clone() : new MailboxProfile();
                _workingCopy.EnsureDefaults();
                if (String.IsNullOrWhiteSpace(_workingCopy.Id)) {
                    _workingCopy.Id = Guid.NewGuid().ToString("N");
                }
                _defaultDatevAddress = defaultDatevAddress ?? "";
                _pickFolder = pickFolder;
                _mailboxes = new List<OutlookMailboxInfo>();
                if (mailboxes != null) {
                    for (int i = 0; i < mailboxes.Count; i++) {
                        if (mailboxes[i] != null) _mailboxes.Add(mailboxes[i]);
                    }
                }

                SuspendLayout();
                Text = "Postfach-Profil bearbeiten";
                StartPosition = FormStartPosition.CenterParent;
                MinimumSize = new Size(760, 620);
                Size = new Size(840, 700);
                WindowBranding.Apply(this);
                _boldFont = new Font(Font.FontFamily, Font.Size, FontStyle.Bold);

                var root = new TableLayoutPanel();
                root.Dock = DockStyle.Fill;
                root.ColumnCount = 1;
                root.RowCount = 4;
                root.Padding = new Padding(16, 14, 16, 12);
                root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
                root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

                // Metadata grid
                var metaGrid = CreateFormGrid();
                int mRow = 0;

                var nameLbl = new Label();
                nameLbl.Text = "Profilname:";
                nameLbl.AutoSize = true;
                nameLbl.Anchor = AnchorStyles.Left;
                nameLbl.Margin = new Padding(0, 5, 10, 5);
                _nameText = new TextBox();
                _nameText.Text = _workingCopy.Name;
                _nameText.Anchor = AnchorStyles.Left | AnchorStyles.Right;
                _nameText.Margin = new Padding(0, 2, 0, 5);
                _nameText.AccessibleName = "Profilname";
                metaGrid.Controls.Add(nameLbl, 0, mRow);
                metaGrid.Controls.Add(_nameText, 1, mRow++);

                _allMailboxesCheck = new CheckBox();
                _allMailboxesCheck.Text = "Posteingänge aller Postfächer";
                _allMailboxesCheck.AutoSize = true;
                _allMailboxesCheck.Checked = _workingCopy.AllMailboxes || _mailboxes.Count == 0;
                _allMailboxesCheck.Margin = new Padding(0, 2, 0, 4);
                _allMailboxesCheck.CheckedChanged += OnScopeChanged;
                metaGrid.Controls.Add(_allMailboxesCheck, 0, mRow++);
                metaGrid.SetColumnSpan(_allMailboxesCheck, 2);

                var mbLbl = new Label();
                mbLbl.Text = "Outlook-Postfach:";
                mbLbl.AutoSize = true;
                mbLbl.Anchor = AnchorStyles.Left;
                mbLbl.Margin = new Padding(0, 5, 10, 5);
                _mailboxCombo = new ComboBox();
                _mailboxCombo.DropDownStyle = ComboBoxStyle.DropDownList;
                _mailboxCombo.Anchor = AnchorStyles.Left | AnchorStyles.Right;
                _mailboxCombo.Margin = new Padding(0, 2, 0, 5);
                _mailboxCombo.AccessibleName = "Outlook-Postfach";
                int selectedIdx = 0;
                for (int i = 0; i < _mailboxes.Count; i++) {
                    _mailboxCombo.Items.Add(_mailboxes[i]);
                    if ((!String.IsNullOrEmpty(_workingCopy.StoreId) &&
                        String.Equals(_mailboxes[i].StoreId, _workingCopy.StoreId, StringComparison.OrdinalIgnoreCase)) ||
                        (!String.IsNullOrEmpty(_workingCopy.AccountSmtp) &&
                        String.Equals(_mailboxes[i].SmtpAddress, _workingCopy.AccountSmtp, StringComparison.OrdinalIgnoreCase))) {
                        selectedIdx = i;
                    }
                }
                if (_mailboxes.Count > 0) {
                    _mailboxCombo.SelectedIndex = selectedIdx;
                } else {
                    _mailboxCombo.Items.Add("(Keine Outlook-Postfächer erkannt)");
                    _mailboxCombo.SelectedIndex = 0;
                    _mailboxCombo.Enabled = false;
                }
                metaGrid.Controls.Add(mbLbl, 0, mRow);
                metaGrid.Controls.Add(_mailboxCombo, 1, mRow++);

                var filterLbl = new Label();
                filterLbl.Text = "Empfängerfilter:";
                filterLbl.AutoSize = true;
                filterLbl.Anchor = AnchorStyles.Left;
                filterLbl.Margin = new Padding(0, 5, 10, 5);
                _recipientFilterText = new TextBox();
                _recipientFilterText.Text = _workingCopy.RecipientAddressFilter;
                _recipientFilterText.Anchor = AnchorStyles.Left | AnchorStyles.Right;
                _recipientFilterText.Margin = new Padding(0, 2, 0, 8);
                _recipientFilterText.AccessibleName = "Empfängerfilter";
                metaGrid.Controls.Add(filterLbl, 0, mRow);
                metaGrid.Controls.Add(_recipientFilterText, 1, mRow++);

                // Monitoring safety panel
                var safetyPanel = new Panel();
                safetyPanel.Dock = DockStyle.Fill;
                safetyPanel.AutoSize = true;
                safetyPanel.AutoSizeMode = AutoSizeMode.GrowAndShrink;
                safetyPanel.Padding = new Padding(12, 8, 12, 8);
                safetyPanel.Margin = new Padding(0, 0, 0, 10);
                safetyPanel.BorderStyle = BorderStyle.FixedSingle;
                safetyPanel.BackColor = SystemInformation.HighContrast ? SystemColors.Control : WindowBranding.AccentSoft;

                var safetyStack = new TableLayoutPanel();
                safetyStack.ColumnCount = 1;
                safetyStack.RowCount = 2;
                safetyStack.Dock = DockStyle.Fill;
                safetyStack.AutoSize = true;

                _autoMonitorCheck = new CheckBox();
                _autoMonitorCheck.Text = "Neue E-Mails automatisch verarbeiten (Überwachung aktivieren)";
                _autoMonitorCheck.Font = _boldFont;
                _autoMonitorCheck.AutoSize = true;
                _autoMonitorCheck.Checked = _workingCopy.AutomaticMonitoring;

                var safetyNote = new Label();
                safetyNote.Text = "Sicherheitshinweis: Bei aktiver Automatik werden neu eingehende E-Mails dieses Postfachs ohne Rückfrage lokal geprüft und gemäß den untenstehenden Aktionen bearbeitet.";
                safetyNote.AutoSize = true;
                safetyNote.MaximumSize = new Size(760, 0);
                safetyNote.Margin = new Padding(22, 2, 0, 0);
                safetyNote.ForeColor = SystemInformation.HighContrast ? SystemColors.ControlText : WindowBranding.Ink;

                safetyStack.Controls.Add(_autoMonitorCheck, 0, 0);
                safetyStack.Controls.Add(safetyNote, 0, 1);
                safetyPanel.Controls.Add(safetyStack);

                // 3-way tabs
                var tabs = new TabControl();
                tabs.Dock = DockStyle.Fill;
                tabs.Margin = new Padding(0, 0, 0, 10);

                _validEditor = new CaseActionsEditorPanel(_workingCopy.ValidActions, true, _defaultDatevAddress, _pickFolder);
                _invalidEditor = new CaseActionsEditorPanel(_workingCopy.InvalidActions, true, _defaultDatevAddress, _pickFolder);
                _otherEditor = new CaseActionsEditorPanel(_workingCopy.NoInvoiceActions, false, _defaultDatevAddress, _pickFolder);

                var validTab = new TabPage("Gültige");
                validTab.UseVisualStyleBackColor = false;
                validTab.BackColor = WindowBranding.Surface;
                validTab.Controls.Add(_validEditor);

                var invalidTab = new TabPage("Fehlerhafte");
                invalidTab.UseVisualStyleBackColor = false;
                invalidTab.BackColor = WindowBranding.Surface;
                invalidTab.Controls.Add(_invalidEditor);

                var otherTab = new TabPage("Sonstige");
                otherTab.UseVisualStyleBackColor = false;
                otherTab.BackColor = WindowBranding.Surface;
                otherTab.Controls.Add(_otherEditor);

                tabs.TabPages.Add(validTab);
                tabs.TabPages.Add(invalidTab);
                tabs.TabPages.Add(otherTab);

                // Footer buttons
                var footer = new FlowLayoutPanel();
                footer.FlowDirection = FlowDirection.RightToLeft;
                footer.Dock = DockStyle.Fill;
                footer.AutoSize = true;
                footer.Margin = new Padding(0);

                var okBtn = new Button();
                okBtn.Text = "Übernehmen";
                okBtn.AutoSize = true;
                okBtn.MinimumSize = new Size(116, 30);
                okBtn.Margin = new Padding(8, 0, 0, 0);
                okBtn.Click += OnOkClick;
                WindowBranding.StyleButton(okBtn, true);

                var cancelBtn = new Button();
                cancelBtn.Text = "Abbrechen";
                cancelBtn.DialogResult = DialogResult.Cancel;
                cancelBtn.AutoSize = true;
                cancelBtn.MinimumSize = new Size(96, 30);
                cancelBtn.Margin = new Padding(0);
                WindowBranding.StyleButton(cancelBtn, false);

                footer.Controls.Add(okBtn);
                footer.Controls.Add(cancelBtn);

                root.Controls.Add(metaGrid, 0, 0);
                root.Controls.Add(safetyPanel, 0, 1);
                root.Controls.Add(tabs, 0, 2);
                root.Controls.Add(footer, 0, 3);
                Controls.Add(root);

                AcceptButton = okBtn;
                CancelButton = cancelBtn;

                UpdateScopeState();
                ResumeLayout(false);
                PerformLayout();
            }

            protected override void Dispose(bool disposing) {
                if (disposing && _boldFont != null) {
                    _boldFont.Dispose();
                }
                base.Dispose(disposing);
            }

            private void OnScopeChanged(object sender, EventArgs e) {
                UpdateScopeState();
            }

            private void UpdateScopeState() {
                if (_mailboxCombo == null) return;
                _mailboxCombo.Enabled = !_allMailboxesCheck.Checked && _mailboxes.Count > 0;
            }

            private void OnOkClick(object sender, EventArgs e) {
                if (String.IsNullOrWhiteSpace(_nameText.Text)) {
                    MessageBox.Show(this, "Bitte geben Sie einen Profilnamen an.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    _nameText.Focus();
                    return;
                }

                var updated = _workingCopy.Clone();
                updated.Name = _nameText.Text.Trim();
                updated.RecipientAddressFilter = _recipientFilterText.Text.Trim();
                updated.AutomaticMonitoring = _autoMonitorCheck.Checked;
                updated.AllMailboxes = _allMailboxesCheck.Checked || _mailboxes.Count == 0;
                if (updated.AllMailboxes) {
                    updated.StoreId = "";
                    updated.AccountSmtp = "";
                } else {
                    OutlookMailboxInfo mb = _mailboxCombo.SelectedItem as OutlookMailboxInfo;
                    if (mb != null) {
                        updated.StoreId = mb.StoreId ?? "";
                        updated.AccountSmtp = mb.SmtpAddress ?? "";
                    }
                }

                updated.ValidActions = _validEditor.BuildActions();
                updated.InvalidActions = _invalidEditor.BuildActions();
                updated.NoInvoiceActions = _otherEditor.BuildActions();
                updated.EnsureDefaults();

                ResultProfile = updated;
                DialogResult = DialogResult.OK;
                Close();
            }
        }

        // --- Reusable 3-Way CaseActions Editor Panel ---
        private sealed class CaseActionsEditorPanel : Panel {
            private readonly bool _showInvoiceSection;
            private readonly string _defaultDatevAddress;
            private readonly Func<FolderPickResult> _pickFolder;

            private CheckBox _saveInvoiceCheck;
            private TextBox _invoiceFolderText;
            private Button _invoiceBrowseBtn;
            private PlaceholderEditorControl _invoicePlaceholders;
            private CheckBox _saveReportPdfCheck;
            private CheckBox _saveVizPdfCheck;
            private CheckBox _saveZugferdXmlCheck;

            private CheckBox _saveMailCheck;
            private TextBox _mailFolderText;
            private Button _mailBrowseBtn;
            private PlaceholderEditorControl _mailPlaceholders;
            private CheckBox _saveAsMsgCheck;
            private CheckBox _saveAsPdfCheck;
            private CheckBox _embedAttachmentsCheck;

            private CheckBox _assignCategoryCheck;
            private TextBox _categoryNameText;
            private CheckBox _moveCheck;
            private TextBox _movePathText;
            private Button _movePickBtn;
            private Button _moveClearBtn;
            private string _moveEntryId;
            private string _moveStoreId;
            private CheckBox _writeResultCheck;
            private CheckBox _writeResultDetailsCheck;

            private CheckBox _forwardCheck;
            private CheckBox _forwardToDatevCheck;
            private TextBox _forwardAddressText;
            private CheckBox _notifyCheck;
            private TextBox _notifyAddressText;
            private CheckBox _notifyReportsCheck;

            private bool _initializing;

            internal CaseActionsEditorPanel(
                CaseActions source,
                bool showInvoiceSection,
                string defaultDatevAddress,
                Func<FolderPickResult> pickFolder) {
                _initializing = true;
                CaseActions actions = source != null ? source.Clone() : new CaseActions();
                actions.EnsureDefaults();
                _showInvoiceSection = showInvoiceSection;
                _defaultDatevAddress = defaultDatevAddress ?? "";
                _pickFolder = pickFolder;
                _moveEntryId = actions.MoveTargetEntryId;
                _moveStoreId = actions.MoveTargetStoreId;

                Dock = DockStyle.Fill;
                AutoScroll = true;
                Padding = new Padding(12, 10, 14, 10);
                BackColor = WindowBranding.Surface;

                var stack = new TableLayoutPanel();
                stack.ColumnCount = 1;
                stack.Dock = DockStyle.Top;
                stack.AutoSize = true;
                stack.AutoSizeMode = AutoSizeMode.GrowAndShrink;

                int sRow = 0;

                if (_showInvoiceSection) {
                    var invGroup = new GroupBox();
                    invGroup.Text = "Rechnung ablegen";
                    invGroup.Dock = DockStyle.Top;
                    invGroup.AutoSize = true;
                    invGroup.Padding = new Padding(12, 8, 12, 10);
                    invGroup.Margin = new Padding(0, 0, 0, 10);

                    var invStack = new TableLayoutPanel();
                    invStack.ColumnCount = 1;
                    invStack.Dock = DockStyle.Top;
                    invStack.AutoSize = true;

                    _saveInvoiceCheck = new CheckBox();
                    _saveInvoiceCheck.Text = "Originalrechnung speichern";
                    _saveInvoiceCheck.AutoSize = true;
                    _saveInvoiceCheck.Checked = actions.SaveInvoice.Enabled;
                    _saveInvoiceCheck.CheckedChanged += OnStateChanged;

                    Control invFolderRow = CreateFolderRow(out _invoiceFolderText, out _invoiceBrowseBtn, actions.SaveInvoice.FolderPath, "Ordner für Rechnungsablage", OnBrowseInvoiceFolder);
                    _invoiceFolderText.TextChanged += OnInvoiceFolderChanged;

                    _invoicePlaceholders = new PlaceholderEditorControl();
                    _invoicePlaceholders.BaseFolder = actions.SaveInvoice.FolderPath;
                    _invoicePlaceholders.SubFolderPattern = actions.SaveInvoice.SubFolderPattern;
                    _invoicePlaceholders.FileNamePattern = actions.SaveInvoice.FileNamePattern;
                    _invoicePlaceholders.Extension = ".xml";
                    _invoicePlaceholders.Dock = DockStyle.Top;

                    var invExtras = new FlowLayoutPanel();
                    invExtras.AutoSize = true;
                    invExtras.WrapContents = true;

                    _saveReportPdfCheck = new CheckBox();
                    _saveReportPdfCheck.Text = "Prüfbericht (PDF)";
                    _saveReportPdfCheck.AutoSize = true;
                    _saveReportPdfCheck.Checked = actions.SaveInvoice.SaveValidationReportPdf;
                    _saveReportPdfCheck.Margin = new Padding(0, 2, 14, 2);

                    _saveVizPdfCheck = new CheckBox();
                    _saveVizPdfCheck.Text = "Datenvisualisierung (PDF)";
                    _saveVizPdfCheck.AutoSize = true;
                    _saveVizPdfCheck.Checked = actions.SaveInvoice.SaveDataVisualizationPdf;
                    _saveVizPdfCheck.Margin = new Padding(0, 2, 14, 2);

                    _saveZugferdXmlCheck = new CheckBox();
                    _saveZugferdXmlCheck.Text = "Eingebettetes ZUGFeRD-XML";
                    _saveZugferdXmlCheck.AutoSize = true;
                    _saveZugferdXmlCheck.Checked = actions.SaveInvoice.SaveEmbeddedZugferdXml;
                    _saveZugferdXmlCheck.Margin = new Padding(0, 2, 0, 2);

                    invExtras.Controls.Add(_saveReportPdfCheck);
                    invExtras.Controls.Add(_saveVizPdfCheck);
                    invExtras.Controls.Add(_saveZugferdXmlCheck);

                    invStack.Controls.Add(_saveInvoiceCheck, 0, 0);
                    invStack.Controls.Add(invFolderRow, 0, 1);
                    invStack.Controls.Add(_invoicePlaceholders, 0, 2);
                    invStack.Controls.Add(invExtras, 0, 3);
                    invGroup.Controls.Add(invStack);
                    stack.Controls.Add(invGroup, 0, sRow++);
                }

                // Mail storage group
                var mailGroup = new GroupBox();
                mailGroup.Text = "E-Mail ablegen";
                mailGroup.Dock = DockStyle.Top;
                mailGroup.AutoSize = true;
                mailGroup.Padding = new Padding(12, 8, 12, 10);
                mailGroup.Margin = new Padding(0, 0, 0, 10);

                var mailStack = new TableLayoutPanel();
                mailStack.ColumnCount = 1;
                mailStack.Dock = DockStyle.Top;
                mailStack.AutoSize = true;

                _saveMailCheck = new CheckBox();
                _saveMailCheck.Text = "E-Mail lokal speichern";
                _saveMailCheck.AutoSize = true;
                _saveMailCheck.Checked = actions.SaveMail.Enabled;
                _saveMailCheck.CheckedChanged += OnStateChanged;

                Control mailFolderRow = CreateFolderRow(out _mailFolderText, out _mailBrowseBtn, actions.SaveMail.FolderPath, "Ordner für E-Mail-Ablage", OnBrowseMailFolder);
                _mailFolderText.TextChanged += OnMailFolderChanged;

                _mailPlaceholders = new PlaceholderEditorControl();
                _mailPlaceholders.BaseFolder = actions.SaveMail.FolderPath;
                _mailPlaceholders.SubFolderPattern = actions.SaveMail.SubFolderPattern;
                _mailPlaceholders.FileNamePattern = actions.SaveMail.FileNamePattern;
                _mailPlaceholders.Extension = actions.SaveMail.SaveAsMsg ? ".msg" : ".pdf";
                _mailPlaceholders.Dock = DockStyle.Top;

                var mailFormats = new FlowLayoutPanel();
                mailFormats.AutoSize = true;
                mailFormats.WrapContents = true;

                _saveAsMsgCheck = new CheckBox();
                _saveAsMsgCheck.Text = "Als MSG speichern";
                _saveAsMsgCheck.AutoSize = true;
                _saveAsMsgCheck.Checked = actions.SaveMail.SaveAsMsg;
                _saveAsMsgCheck.Margin = new Padding(0, 2, 14, 2);
                _saveAsMsgCheck.CheckedChanged += OnMailFormatChanged;

                _saveAsPdfCheck = new CheckBox();
                _saveAsPdfCheck.Text = "Als PDF speichern";
                _saveAsPdfCheck.AutoSize = true;
                _saveAsPdfCheck.Checked = actions.SaveMail.SaveAsPdf;
                _saveAsPdfCheck.Margin = new Padding(0, 2, 14, 2);
                _saveAsPdfCheck.CheckedChanged += OnMailFormatChanged;

                _embedAttachmentsCheck = new CheckBox();
                _embedAttachmentsCheck.Text = "Anhänge in PDF einbetten";
                _embedAttachmentsCheck.AutoSize = true;
                _embedAttachmentsCheck.Checked = actions.SaveMail.EmbedAttachmentsInPdf;
                _embedAttachmentsCheck.Margin = new Padding(0, 2, 0, 2);

                mailFormats.Controls.Add(_saveAsMsgCheck);
                mailFormats.Controls.Add(_saveAsPdfCheck);
                mailFormats.Controls.Add(_embedAttachmentsCheck);

                mailStack.Controls.Add(_saveMailCheck, 0, 0);
                mailStack.Controls.Add(mailFolderRow, 0, 1);
                mailStack.Controls.Add(_mailPlaceholders, 0, 2);
                mailStack.Controls.Add(mailFormats, 0, 3);
                mailGroup.Controls.Add(mailStack);
                stack.Controls.Add(mailGroup, 0, sRow++);

                // Outlook actions group
                var outlookGroup = new GroupBox();
                outlookGroup.Text = "Outlook-Aktionen";
                outlookGroup.Dock = DockStyle.Top;
                outlookGroup.AutoSize = true;
                outlookGroup.Padding = new Padding(12, 8, 12, 10);
                outlookGroup.Margin = new Padding(0, 0, 0, 10);

                var oGrid = CreateFormGrid();
                int oRow = 0;

                _assignCategoryCheck = new CheckBox();
                _assignCategoryCheck.Text = "Kategorie zuweisen:";
                _assignCategoryCheck.AutoSize = true;
                _assignCategoryCheck.Anchor = AnchorStyles.Left;
                _assignCategoryCheck.Checked = actions.AssignCategory;
                _assignCategoryCheck.CheckedChanged += OnStateChanged;

                _categoryNameText = new TextBox();
                _categoryNameText.Text = actions.CategoryName;
                _categoryNameText.Anchor = AnchorStyles.Left | AnchorStyles.Right;
                _categoryNameText.Margin = new Padding(0, 2, 0, 4);
                _categoryNameText.AccessibleName = "Kategoriename";

                oGrid.Controls.Add(_assignCategoryCheck, 0, oRow);
                oGrid.Controls.Add(_categoryNameText, 1, oRow++);

                _moveCheck = new CheckBox();
                _moveCheck.Text = "In Outlook-Ordner verschieben:";
                _moveCheck.AutoSize = true;
                _moveCheck.Anchor = AnchorStyles.Left;
                _moveCheck.Checked = actions.MoveToOutlookFolder;
                _moveCheck.CheckedChanged += OnStateChanged;

                var moveRow = new TableLayoutPanel();
                moveRow.ColumnCount = 3;
                moveRow.RowCount = 1;
                moveRow.Dock = DockStyle.Fill;
                moveRow.AutoSize = true;
                moveRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
                moveRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
                moveRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

                _movePathText = new TextBox();
                _movePathText.ReadOnly = true;
                _movePathText.Text = actions.MoveTargetFolderPath;
                _movePathText.Anchor = AnchorStyles.Left | AnchorStyles.Right;
                _movePathText.Margin = new Padding(0, 2, 6, 2);
                _movePathText.AccessibleName = "Outlook-Zielordner";

                _movePickBtn = new Button();
                _movePickBtn.Text = "Ordner wählen …";
                _movePickBtn.AutoSize = true;
                _movePickBtn.Margin = new Padding(0, 0, 4, 0);
                _movePickBtn.Click += OnPickOutlookFolderClick;
                WindowBranding.StyleButton(_movePickBtn, false);

                _moveClearBtn = new Button();
                _moveClearBtn.Text = "Leeren";
                _moveClearBtn.AutoSize = true;
                _moveClearBtn.Margin = new Padding(0);
                _moveClearBtn.Click += OnClearOutlookFolderClick;
                WindowBranding.StyleButton(_moveClearBtn, false);

                moveRow.Controls.Add(_movePathText, 0, 0);
                moveRow.Controls.Add(_movePickBtn, 1, 0);
                moveRow.Controls.Add(_moveClearBtn, 2, 0);

                oGrid.Controls.Add(_moveCheck, 0, oRow);
                oGrid.Controls.Add(moveRow, 1, oRow++);

                _writeResultCheck = new CheckBox();
                _writeResultCheck.Text = "Prüfvermerk in E-Mail schreiben";
                _writeResultCheck.AutoSize = true;
                _writeResultCheck.Checked = actions.WriteResultToMail;
                _writeResultCheck.Margin = new Padding(0, 4, 0, 2);
                _writeResultCheck.CheckedChanged += OnStateChanged;

                _writeResultDetailsCheck = new CheckBox();
                _writeResultDetailsCheck.Text = "Mit Details (signierte/verschlüsselte E-Mails bleiben unverändert)";
                _writeResultDetailsCheck.AutoSize = true;
                _writeResultDetailsCheck.Checked = actions.WriteResultWithDetails;
                _writeResultDetailsCheck.Margin = new Padding(0, 4, 0, 2);

                oGrid.Controls.Add(_writeResultCheck, 0, oRow);
                oGrid.Controls.Add(_writeResultDetailsCheck, 1, oRow++);

                outlookGroup.Controls.Add(oGrid);
                stack.Controls.Add(outlookGroup, 0, sRow++);

                // Forward & notify group
                var commGroup = new GroupBox();
                commGroup.Text = "Weiterleitung & Benachrichtigung";
                commGroup.Dock = DockStyle.Top;
                commGroup.AutoSize = true;
                commGroup.Padding = new Padding(12, 8, 12, 10);

                var cGrid = CreateFormGrid();
                int cRow = 0;

                _forwardCheck = new CheckBox();
                _forwardCheck.Text = "E-Mail weiterleiten";
                _forwardCheck.AutoSize = true;
                _forwardCheck.Anchor = AnchorStyles.Left;
                _forwardCheck.Checked = actions.ForwardMail;
                _forwardCheck.CheckedChanged += OnStateChanged;

                _forwardToDatevCheck = new CheckBox();
                _forwardToDatevCheck.Text = "An globale DATEV-Adresse senden";
                _forwardToDatevCheck.AutoSize = true;
                _forwardToDatevCheck.Checked = actions.ForwardToDatev;
                _forwardToDatevCheck.CheckedChanged += OnStateChanged;

                cGrid.Controls.Add(_forwardCheck, 0, cRow);
                cGrid.Controls.Add(_forwardToDatevCheck, 1, cRow++);

                var fwdAddrLbl = new Label();
                fwdAddrLbl.Text = "Weiterleitungsadresse:";
                fwdAddrLbl.AutoSize = true;
                fwdAddrLbl.Anchor = AnchorStyles.Left;
                fwdAddrLbl.Margin = new Padding(22, 4, 8, 4);

                _forwardAddressText = new TextBox();
                _forwardAddressText.Text = actions.ForwardAddress;
                _forwardAddressText.Anchor = AnchorStyles.Left | AnchorStyles.Right;
                _forwardAddressText.Margin = new Padding(0, 2, 0, 6);
                _forwardAddressText.AccessibleName = "Weiterleitungsadresse";

                cGrid.Controls.Add(fwdAddrLbl, 0, cRow);
                cGrid.Controls.Add(_forwardAddressText, 1, cRow++);

                _notifyCheck = new CheckBox();
                _notifyCheck.Text = "Benachrichtigung senden an:";
                _notifyCheck.AutoSize = true;
                _notifyCheck.Anchor = AnchorStyles.Left;
                _notifyCheck.Checked = actions.SendNotification;
                _notifyCheck.CheckedChanged += OnStateChanged;

                _notifyAddressText = new TextBox();
                _notifyAddressText.Text = actions.NotificationAddress;
                _notifyAddressText.Anchor = AnchorStyles.Left | AnchorStyles.Right;
                _notifyAddressText.Margin = new Padding(0, 2, 0, 4);
                _notifyAddressText.AccessibleName = "Benachrichtigungsadresse";

                cGrid.Controls.Add(_notifyCheck, 0, cRow);
                cGrid.Controls.Add(_notifyAddressText, 1, cRow++);

                _notifyReportsCheck = new CheckBox();
                _notifyReportsCheck.Text = "Prüfberichte an Benachrichtigung anhängen";
                _notifyReportsCheck.AutoSize = true;
                _notifyReportsCheck.Checked = actions.NotificationWithReports;
                _notifyReportsCheck.Margin = new Padding(22, 2, 0, 2);

                cGrid.Controls.Add(_notifyReportsCheck, 0, cRow++);
                cGrid.SetColumnSpan(_notifyReportsCheck, 2);

                commGroup.Controls.Add(cGrid);
                stack.Controls.Add(commGroup, 0, sRow++);

                Controls.Add(stack);
                _initializing = false;
                UpdateEnabledStates();
            }

            internal CaseActions BuildActions() {
                var a = new CaseActions();
                if (_showInvoiceSection) {
                    a.SaveInvoice.Enabled = _saveInvoiceCheck.Checked;
                    a.SaveInvoice.FolderPath = _invoiceFolderText.Text.Trim();
                    a.SaveInvoice.SubFolderPattern = _invoicePlaceholders.SubFolderPattern.Trim();
                    a.SaveInvoice.FileNamePattern = _invoicePlaceholders.FileNamePattern.Trim();
                    a.SaveInvoice.SaveValidationReportPdf = _saveReportPdfCheck.Checked;
                    a.SaveInvoice.SaveDataVisualizationPdf = _saveVizPdfCheck.Checked;
                    a.SaveInvoice.SaveEmbeddedZugferdXml = _saveZugferdXmlCheck.Checked;
                }
                a.SaveMail.Enabled = _saveMailCheck.Checked;
                a.SaveMail.FolderPath = _mailFolderText.Text.Trim();
                a.SaveMail.SubFolderPattern = _mailPlaceholders.SubFolderPattern.Trim();
                a.SaveMail.FileNamePattern = _mailPlaceholders.FileNamePattern.Trim();
                a.SaveMail.SaveAsMsg = _saveAsMsgCheck.Checked;
                a.SaveMail.SaveAsPdf = _saveAsPdfCheck.Checked;
                a.SaveMail.EmbedAttachmentsInPdf = _embedAttachmentsCheck.Checked;

                a.AssignCategory = _assignCategoryCheck.Checked;
                a.CategoryName = _categoryNameText.Text.Trim();
                a.MoveToOutlookFolder = _moveCheck.Checked;
                a.MoveTargetFolderPath = _movePathText.Text.Trim();
                a.MoveTargetEntryId = _moveEntryId ?? "";
                a.MoveTargetStoreId = _moveStoreId ?? "";
                a.WriteResultToMail = _writeResultCheck.Checked;
                a.WriteResultWithDetails = _writeResultDetailsCheck.Checked;

                a.ForwardMail = _forwardCheck.Checked;
                a.ForwardToDatev = _forwardToDatevCheck.Checked;
                a.ForwardAddress = _forwardAddressText.Text.Trim();
                a.SendNotification = _notifyCheck.Checked;
                a.NotificationAddress = _notifyAddressText.Text.Trim();
                a.NotificationWithReports = _notifyReportsCheck.Checked;
                a.EnsureDefaults();
                return a;
            }

            private static Control CreateFolderRow(out TextBox folderText, out Button browseBtn, string initial, string accessibleName, EventHandler onBrowse) {
                var row = new TableLayoutPanel();
                row.ColumnCount = 3;
                row.RowCount = 1;
                row.Dock = DockStyle.Top;
                row.AutoSize = true;
                row.Margin = new Padding(0, 2, 0, 4);
                row.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 108F));
                row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
                row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

                var lbl = new Label();
                lbl.Text = "Zielordner:";
                lbl.AutoSize = true;
                lbl.Anchor = AnchorStyles.Left;
                lbl.Margin = new Padding(0, 5, 8, 5);

                folderText = new TextBox();
                folderText.Text = initial ?? "";
                folderText.Anchor = AnchorStyles.Left | AnchorStyles.Right;
                folderText.Margin = new Padding(0, 2, 6, 2);
                folderText.AccessibleName = accessibleName;

                browseBtn = new Button();
                browseBtn.Text = "Ordner …";
                browseBtn.AutoSize = true;
                browseBtn.Margin = new Padding(0);
                browseBtn.Click += onBrowse;
                WindowBranding.StyleButton(browseBtn, false);

                row.Controls.Add(lbl, 0, 0);
                row.Controls.Add(folderText, 1, 0);
                row.Controls.Add(browseBtn, 2, 0);
                return row;
            }

            private void UpdateEnabledStates() {
                if (_initializing) return;
                if (_showInvoiceSection) {
                    bool inv = _saveInvoiceCheck.Checked;
                    _invoiceFolderText.Enabled = inv;
                    _invoiceBrowseBtn.Enabled = inv;
                    _invoicePlaceholders.Enabled = inv;
                    _saveReportPdfCheck.Enabled = inv;
                    _saveVizPdfCheck.Enabled = inv;
                    _saveZugferdXmlCheck.Enabled = inv;
                }

                bool mail = _saveMailCheck.Checked;
                _mailFolderText.Enabled = mail;
                _mailBrowseBtn.Enabled = mail;
                _mailPlaceholders.Enabled = mail;
                _saveAsMsgCheck.Enabled = mail;
                _saveAsPdfCheck.Enabled = mail;
                _embedAttachmentsCheck.Enabled = mail && _saveAsPdfCheck.Checked;

                _categoryNameText.Enabled = _assignCategoryCheck.Checked;
                _movePathText.Enabled = _moveCheck.Checked;
                _movePickBtn.Enabled = _moveCheck.Checked;
                _moveClearBtn.Enabled = _moveCheck.Checked;
                _writeResultDetailsCheck.Enabled = _writeResultCheck.Checked;

                bool fwd = _forwardCheck.Checked;
                _forwardToDatevCheck.Enabled = fwd;
                _forwardAddressText.Enabled = fwd && !_forwardToDatevCheck.Checked;
                if (fwd && _forwardToDatevCheck.Checked && String.IsNullOrWhiteSpace(_forwardAddressText.Text) && !String.IsNullOrWhiteSpace(_defaultDatevAddress)) {
                    _forwardAddressText.Text = _defaultDatevAddress;
                }

                bool notify = _notifyCheck.Checked;
                _notifyAddressText.Enabled = notify;
                _notifyReportsCheck.Enabled = notify;
            }

            private void OnStateChanged(object sender, EventArgs e) {
                UpdateEnabledStates();
            }

            private void OnMailFormatChanged(object sender, EventArgs e) {
                _mailPlaceholders.Extension = _saveAsMsgCheck.Checked ? ".msg" : ".pdf";
                UpdateEnabledStates();
            }

            private void OnInvoiceFolderChanged(object sender, EventArgs e) {
                _invoicePlaceholders.BaseFolder = _invoiceFolderText.Text.Trim();
            }

            private void OnMailFolderChanged(object sender, EventArgs e) {
                _mailPlaceholders.BaseFolder = _mailFolderText.Text.Trim();
            }

            private void BrowseInto(TextBox target, string description) {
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

            private void OnBrowseInvoiceFolder(object sender, EventArgs e) {
                BrowseInto(_invoiceFolderText, "Zielordner für Rechnungsablage wählen");
            }

            private void OnBrowseMailFolder(object sender, EventArgs e) {
                BrowseInto(_mailFolderText, "Zielordner für E-Mail-Ablage wählen");
            }

            private void OnPickOutlookFolderClick(object sender, EventArgs e) {
                if (_pickFolder == null) {
                    MessageBox.Show(
                        this,
                        "Die Auswahl von Outlook-Ordnern steht nur direkt innerhalb von Outlook zur Verfügung.",
                        "Outlook-Ordner",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                    return;
                }
                FolderPickResult picked = _pickFolder();
                if (picked == null || picked.Cancelled || String.IsNullOrWhiteSpace(picked.EntryId)) return;
                _movePathText.Text = picked.FolderPath ?? "";
                _moveEntryId = picked.EntryId;
                _moveStoreId = picked.StoreId ?? "";
            }

            private void OnClearOutlookFolderClick(object sender, EventArgs e) {
                _movePathText.Text = "";
                _moveEntryId = "";
                _moveStoreId = "";
            }
        }
    }
}
