using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using Microsoft.Win32;

namespace EInvoiceViewer.OutlookClassic {
    /// <summary>
    /// Outlook PIA OlFormRegionMode values (no Office interop DLL required).
    /// </summary>
    [ComVisible(true)]
    public enum OlFormRegionMode {
        olFormRegionRead = 0,
        olFormRegionCompose = 1,
        olFormRegionPreview = 2
    }

    /// <summary>
    /// Outlook PIA OlFormRegionSize values (no Office interop DLL required).
    /// </summary>
    [ComVisible(true)]
    public enum OlFormRegionSize {
        olFormRegionTypeSeparate = 0,
        olFormRegionTypeAdjoining = 1
    }

    /// <summary>
    /// Outlook PIA OlFormRegionIcon values (no Office interop DLL required).
    /// </summary>
    [ComVisible(true)]
    public enum OlFormRegionIcon {
        olFormRegionIconDefault = 1,
        olFormRegionIconUnread = 2,
        olFormRegionIconRead = 3,
        olFormRegionIconReplied = 4,
        olFormRegionIconForwarded = 5,
        olFormRegionIconUnsent = 6,
        olFormRegionIconSubmitted = 7,
        olFormRegionIconSigned = 8,
        olFormRegionIconEncrypted = 9,
        olFormRegionIconWindow = 10,
        olFormRegionIconPage = 11,
        olFormRegionIconRecurring = 12
    }

    /// <summary>
    /// Native Microsoft Outlook Classic _FormRegionStartup COM interface
    /// (IID 00063059-0000-0000-C000-000000000046, MSOUTL.OLB dual interface).
    /// Implemented directly by the COM add-in without VSTO or third-party wrappers.
    /// </summary>
    [ComVisible(true), Guid("00063059-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual), TypeLibType(4160)]
    public interface _FormRegionStartup {
        [DispId(64310)]
        [return: MarshalAs(UnmanagedType.Struct)]
        object GetFormRegionStorage(
            [In, MarshalAs(UnmanagedType.BStr)] string FormRegionName,
            [In, MarshalAs(UnmanagedType.IDispatch)] object Item,
            [In] int LCID,
            [In] OlFormRegionMode FormRegionMode,
            [In] OlFormRegionSize FormRegionSize);

        [DispId(64317)]
        void BeforeFormRegionShow(
            [In, MarshalAs(UnmanagedType.IDispatch)] object FormRegion);

        [DispId(64360)]
        [return: MarshalAs(UnmanagedType.Struct)]
        object GetFormRegionManifest(
            [In, MarshalAs(UnmanagedType.BStr)] string FormRegionName,
            [In] int LCID);

        [DispId(64361)]
        [return: MarshalAs(UnmanagedType.Struct)]
        object GetFormRegionIcon(
            [In, MarshalAs(UnmanagedType.BStr)] string FormRegionName,
            [In] int LCID,
            [In] OlFormRegionIcon Icon);
    }

    /// <summary>
    /// Standard OLE IOleWindow interface used to query the native Win32 HWND
    /// of Outlook's FormRegion.Form container without external interop libraries.
    /// </summary>
    [ComVisible(false), Guid("00000114-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IOleWindow {
        [PreserveSig]
        int GetWindow(out IntPtr phwnd);

        [PreserveSig]
        int ContextSensitiveHelp([In, MarshalAs(UnmanagedType.Bool)] bool fEnterMode);
    }

    /// <summary>
    /// Display states for the manual, non-intrusive Reading Pane status bar.
    /// </summary>
    public enum ReadingPaneStatus {
        NotChecked = 0,
        Valid = 1,
        Invalid = 2,
        NoInvoice = 3,
        Restricted = 4,
        TechnicalError = 5
    }

    /// <summary>
    /// Manifest, registry contract, and native host-window helpers for the
    /// Belegvisier Outlook Classic adjoining Reading Pane Form Region.
    ///
    /// WAVE 2 REGISTRATION CONTRACT FOR Setup.cs (HKCU, matching x86/x64 RegistryView):
    /// -------------------------------------------------------------------------------
    /// Register:
    ///   Hive:       HKEY_CURRENT_USER (per-user, matching Outlook Addins key)
    ///   SubKey:     Software\Microsoft\Office\Outlook\FormRegions\IPM.Note
    ///   ValueName:  Belegvisier.ReadingPane
    ///   ValueKind:  RegistryValueKind.String (REG_SZ)
    ///   ValueData:  =BeeSchmiede.EInvoiceViewer.Outlook
    ///
    ///   Note: The leading '=' instructs Outlook Classic to query _FormRegionStartup
    ///   on the registered COM add-in ProgID (ProductInfo.ProgId) instead of loading
    ///   an external manifest file from disk.
    ///
    /// Unregister:
    ///   Open HKCU\Software\Microsoft\Office\Outlook\FormRegions\IPM.Note (writable)
    ///   and delete ONLY the value "Belegvisier.ReadingPane" (DeleteValue(..., false)).
    ///   Do NOT delete the IPM.Note subkey itself because other add-ins may register
    ///   form regions under the same message class.
    /// </summary>
    public static class OutlookFormRegion {
        public const string RegionName = "Belegvisier.ReadingPane";
        public const string MessageClass = "IPM.Note";
        public const string RegistrySubKey = @"Software\Microsoft\Office\Outlook\FormRegions\IPM.Note";
        public const string FormRegionSchemaNamespace = "http://schemas.microsoft.com/office/outlook/12/formregion.xsd";

        /// <summary>
        /// Returns the HKCU registry value data pointing Outlook Classic to the add-in ProgID
        /// (e.g. "=BeeSchmiede.EInvoiceViewer.Outlook").
        /// </summary>
        public static string RegistryValueData(string addinProgId) {
            string progId = String.IsNullOrWhiteSpace(addinProgId) ? ProductInfo.ProgId : addinProgId.Trim();
            return "=" + progId;
        }

        /// <summary>
        /// Generates a valid Outlook Form Region XML manifest for an adjoining,
        /// non-intrusive bar shown in the Reading Pane and Read Inspector on IPM.Note items.
        /// Never displays in Compose mode.
        /// </summary>
        public static string FormRegionManifestXml(string addinProgId) {
            string progId = String.IsNullOrWhiteSpace(addinProgId) ? ProductInfo.ProgId : addinProgId.Trim();
            var sb = new StringBuilder(512);
            sb.Append("<?xml version=\"1.0\" encoding=\"utf-8\"?>\r\n");
            sb.Append("<FormRegion xmlns=\"").Append(FormRegionSchemaNamespace).Append("\">\r\n");
            sb.Append("  <name>").Append(EscapeXml(RegionName)).Append("</name>\r\n");
            sb.Append("  <title>").Append(EscapeXml(ProductInfo.Title)).Append("</title>\r\n");
            sb.Append("  <formRegionType>adjoining</formRegionType>\r\n");
            sb.Append("  <showInspectorCompose>false</showInspectorCompose>\r\n");
            sb.Append("  <showInspectorRead>true</showInspectorRead>\r\n");
            sb.Append("  <showReadingPane>true</showReadingPane>\r\n");
            sb.Append("  <hidden>false</hidden>\r\n");
            sb.Append("  <exactMessageClass>false</exactMessageClass>\r\n");
            sb.Append("  <addin>").Append(EscapeXml(progId)).Append("</addin>\r\n");
            sb.Append("  <version>").Append(EscapeXml(ProductInfo.Version)).Append("</version>\r\n");
            sb.Append("</FormRegion>\r\n");
            return sb.ToString();
        }

        /// <summary>
        /// Validates the requested form region name and returns the OFS template bytes
        /// when matching <see cref="RegionName"/>; otherwise returns null.
        /// </summary>
        public static object ResolveFormRegionStorage(string formRegionName, byte[] ofsTemplate) {
            if (!String.Equals(formRegionName, RegionName, StringComparison.OrdinalIgnoreCase)) {
                return null;
            }
            if (ofsTemplate == null || ofsTemplate.Length == 0) {
                return null;
            }
            return ofsTemplate;
        }

        /// <summary>
        /// Extracts the native Win32 window handle (HWND) from an Outlook FormRegion object
        /// via FormRegion.Form and IOleWindow.GetWindow while strictly releasing intermediate
        /// COM references. Does NOT release the caller-owned <paramref name="formRegion"/>.
        /// </summary>
        public static bool TryGetFormRegionWindow(object formRegion, out IntPtr hwnd) {
            hwnd = IntPtr.Zero;
            if (formRegion == null) {
                return false;
            }
            object form = null;
            try {
                form = ((dynamic)formRegion).Form;
                if (form == null) {
                    return false;
                }
                IOleWindow oleWindow = form as IOleWindow;
                if (oleWindow == null) {
                    return false;
                }
                IntPtr handle;
                int hr = oleWindow.GetWindow(out handle);
                if (hr >= 0 && handle != IntPtr.Zero) {
                    hwnd = handle;
                    return true;
                }
                return false;
            } catch (Exception error) {
                Diagnostics.Write("FormRegion HWND lookup failed", error);
                return false;
            } finally {
                ReleaseCom(form);
            }
        }

        private static string EscapeXml(string value) {
            if (String.IsNullOrEmpty(value)) {
                return "";
            }
            var sb = new StringBuilder(value.Length + 8);
            for (int i = 0; i < value.Length; i++) {
                char c = value[i];
                switch (c) {
                    case '&': sb.Append("&amp;"); break;
                    case '<': sb.Append("&lt;"); break;
                    case '>': sb.Append("&gt;"); break;
                    case '"': sb.Append("&quot;"); break;
                    case '\'': sb.Append("&apos;"); break;
                    default:
                        if (!Char.IsControl(c) || c == '\t' || c == '\r' || c == '\n') {
                            sb.Append(c);
                        }
                        break;
                }
            }
            return sb.ToString();
        }

        private static void ReleaseCom(object value) {
            try {
                if (value != null && Marshal.IsComObject(value)) {
                    Marshal.ReleaseComObject(value);
                }
            } catch (Exception error) {
                Diagnostics.Write("FormRegion COM release failed", error);
            }
        }
    }

    /// <summary>
    /// Native WinForms adjoining Reading Pane bar in BEE-SCHMIEDE design
    /// (Papierteint #F9F6EE, Tinte #191B1F, Messing #F1E2BD, HighContrast-safe).
    ///
    /// SECURITY &amp; PRIVACY INVARIANT:
    /// This control is strictly passive. Constructing, showing, resizing, or calling
    /// <see cref="ResetForNewSelection"/> NEVER reads Outlook attachments, NEVER opens
    /// mail payloads, and NEVER triggers validation automatically. Every action executes
    /// only when the user explicitly clicks one of the action buttons.
    /// </summary>
    public sealed class ReadingPaneBar : UserControl {
        // BEE-SCHMIEDE palette (aligned with WindowBranding.cs)
        private static readonly Color PaperColor = Color.FromArgb(249, 246, 238);      // #F9F6EE Papierteint
        private static readonly Color InkColor = Color.FromArgb(25, 27, 31);           // #191B1F Tinte
        private static readonly Color BrassColor = Color.FromArgb(241, 226, 189);      // #F1E2BD Messing
        private static readonly Color BorderLineColor = Color.FromArgb(200, 191, 171); // #C8BFAB Rahmen
        private static readonly Color ValidBadgeColor = Color.FromArgb(21, 100, 63);   // #15643F Gültig
        private static readonly Color ValidTintColor = Color.FromArgb(232, 244, 238);
        private static readonly Color InvalidBadgeColor = Color.FromArgb(165, 36, 36); // #A52424 Fehler
        private static readonly Color InvalidTintColor = Color.FromArgb(251, 234, 234);
        private static readonly Color MutedInkColor = Color.FromArgb(88, 92, 100);

        [StructLayout(LayoutKind.Sequential)]
        private struct NativeRect {
            public int Left;
            public int Top;
            public int Right;
            public int Bottom;
        }

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetParent(IntPtr hWndChild, IntPtr hWndNewParent);

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool MoveWindow(IntPtr hWnd, int x, int y, int width, int height, [MarshalAs(UnmanagedType.Bool)] bool repaint);

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetClientRect(IntPtr hWnd, out NativeRect rect);

        private readonly Panel accentStrip;
        private readonly Panel statusDot;
        private readonly Label brandLabel;
        private readonly Label statusLabel;
        private readonly Label detailLabel;
        private readonly FlowLayoutPanel actionPanel;
        private readonly Button checkAttachmentsButton;
        private readonly Button showInvoiceButton;
        private readonly Button showReportButton;
        private readonly Button archiveButton;
        private readonly TableLayoutPanel layout;

        private ReadingPaneStatus currentStatus;
        private string currentDetail;
        private Font brandFont;
        private Font statusFont;
        private Font detailFont;
        private bool themeSubscribed;
        private IntPtr boundHostHwnd;

        /// <summary>Invoked ONLY when the user clicks "Anlagen prüfen".</summary>
        public Action OnCheckAttachments { get; set; }

        /// <summary>Invoked ONLY when the user clicks "Rechnung anzeigen".</summary>
        public Action OnShowInvoice { get; set; }

        /// <summary>Invoked ONLY when the user clicks "Prüfbericht".</summary>
        public Action OnShowReport { get; set; }

        /// <summary>Invoked ONLY when the user clicks "Ablegen".</summary>
        public Action OnArchiveInvoice { get; set; }

        public ReadingPaneStatus Status {
            get { return currentStatus; }
        }

        public string StatusText {
            get { return statusLabel.Text; }
        }

        public string DetailText {
            get { return detailLabel.Text; }
        }

        public ReadingPaneBar() {
            SuspendLayout();
            AutoScaleDimensions = new SizeF(96F, 96F);
            AutoScaleMode = AutoScaleMode.Dpi;
            Dock = DockStyle.Top;
            Height = 46;
            MinimumSize = new Size(320, 44);
            Padding = new Padding(0);
            Margin = new Padding(0);
            TabStop = false;
            AccessibleName = ProductInfo.Title + " Lesebereich";
            AccessibleDescription = "Status- und Aktionsleiste für E-Rechnungen. Verarbeitung erfolgt nur nach ausdrücklichem Klick.";

            Font baseFont = SystemFonts.MessageBoxFont;
            Font = baseFont;
            brandFont = new Font(baseFont, FontStyle.Bold);
            statusFont = new Font(baseFont, FontStyle.Bold);
            detailFont = new Font(baseFont.FontFamily, Math.Max(7.5F, baseFont.Size - 0.5F), FontStyle.Regular);
            Height = Math.Max(46, baseFont.Height + 28);
            MinimumSize = new Size(320, Math.Max(44, baseFont.Height + 26));

            accentStrip = new Panel {
                Dock = DockStyle.Left,
                Width = 4,
                Margin = new Padding(0),
                TabStop = false
            };

            layout = new TableLayoutPanel {
                Dock = DockStyle.Fill,
                ColumnCount = 4,
                RowCount = 1,
                Padding = new Padding(8, 6, 8, 6),
                Margin = new Padding(0),
                BackColor = Color.Transparent
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            statusDot = new Panel {
                Width = 18,
                Height = 18,
                Margin = new Padding(0, 6, 6, 0),
                TabStop = false,
                BackColor = Color.Transparent
            };
            statusDot.Paint += OnStatusBadgePaint;

            brandLabel = new Label {
                Text = ProductInfo.Title,
                AutoSize = true,
                Font = brandFont,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, 7, 10, 0),
                UseMnemonic = false
            };

            var textStack = new FlowLayoutPanel {
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                AutoSize = true,
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 5, 8, 0),
                Padding = new Padding(0),
                BackColor = Color.Transparent
            };

            statusLabel = new Label {
                AutoSize = true,
                Font = statusFont,
                Margin = new Padding(0, 2, 8, 0),
                UseMnemonic = false
            };

            detailLabel = new Label {
                AutoSize = true,
                Font = detailFont,
                Margin = new Padding(0, 3, 0, 0),
                Visible = false,
                UseMnemonic = false
            };

            textStack.Controls.Add(statusLabel);
            textStack.Controls.Add(detailLabel);

            actionPanel = new FlowLayoutPanel {
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                AutoSize = true,
                Anchor = AnchorStyles.Right,
                Margin = new Padding(0, 1, 0, 0),
                Padding = new Padding(0),
                BackColor = Color.Transparent
            };

            checkAttachmentsButton = CreateActionButton("Anlagen prüfen", true, delegate { InvokeSafe("Anlagen prüfen", OnCheckAttachments); });
            showInvoiceButton = CreateActionButton("Rechnung anzeigen", false, delegate { InvokeSafe("Rechnung anzeigen", OnShowInvoice); });
            showReportButton = CreateActionButton("Prüfbericht", false, delegate { InvokeSafe("Prüfbericht", OnShowReport); });
            archiveButton = CreateActionButton("Ablegen", false, delegate { InvokeSafe("Ablegen", OnArchiveInvoice); });

            actionPanel.Controls.Add(checkAttachmentsButton);
            actionPanel.Controls.Add(showInvoiceButton);
            actionPanel.Controls.Add(showReportButton);
            actionPanel.Controls.Add(archiveButton);

            layout.Controls.Add(statusDot, 0, 0);
            layout.Controls.Add(brandLabel, 1, 0);
            layout.Controls.Add(textStack, 2, 0);
            layout.Controls.Add(actionPanel, 3, 0);

            Controls.Add(layout);
            Controls.Add(accentStrip);

            Paint += OnBarPaint;

            try {
                SystemEvents.UserPreferenceChanged += OnUserPreferenceChanged;
                themeSubscribed = true;
            } catch (Exception error) {
                Diagnostics.Write("ReadingPaneBar theme subscription unavailable", error);
            }

            ResetForNewSelection();
            ResumeLayout(true);
        }

        /// <summary>
        /// Wires all four manual action callbacks in one call.
        /// Passing null leaves a button safe (no-op on click).
        /// </summary>
        public void SetActions(Action checkAttachments, Action showInvoice, Action showReport, Action archiveInvoice) {
            OnCheckAttachments = checkAttachments;
            OnShowInvoice = showInvoice;
            OnShowReport = showReport;
            OnArchiveInvoice = archiveInvoice;
        }

        /// <summary>
        /// Resets the bar when the user selects another message.
        /// Strictly passive: never inspects attachments or triggers validation.
        /// </summary>
        public void ResetForNewSelection() {
            SetStatus(ReadingPaneStatus.NotChecked, null);
        }

        /// <summary>
        /// Updates the displayed status text, color cue, and default button states.
        /// Safe to call from any thread (marshals to UI thread if handle exists).
        /// </summary>
        public void SetStatus(ReadingPaneStatus status, string detail) {
            if (IsDisposed) {
                return;
            }
            if (InvokeRequired && IsHandleCreated) {
                try {
                    BeginInvoke((Action)delegate { SetStatus(status, detail); });
                } catch (ObjectDisposedException) {
                } catch (InvalidOperationException) {
                }
                return;
            }

            currentStatus = status;
            currentDetail = String.IsNullOrWhiteSpace(detail) ? null : detail.Trim();
            statusLabel.Text = FormatStatusText(status);

            if (String.IsNullOrEmpty(currentDetail)) {
                detailLabel.Text = "";
                detailLabel.Visible = false;
            } else {
                detailLabel.Text = currentDetail;
                detailLabel.Visible = true;
            }

            bool hasReport = status == ReadingPaneStatus.Valid ||
                status == ReadingPaneStatus.Invalid ||
                status == ReadingPaneStatus.Restricted ||
                status == ReadingPaneStatus.TechnicalError;
            bool isNoInvoice = status == ReadingPaneStatus.NoInvoice;

            showInvoiceButton.Visible = !isNoInvoice;
            showReportButton.Visible = hasReport;
            archiveButton.Visible = !isNoInvoice;

            SetButtonEnabled(
                true,
                !isNoInvoice,
                hasReport,
                !isNoInvoice);

            ApplyTheme();
            statusDot.Invalidate();
            Invalidate();
        }

        /// <summary>
        /// Explicitly controls which action buttons are enabled.
        /// </summary>
        public void SetButtonEnabled(bool checkAttachments, bool showInvoice, bool showReport, bool archiveInvoice) {
            if (IsDisposed) {
                return;
            }
            checkAttachmentsButton.Enabled = checkAttachments;
            showInvoiceButton.Enabled = showInvoice;
            showReportButton.Enabled = showReport;
            archiveButton.Enabled = archiveInvoice;
        }

        /// <summary>
        /// Returns the localized German status label for a <see cref="ReadingPaneStatus"/>.
        /// </summary>
        public static string FormatStatusText(ReadingPaneStatus status) {
            switch (status) {
                case ReadingPaneStatus.Valid:
                    return "Gültige E-Rechnung";
                case ReadingPaneStatus.Invalid:
                    return "E-Rechnung mit Fehlern";
                case ReadingPaneStatus.NoInvoice:
                    return "Keine E-Rechnung";
                case ReadingPaneStatus.Restricted:
                    return "Eingeschränktes E-Rechnungsprofil";
                case ReadingPaneStatus.TechnicalError:
                    return "E-Rechnung technisch nicht prüfbar";
                default:
                    return "Ist diese E-Mail eine E-Rechnung?";
            }
        }

        /// <summary>
        /// Re-parents this WinForms control directly into an Outlook FormRegion host HWND
        /// obtained via <see cref="OutlookFormRegion.TryGetFormRegionWindow"/>.
        /// </summary>
        public bool BindToHostWindow(IntPtr hostHwnd) {
            if (IsDisposed || hostHwnd == IntPtr.Zero) {
                return false;
            }
            try {
                if (!IsHandleCreated) {
                    CreateControl();
                }
                if (SetParent(Handle, hostHwnd) == IntPtr.Zero) {
                    return false;
                }
                boundHostHwnd = hostHwnd;
                ResizeToHostWindow(hostHwnd);
                Visible = true;
                return true;
            } catch (Exception error) {
                Diagnostics.Write("ReadingPaneBar host bind failed", error);
                return false;
            }
        }

        /// <summary>
        /// Fits the control to the current client rectangle of its Outlook host HWND.
        /// </summary>
        public void ResizeToHostWindow(IntPtr hostHwnd) {
            if (IsDisposed || !IsHandleCreated || hostHwnd == IntPtr.Zero) {
                return;
            }
            NativeRect rect;
            if (GetClientRect(hostHwnd, out rect)) {
                int width = Math.Max(MinimumSize.Width, rect.Right - rect.Left);
                int height = Math.Max(MinimumSize.Height, rect.Bottom - rect.Top);
                MoveWindow(Handle, 0, 0, width, height, true);
            }
        }

        /// <summary>
        /// Detaches this control from its native Outlook host window prior to disposal.
        /// </summary>
        public void DetachFromHostWindow() {
            if (boundHostHwnd == IntPtr.Zero) {
                return;
            }
            try {
                if (!IsDisposed && IsHandleCreated) {
                    SetParent(Handle, IntPtr.Zero);
                }
            } catch (Exception error) {
                Diagnostics.Write("ReadingPaneBar host detach failed", error);
            } finally {
                boundHostHwnd = IntPtr.Zero;
            }
        }

        private static Button CreateActionButton(string text, bool primary, EventHandler onClick) {
            var button = new Button {
                Text = text,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Height = 28,
                MinimumSize = new Size(0, 26),
                Margin = new Padding(4, 2, 0, 2),
                Padding = new Padding(8, 2, 8, 2),
                UseMnemonic = false,
                Tag = primary
            };
            button.Click += onClick;
            return button;
        }

        private void ApplyTheme() {
            bool highContrast = SystemInformation.HighContrast;
            Color sysWin = SystemColors.Window;
            bool isDark = !highContrast && ((sysWin.R * 299 + sysWin.G * 587 + sysWin.B * 114) / 1000 < 128);
            Color surface;
            Color ink;
            Color accent;
            Color statusInk;
            Color muted;

            if (highContrast) {
                surface = SystemColors.Window;
                ink = SystemColors.WindowText;
                accent = SystemColors.Highlight;
                statusInk = SystemColors.WindowText;
                muted = SystemColors.GrayText;
            } else if (isDark) {
                ink = Color.FromArgb(240, 236, 226);
                muted = Color.FromArgb(182, 178, 168);
                switch (currentStatus) {
                    case ReadingPaneStatus.Valid:
                        surface = Color.FromArgb(22, 48, 36);
                        accent = Color.FromArgb(72, 180, 120);
                        statusInk = Color.FromArgb(148, 224, 178);
                        break;
                    case ReadingPaneStatus.Invalid:
                    case ReadingPaneStatus.TechnicalError:
                        surface = Color.FromArgb(58, 24, 24);
                        accent = Color.FromArgb(226, 98, 98);
                        statusInk = Color.FromArgb(250, 165, 165);
                        break;
                    case ReadingPaneStatus.NoInvoice:
                        surface = Color.FromArgb(38, 40, 44);
                        accent = Color.FromArgb(115, 118, 125);
                        statusInk = muted;
                        break;
                    default:
                        surface = Color.FromArgb(34, 36, 40);
                        accent = BrassColor;
                        statusInk = ink;
                        break;
                }
            } else {
                ink = InkColor;
                muted = MutedInkColor;
                switch (currentStatus) {
                    case ReadingPaneStatus.Valid:
                        surface = ValidTintColor;
                        accent = ValidBadgeColor;
                        statusInk = ValidBadgeColor;
                        break;
                    case ReadingPaneStatus.Invalid:
                    case ReadingPaneStatus.TechnicalError:
                        surface = InvalidTintColor;
                        accent = InvalidBadgeColor;
                        statusInk = InvalidBadgeColor;
                        break;
                    case ReadingPaneStatus.NoInvoice:
                        surface = PaperColor;
                        accent = BorderLineColor;
                        statusInk = MutedInkColor;
                        break;
                    default:
                        surface = PaperColor;
                        accent = BrassColor;
                        statusInk = InkColor;
                        break;
                }
            }

            BackColor = surface;
            ForeColor = ink;
            accentStrip.BackColor = accent;
            statusDot.BackColor = Color.Transparent;
            brandLabel.ForeColor = ink;
            statusLabel.ForeColor = statusInk;
            detailLabel.ForeColor = muted;

            StyleButton(checkAttachmentsButton, highContrast, isDark, true);
            StyleButton(showInvoiceButton, highContrast, isDark, false);
            StyleButton(showReportButton, highContrast, isDark, false);
            StyleButton(archiveButton, highContrast, isDark, false);
        }

        private void OnStatusBadgePaint(object sender, PaintEventArgs e) {
            string iconId = "StatusNeutral";
            switch (currentStatus) {
                case ReadingPaneStatus.Valid: iconId = "StatusValid"; break;
                case ReadingPaneStatus.Invalid:
                case ReadingPaneStatus.TechnicalError: iconId = "StatusInvalid"; break;
                case ReadingPaneStatus.Restricted: iconId = "StatusWarning"; break;
            }
            using (Bitmap badge = RibbonIcons.Render(iconId, statusDot.Width)) {
                if (badge != null) {
                    e.Graphics.DrawImage(badge, 0, 0, statusDot.Width, statusDot.Height);
                }
            }
        }

        private static void StyleButton(Button button, bool highContrast, bool isDark, bool primary) {
            if (highContrast) {
                button.FlatStyle = FlatStyle.System;
                button.UseVisualStyleBackColor = true;
                button.ForeColor = SystemColors.ControlText;
                return;
            }
            button.UseVisualStyleBackColor = false;
            button.FlatStyle = FlatStyle.Flat;
            button.FlatAppearance.BorderSize = 1;
            if (isDark) {
                button.FlatAppearance.BorderColor = Color.FromArgb(95, 96, 100);
                button.FlatAppearance.MouseOverBackColor = Color.FromArgb(72, 62, 42);
                button.FlatAppearance.MouseDownBackColor = Color.FromArgb(92, 78, 50);
                button.ForeColor = primary ? InkColor : Color.FromArgb(240, 236, 226);
                button.BackColor = primary ? BrassColor : Color.FromArgb(50, 52, 58);
            } else {
                button.FlatAppearance.BorderColor = BorderLineColor;
                button.FlatAppearance.MouseOverBackColor = BrassColor;
                button.FlatAppearance.MouseDownBackColor = BorderLineColor;
                button.ForeColor = InkColor;
                button.BackColor = primary ? BrassColor : Color.White;
            }
        }

        private void OnBarPaint(object sender, PaintEventArgs e) {
            Color lineColor = SystemInformation.HighContrast ? SystemColors.WindowText : BorderLineColor;
            using (var pen = new Pen(lineColor, 1F)) {
                e.Graphics.DrawLine(pen, 0, Height - 1, Width, Height - 1);
            }
        }

        private void OnUserPreferenceChanged(object sender, UserPreferenceChangedEventArgs e) {
            if (e.Category == UserPreferenceCategory.Accessibility ||
                e.Category == UserPreferenceCategory.Color ||
                e.Category == UserPreferenceCategory.General) {
                if (!IsDisposed) {
                    if (InvokeRequired && IsHandleCreated) {
                        try { BeginInvoke((Action)ApplyTheme); } catch { }
                    } else {
                        ApplyTheme();
                    }
                }
            }
        }

        private static void InvokeSafe(string actionName, Action callback) {
            if (callback == null) {
                return;
            }
            try {
                callback();
            } catch (Exception error) {
                Diagnostics.Write("ReadingPaneBar action failed: " + actionName, error);
                MessageBox.Show(
                    "Die Aktion „" + actionName + "“ konnte nicht ausgeführt werden.",
                    ProductInfo.Title,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
        }

        protected override void Dispose(bool disposing) {
            if (disposing) {
                DetachFromHostWindow();
                if (themeSubscribed) {
                    try { SystemEvents.UserPreferenceChanged -= OnUserPreferenceChanged; } catch { }
                    themeSubscribed = false;
                }
                if (brandFont != null) { brandFont.Dispose(); brandFont = null; }
                if (statusFont != null) { statusFont.Dispose(); statusFont = null; }
                if (detailFont != null) { detailFont.Dispose(); detailFont = null; }
            }
            base.Dispose(disposing);
        }
    }
}
