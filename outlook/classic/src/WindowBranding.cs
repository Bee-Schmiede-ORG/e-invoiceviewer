using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace EInvoiceViewer.OutlookClassic {
    internal static class WindowBranding {
        private static bool HighContrast {get {return SystemInformation.HighContrast;}}
        internal static Color Ink {get {return HighContrast?SystemColors.WindowText:Color.FromArgb(25,27,31);}}
        internal static Color Surface {get {return HighContrast?SystemColors.Window:Color.FromArgb(249,246,238);}}
        internal static Color Line {get {return HighContrast?SystemColors.WindowText:Color.FromArgb(200,191,171);}}
        internal static Color AccentSoft {get {return HighContrast?SystemColors.Highlight:Color.FromArgb(241,226,189);}}
        internal static Color Dark {get {return Color.FromArgb(25,27,31);}}

        internal static void Apply(Form form) {
            form.Font=SystemFonts.MessageBoxFont;
            form.AutoScaleDimensions=new SizeF(96,96);
            form.AutoScaleMode=AutoScaleMode.Dpi;
            form.BackColor=Surface;
            form.ForeColor=Ink;
            using(Stream source=typeof(WindowBranding).Assembly.GetManifestResourceStream("EInvoiceViewer.Invoice.ico")) {
                if(source==null) throw new InvalidDataException("Das Anwendungssymbol fehlt.");
                using(Icon original=new Icon(source)) {
                    Icon icon=(Icon)original.Clone();
                    form.Icon=icon;
                    form.Disposed+=delegate {icon.Dispose();};
                }
            }
        }

        internal static void StyleButton(Button button,bool primary=false) {
            if(HighContrast) return;
            button.FlatStyle=FlatStyle.Flat;
            button.FlatAppearance.BorderColor=Line;
            button.FlatAppearance.MouseOverBackColor=AccentSoft;
            button.ForeColor=Ink;
            button.BackColor=primary?AccentSoft:SystemColors.Window;
            button.Padding=new Padding(5,1,5,1);
        }

        internal static void StyleGrid(DataGridView grid) {
            if(HighContrast) return;
            grid.BorderStyle=BorderStyle.None;
            grid.EnableHeadersVisualStyles=false;
            grid.GridColor=Line;
            grid.ColumnHeadersDefaultCellStyle.BackColor=AccentSoft;
            grid.ColumnHeadersDefaultCellStyle.ForeColor=Ink;
            grid.AlternatingRowsDefaultCellStyle.BackColor=Surface;
        }
    }
}
