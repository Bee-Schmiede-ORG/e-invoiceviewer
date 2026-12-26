using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;

namespace EInvoiceViewer.OutlookClassic {
    /// <summary>
    /// Crisp, dependency-free vector icons rendered via GDI+ in the BEE-SCHMIEDE
    /// design palette (Papier #F9F6EE, Tinte #191B1F, Messing #B8862B, Prüf-Grün #15643F).
    /// Compatible with C# 5 and EInvoiceViewer.Outlook.dll (no System.Xml/WebView2/PdfSharp).
    /// </summary>
    internal static class RibbonIcons {
        private static readonly Color Ink = Color.FromArgb(25, 27, 31);          // #191B1F
        private static readonly Color Brass = Color.FromArgb(184, 134, 43);      // #B8862B
        private static readonly Color BrassSoft = Color.FromArgb(241, 226, 189); // #F1E2BD
        private static readonly Color Paper = Color.FromArgb(249, 246, 238);     // #F9F6EE
        private static readonly Color CheckGreen = Color.FromArgb(21, 100, 63);  // #15643F
        private static readonly Color WarnAmber = Color.FromArgb(180, 105, 14);  // #B4690E
        private static readonly Color ErrorRed = Color.FromArgb(165, 36, 36);    // #A52424
        private static readonly Color Line = Color.FromArgb(200, 191, 171);      // #C8BFAB

        internal static bool IsSmallMenuImage(string imageId) {
            switch (imageId) {
                case "Category":
                case "NoteWrite":
                case "NoteCopy":
                case "Wizard":
                case "Log":
                case "Samples":
                case "SampleMails":
                case "Update":
                case "Info":
                case "BatchProcess":
                case "DatevConfig":
                case "OpenFile":
                case "Print":
                case "Compare":
                case "Attachments":
                case "PdfExport":
                case "Report":
                    return true;
                default:
                    return false;
            }
        }

        internal static Bitmap Render(string imageId, int size) {
            if (String.IsNullOrEmpty(imageId)) return null;
            int px = size <= 0 ? (IsSmallMenuImage(imageId) ? 16 : 32) : size;
            if (px < 12) px = 12;
            if (px > 128) px = 128;

            Bitmap bmp = new Bitmap(px, px, PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp)) {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.Clear(Color.Transparent);
                float s = px / 32f;
                if (!DrawIcon(g, imageId, s)) {
                    bmp.Dispose();
                    return null;
                }
            }
            return bmp;
        }

        private static bool DrawIcon(Graphics g, string imageId, float s) {
            switch (imageId) {
                case "ShowInvoice":
                case "InvoiceSearch":
                    DrawShowInvoice(g, s);
                    return true;
                case "ValidateInvoice":
                case "InvoiceCheck":
                    DrawValidateInvoice(g, s);
                    return true;
                case "ExportInvoice":
                case "BatchProcess":
                    DrawExportInvoice(g, s);
                    return true;
                case "Settings":
                case "DatevConfig":
                    DrawSettings(g, s);
                    return true;
                case "ForwardDatev":
                    DrawForwardDatev(g, s);
                    return true;
                case "StatusBadge":
                    DrawStatusBadge(g, s);
                    return true;
                case "Category":
                    DrawCategory(g, s);
                    return true;
                case "NoteWrite":
                    DrawNoteWrite(g, s);
                    return true;
                case "NoteCopy":
                    DrawNoteCopy(g, s);
                    return true;
                case "Help":
                    DrawCircleGlyph(g, s, Ink, Brass, "?");
                    return true;
                case "Info":
                    DrawCircleGlyph(g, s, Ink, BrassSoft, "i");
                    return true;
                case "Wizard":
                    DrawWizard(g, s);
                    return true;
                case "Log":
                    DrawLog(g, s);
                    return true;
                case "Samples":
                    DrawSamples(g, s);
                    return true;
                case "SampleMails":
                    DrawSampleMails(g, s);
                    return true;
                case "Update":
                    DrawUpdate(g, s);
                    return true;
                case "OpenFile":
                    DrawOpenFile(g, s);
                    return true;
                case "Print":
                    DrawPrint(g, s);
                    return true;
                case "Compare":
                    DrawCompare(g, s);
                    return true;
                case "Attachments":
                    DrawAttachments(g, s);
                    return true;
                case "PdfExport":
                    DrawPdfExport(g, s);
                    return true;
                case "Report":
                    DrawReport(g, s);
                    return true;
                case "StatusValid":
                    DrawValidateInvoice(g, s);
                    return true;
                case "StatusWarning":
                    DrawWarningBadge(g, s);
                    return true;
                case "StatusInvalid":
                    DrawErrorBadge(g, s);
                    return true;
                case "StatusNeutral":
                    DrawNeutralBadge(g, s);
                    return true;
                default:
                    return false;
            }
        }

        private static GraphicsPath RoundedRect(RectangleF r, float radius) {
            GraphicsPath path = new GraphicsPath();
            float d = radius * 2f;
            if (d > r.Width) d = r.Width;
            if (d > r.Height) d = r.Height;
            if (d <= 0.1f) {
                path.AddRectangle(r);
                return path;
            }
            path.AddArc(r.X, r.Y, d, d, 180, 90);
            path.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            path.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        private static Pen RoundPen(Color color, float width) {
            Pen p = new Pen(color, width);
            p.StartCap = LineCap.Round;
            p.EndCap = LineCap.Round;
            p.LineJoin = LineJoin.Round;
            return p;
        }

        private static void DrawShowInvoice(Graphics g, float s) {
            // Paper document with folded corner + brass loupe/crosshair
            PointF[] doc = new PointF[] {
                new PointF(5 * s, 3 * s),
                new PointF(18 * s, 3 * s),
                new PointF(23 * s, 8 * s),
                new PointF(23 * s, 26 * s),
                new PointF(5 * s, 26 * s)
            };
            using (Brush paper = new SolidBrush(Paper))
            using (Pen border = RoundPen(Ink, Math.Max(1.2f, 2f * s))) {
                g.FillPolygon(paper, doc);
                g.DrawPolygon(border, doc);
            }
            using (Pen line = RoundPen(Line, Math.Max(1f, 1.8f * s))) {
                g.DrawLine(line, 9 * s, 11 * s, 17 * s, 11 * s);
                g.DrawLine(line, 9 * s, 15.5f * s, 16 * s, 15.5f * s);
                g.DrawLine(line, 9 * s, 20 * s, 14 * s, 20 * s);
            }
            using (Brush lensFill = new SolidBrush(BrassSoft))
            using (Pen brassPen = RoundPen(Brass, Math.Max(1.3f, 2.4f * s)))
            using (Pen handlePen = RoundPen(Ink, Math.Max(1.5f, 3f * s))) {
                g.FillEllipse(lensFill, 14 * s, 14 * s, 12 * s, 12 * s);
                g.DrawEllipse(brassPen, 14 * s, 14 * s, 12 * s, 12 * s);
                g.DrawLine(handlePen, 24.2f * s, 24.2f * s, 29 * s, 29 * s);
            }
        }

        private static void DrawValidateInvoice(Graphics g, float s) {
            using (Brush bg = new SolidBrush(CheckGreen))
            using (Pen ring = new Pen(Brass, Math.Max(1f, 1.6f * s)))
            using (Pen tick = RoundPen(Color.White, Math.Max(1.8f, 3.6f * s))) {
                g.FillEllipse(bg, 2.5f * s, 2.5f * s, 27 * s, 27 * s);
                g.DrawEllipse(ring, 2.5f * s, 2.5f * s, 27 * s, 27 * s);
                g.DrawLines(tick, new PointF[] {
                    new PointF(8.5f * s, 16.5f * s),
                    new PointF(13.8f * s, 21.8f * s),
                    new PointF(23.5f * s, 10.5f * s)
                });
            }
        }

        private static void DrawExportInvoice(Graphics g, float s) {
            // Tray in Ink/BrassSoft + down arrow in Brass
            using (Brush trayFill = new SolidBrush(BrassSoft))
            using (Pen inkPen = RoundPen(Ink, Math.Max(1.3f, 2.2f * s)))
            using (Pen arrowPen = RoundPen(Brass, Math.Max(1.5f, 3f * s))) {
                using (GraphicsPath tray = RoundedRect(new RectangleF(4 * s, 18 * s, 24 * s, 10 * s), 2.5f * s)) {
                    g.FillPath(trayFill, tray);
                    g.DrawPath(inkPen, tray);
                }
                g.DrawLine(arrowPen, 16 * s, 4 * s, 16 * s, 20 * s);
                g.DrawLines(arrowPen, new PointF[] {
                    new PointF(10 * s, 14.5f * s),
                    new PointF(16 * s, 21 * s),
                    new PointF(22 * s, 14.5f * s)
                });
            }
        }

        private static void DrawSettings(Graphics g, float s) {
            float cx = 16 * s;
            float cy = 16 * s;
            using (Brush outer = new SolidBrush(Ink))
            using (Brush mid = new SolidBrush(Brass))
            using (Brush inner = new SolidBrush(Paper)) {
                for (int i = 0; i < 8; i++) {
                    double angle = i * Math.PI / 4.0;
                    Matrix state = g.Transform;
                    g.TranslateTransform(cx, cy);
                    g.RotateTransform((float)(angle * 180.0 / Math.PI));
                    g.FillRectangle(outer, -2.6f * s, -13.2f * s, 5.2f * s, 6f * s);
                    g.Transform = state;
                }
                g.FillEllipse(outer, cx - 10 * s, cy - 10 * s, 20 * s, 20 * s);
                g.FillEllipse(mid, cx - 6.5f * s, cy - 6.5f * s, 13 * s, 13 * s);
                g.FillEllipse(inner, cx - 3.6f * s, cy - 3.6f * s, 7.2f * s, 7.2f * s);
            }
        }

        private static void DrawForwardDatev(Graphics g, float s) {
            using (Brush paper = new SolidBrush(Paper))
            using (Pen inkPen = RoundPen(Ink, Math.Max(1.2f, 2f * s)))
            using (Pen brassPen = RoundPen(Brass, Math.Max(1.6f, 3f * s))) {
                using (GraphicsPath doc = RoundedRect(new RectangleF(3 * s, 4 * s, 16 * s, 24 * s), 2 * s)) {
                    g.FillPath(paper, doc);
                    g.DrawPath(inkPen, doc);
                }
                g.DrawLine(inkPen, 6.5f * s, 10 * s, 14.5f * s, 10 * s);
                g.DrawLine(inkPen, 6.5f * s, 15 * s, 13 * s, 15 * s);
                g.DrawLine(brassPen, 12 * s, 20 * s, 28 * s, 20 * s);
                g.DrawLines(brassPen, new PointF[] {
                    new PointF(22.5f * s, 14.5f * s),
                    new PointF(28.5f * s, 20 * s),
                    new PointF(22.5f * s, 25.5f * s)
                });
            }
        }

        private static void DrawStatusBadge(Graphics g, float s) {
            PointF[] shield = new PointF[] {
                new PointF(16 * s, 3 * s),
                new PointF(27 * s, 7.5f * s),
                new PointF(25 * s, 19.5f * s),
                new PointF(16 * s, 29 * s),
                new PointF(7 * s, 19.5f * s),
                new PointF(5 * s, 7.5f * s)
            };
            using (Brush fill = new SolidBrush(Ink))
            using (Pen border = RoundPen(Brass, Math.Max(1.2f, 2f * s)))
            using (Pen tick = RoundPen(BrassSoft, Math.Max(1.5f, 3f * s))) {
                g.FillPolygon(fill, shield);
                g.DrawPolygon(border, shield);
                g.DrawLines(tick, new PointF[] {
                    new PointF(11 * s, 16 * s),
                    new PointF(14.5f * s, 19.8f * s),
                    new PointF(21.5f * s, 12 * s)
                });
            }
        }

        private static void DrawCategory(Graphics g, float s) {
            PointF[] tag = new PointF[] {
                new PointF(4 * s, 14 * s),
                new PointF(14 * s, 4 * s),
                new PointF(27 * s, 4 * s),
                new PointF(27 * s, 17 * s),
                new PointF(17 * s, 27 * s)
            };
            using (Brush fill = new SolidBrush(Brass))
            using (Pen border = RoundPen(Ink, Math.Max(1.2f, 2f * s)))
            using (Brush hole = new SolidBrush(Paper)) {
                g.FillPolygon(fill, tag);
                g.DrawPolygon(border, tag);
                g.FillEllipse(hole, 19.5f * s, 8.5f * s, 4.2f * s, 4.2f * s);
            }
        }

        private static void DrawNoteWrite(Graphics g, float s) {
            using (Brush paper = new SolidBrush(Paper))
            using (Pen inkPen = RoundPen(Ink, Math.Max(1.2f, 2f * s)))
            using (Pen brassPen = RoundPen(Brass, Math.Max(1.6f, 3.2f * s))) {
                using (GraphicsPath pad = RoundedRect(new RectangleF(4 * s, 5 * s, 18 * s, 23 * s), 2 * s)) {
                    g.FillPath(paper, pad);
                    g.DrawPath(inkPen, pad);
                }
                g.DrawLine(inkPen, 8 * s, 12 * s, 16 * s, 12 * s);
                g.DrawLine(inkPen, 8 * s, 17 * s, 14 * s, 17 * s);
                g.DrawLine(brassPen, 14 * s, 22 * s, 27 * s, 9 * s);
                g.DrawLine(inkPen, 12.5f * s, 23.5f * s, 14 * s, 22 * s);
            }
        }

        private static void DrawNoteCopy(Graphics g, float s) {
            using (Brush back = new SolidBrush(BrassSoft))
            using (Brush front = new SolidBrush(Paper))
            using (Pen inkPen = RoundPen(Ink, Math.Max(1.2f, 2f * s))) {
                using (GraphicsPath r1 = RoundedRect(new RectangleF(9 * s, 4 * s, 17 * s, 20 * s), 2 * s)) {
                    g.FillPath(back, r1);
                    g.DrawPath(inkPen, r1);
                }
                using (GraphicsPath r2 = RoundedRect(new RectangleF(5 * s, 9 * s, 17 * s, 19 * s), 2 * s)) {
                    g.FillPath(front, r2);
                    g.DrawPath(inkPen, r2);
                }
                g.DrawLine(inkPen, 8.5f * s, 15 * s, 18 * s, 15 * s);
                g.DrawLine(inkPen, 8.5f * s, 20 * s, 16 * s, 20 * s);
            }
        }

        private static void DrawCircleGlyph(Graphics g, float s, Color fillColor, Color glyphColor, string glyph) {
            using (Brush bg = new SolidBrush(fillColor))
            using (Pen border = new Pen(Brass, Math.Max(1f, 1.8f * s)))
            using (Brush fg = new SolidBrush(glyphColor))
            using (Font font = new Font("Segoe UI", Math.Max(6f, 18f * s), FontStyle.Bold, GraphicsUnit.Pixel))
            using (StringFormat fmt = new StringFormat()) {
                fmt.Alignment = StringAlignment.Center;
                fmt.LineAlignment = StringAlignment.Center;
                g.FillEllipse(bg, 2.5f * s, 2.5f * s, 27 * s, 27 * s);
                g.DrawEllipse(border, 2.5f * s, 2.5f * s, 27 * s, 27 * s);
                g.DrawString(glyph, font, fg, new RectangleF(2.5f * s, 2.5f * s, 27 * s, 27 * s), fmt);
            }
        }

        private static void DrawWizard(Graphics g, float s) {
            // Wand rod + 4-point brass star
            using (Pen rod = RoundPen(Ink, Math.Max(1.6f, 3.2f * s)))
            using (Brush tip = new SolidBrush(Brass)) {
                g.DrawLine(rod, 6 * s, 26 * s, 21 * s, 11 * s);
                PointF[] star = new PointF[] {
                    new PointF(23 * s, 3 * s),
                    new PointF(25 * s, 8 * s),
                    new PointF(30 * s, 10 * s),
                    new PointF(25 * s, 12 * s),
                    new PointF(23 * s, 17 * s),
                    new PointF(21 * s, 12 * s),
                    new PointF(16 * s, 10 * s),
                    new PointF(21 * s, 8 * s)
                };
                g.FillPolygon(tip, star);
            }
        }

        private static void DrawLog(Graphics g, float s) {
            using (Brush paper = new SolidBrush(Paper))
            using (Pen inkPen = RoundPen(Ink, Math.Max(1.2f, 2f * s)))
            using (Brush dot = new SolidBrush(Brass)) {
                using (GraphicsPath box = RoundedRect(new RectangleF(4 * s, 3 * s, 24 * s, 26 * s), 2.5f * s)) {
                    g.FillPath(paper, box);
                    g.DrawPath(inkPen, box);
                }
                for (int i = 0; i < 3; i++) {
                    float y = (9.5f + i * 6.5f) * s;
                    g.FillEllipse(dot, 7.5f * s, y - 1.8f * s, 3.6f * s, 3.6f * s);
                    g.DrawLine(inkPen, 13.5f * s, y, 24 * s, y);
                }
            }
        }

        private static void DrawSamples(Graphics g, float s) {
            using (Brush paper = new SolidBrush(BrassSoft))
            using (Pen inkPen = RoundPen(Ink, Math.Max(1.2f, 2f * s)))
            using (Brush inkBrush = new SolidBrush(Ink))
            using (Font font = new Font("Segoe UI", Math.Max(6f, 14f * s), FontStyle.Bold, GraphicsUnit.Pixel))
            using (StringFormat fmt = new StringFormat()) {
                fmt.Alignment = StringAlignment.Center;
                fmt.LineAlignment = StringAlignment.Center;
                using (GraphicsPath doc = RoundedRect(new RectangleF(5 * s, 3 * s, 22 * s, 26 * s), 2.5f * s)) {
                    g.FillPath(paper, doc);
                    g.DrawPath(inkPen, doc);
                }
                g.DrawString("M", font, inkBrush, new RectangleF(5 * s, 6 * s, 22 * s, 20 * s), fmt);
            }
        }

        private static void DrawSampleMails(Graphics g, float s) {
            using (Brush paper = new SolidBrush(Paper))
            using (Brush flap = new SolidBrush(BrassSoft))
            using (Pen inkPen = RoundPen(Ink, Math.Max(1.2f, 2f * s)))
            using (Pen brassPen = RoundPen(Brass, Math.Max(1.2f, 2.2f * s))) {
                RectangleF env = new RectangleF(3 * s, 7 * s, 26 * s, 18 * s);
                using (GraphicsPath r = RoundedRect(env, 2 * s)) {
                    g.FillPath(paper, r);
                    g.DrawPath(inkPen, r);
                }
                PointF[] tri = new PointF[] {
                    new PointF(4 * s, 8 * s),
                    new PointF(16 * s, 18 * s),
                    new PointF(28 * s, 8 * s)
                };
                g.FillPolygon(flap, tri);
                g.DrawLines(brassPen, tri);
            }
        }

        private static void DrawUpdate(Graphics g, float s) {
            using (Pen inkPen = RoundPen(Ink, Math.Max(1.5f, 2.8f * s)))
            using (Pen brassPen = RoundPen(Brass, Math.Max(1.5f, 2.8f * s))) {
                g.DrawArc(inkPen, 5 * s, 5 * s, 22 * s, 22 * s, -40, 210);
                g.DrawLines(inkPen, new PointF[] {
                    new PointF(20.5f * s, 6 * s),
                    new PointF(25.5f * s, 9 * s),
                    new PointF(25 * s, 3 * s)
                });
                g.DrawArc(brassPen, 5 * s, 5 * s, 22 * s, 22 * s, 175, 110);
            }
        }

        private static void DrawOpenFile(Graphics g, float s) {
            PointF[] tab = new PointF[] {
                new PointF(3 * s, 8 * s),
                new PointF(12 * s, 8 * s),
                new PointF(15 * s, 11 * s),
                new PointF(29 * s, 11 * s),
                new PointF(29 * s, 26 * s),
                new PointF(3 * s, 26 * s)
            };
            using (Brush fill = new SolidBrush(BrassSoft))
            using (Pen inkPen = RoundPen(Ink, Math.Max(1.2f, 2f * s))) {
                g.FillPolygon(fill, tab);
                g.DrawPolygon(inkPen, tab);
            }
        }

        private static void DrawPrint(Graphics g, float s) {
            using (Brush paper = new SolidBrush(Paper))
            using (Brush body = new SolidBrush(Ink))
            using (Pen inkPen = RoundPen(Ink, Math.Max(1.2f, 2f * s))) {
                g.FillRectangle(paper, 9 * s, 4 * s, 14 * s, 9 * s);
                g.DrawRectangle(inkPen, 9 * s, 4 * s, 14 * s, 9 * s);
                using (GraphicsPath printer = RoundedRect(new RectangleF(4 * s, 12 * s, 24 * s, 11 * s), 2 * s)) {
                    g.FillPath(body, printer);
                }
                g.FillRectangle(paper, 9 * s, 18 * s, 14 * s, 10 * s);
                g.DrawRectangle(inkPen, 9 * s, 18 * s, 14 * s, 10 * s);
            }
        }

        private static void DrawCompare(Graphics g, float s) {
            using (Brush left = new SolidBrush(BrassSoft))
            using (Brush right = new SolidBrush(Paper))
            using (Pen inkPen = RoundPen(Ink, Math.Max(1.2f, 2f * s))) {
                g.FillRectangle(left, 3 * s, 5 * s, 12 * s, 22 * s);
                g.DrawRectangle(inkPen, 3 * s, 5 * s, 12 * s, 22 * s);
                g.FillRectangle(right, 17 * s, 5 * s, 12 * s, 22 * s);
                g.DrawRectangle(inkPen, 17 * s, 5 * s, 12 * s, 22 * s);
            }
        }

        private static void DrawAttachments(Graphics g, float s) {
            using (Pen inkPen = RoundPen(Ink, Math.Max(1.4f, 2.4f * s))) {
                g.DrawLines(inkPen, new PointF[] {
                    new PointF(21 * s, 10 * s),
                    new PointF(12 * s, 19 * s),
                    new PointF(10 * s, 21 * s)
                });
                g.DrawArc(inkPen, 6 * s, 14 * s, 12 * s, 12 * s, 135, 180);
                g.DrawLine(inkPen, 15 * s, 23 * s, 25 * s, 13 * s);
                g.DrawArc(inkPen, 14 * s, 5 * s, 13 * s, 13 * s, -45, 180);
            }
        }

        private static void DrawPdfExport(Graphics g, float s) {
            using (Brush fill = new SolidBrush(ErrorRed))
            using (Pen border = new Pen(Ink, Math.Max(1f, 1.5f * s)))
            using (Brush white = new SolidBrush(Color.White))
            using (Font font = new Font("Segoe UI", Math.Max(6f, 9.5f * s), FontStyle.Bold, GraphicsUnit.Pixel))
            using (StringFormat fmt = new StringFormat()) {
                fmt.Alignment = StringAlignment.Center;
                fmt.LineAlignment = StringAlignment.Center;
                using (GraphicsPath badge = RoundedRect(new RectangleF(3 * s, 5 * s, 26 * s, 22 * s), 3 * s)) {
                    g.FillPath(fill, badge);
                    g.DrawPath(border, badge);
                }
                g.DrawString("PDF", font, white, new RectangleF(3 * s, 5 * s, 26 * s, 22 * s), fmt);
            }
        }

        private static void DrawReport(Graphics g, float s) {
            using (Brush paper = new SolidBrush(Paper))
            using (Pen inkPen = RoundPen(Ink, Math.Max(1.2f, 2f * s)))
            using (Pen brassPen = RoundPen(Brass, Math.Max(1.2f, 2.2f * s))) {
                using (GraphicsPath doc = RoundedRect(new RectangleF(5 * s, 3 * s, 22 * s, 26 * s), 2 * s)) {
                    g.FillPath(paper, doc);
                    g.DrawPath(inkPen, doc);
                }
                g.DrawLine(brassPen, 9 * s, 9 * s, 23 * s, 9 * s);
                g.DrawLine(inkPen, 9 * s, 15 * s, 23 * s, 15 * s);
                g.DrawLine(inkPen, 9 * s, 20 * s, 20 * s, 20 * s);
                g.DrawLine(inkPen, 9 * s, 25 * s, 17 * s, 25 * s);
            }
        }

        private static void DrawWarningBadge(Graphics g, float s) {
            PointF[] tri = new PointF[] {
                new PointF(16 * s, 3.5f * s),
                new PointF(28.5f * s, 26.5f * s),
                new PointF(3.5f * s, 26.5f * s)
            };
            using (Brush bg = new SolidBrush(WarnAmber))
            using (Pen border = RoundPen(Ink, Math.Max(1f, 1.5f * s)))
            using (Brush fg = new SolidBrush(Color.White))
            using (Font font = new Font("Segoe UI", Math.Max(7f, 15f * s), FontStyle.Bold, GraphicsUnit.Pixel))
            using (StringFormat fmt = new StringFormat()) {
                fmt.Alignment = StringAlignment.Center;
                fmt.LineAlignment = StringAlignment.Center;
                g.FillPolygon(bg, tri);
                g.DrawPolygon(border, tri);
                g.DrawString("!", font, fg, new RectangleF(3.5f * s, 10 * s, 25 * s, 17 * s), fmt);
            }
        }

        private static void DrawErrorBadge(Graphics g, float s) {
            using (Brush bg = new SolidBrush(ErrorRed))
            using (Pen ring = new Pen(Ink, Math.Max(1f, 1.5f * s)))
            using (Pen xPen = RoundPen(Color.White, Math.Max(1.8f, 3.4f * s))) {
                g.FillEllipse(bg, 2.5f * s, 2.5f * s, 27 * s, 27 * s);
                g.DrawEllipse(ring, 2.5f * s, 2.5f * s, 27 * s, 27 * s);
                g.DrawLine(xPen, 10.5f * s, 10.5f * s, 21.5f * s, 21.5f * s);
                g.DrawLine(xPen, 21.5f * s, 10.5f * s, 10.5f * s, 21.5f * s);
            }
        }

        private static void DrawNeutralBadge(Graphics g, float s) {
            using (Brush bg = new SolidBrush(BrassSoft))
            using (Pen ring = RoundPen(Brass, Math.Max(1.2f, 2.2f * s)))
            using (Brush dot = new SolidBrush(Ink)) {
                g.FillEllipse(bg, 3 * s, 3 * s, 26 * s, 26 * s);
                g.DrawEllipse(ring, 3 * s, 3 * s, 26 * s, 26 * s);
                g.FillEllipse(dot, 13 * s, 13 * s, 6 * s, 6 * s);
            }
        }
    }
}
