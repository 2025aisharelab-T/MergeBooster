using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace ExcelDiffAggregator
{
    // Shown after a merge instead of a message box: status banner, KPI cards, per-file bars, detected sheet layouts
    public class ResultDashboardDialog : Form
    {
        internal static readonly Color ColFilled = ColorTranslator.FromHtml("#6366F1");     // 채움 (primary)
        internal static readonly Color ColProtected = ColorTranslator.FromHtml("#94A3B8");  // 원본 보호
        internal static readonly Color ColConflict = ColorTranslator.FromHtml("#F59E0B");   // 충돌
        internal static readonly Color ColSkipped = ColorTranslator.FromHtml("#EC4899");    // 건너뛴 행 (secondary)

        private static readonly Color ColBg = ColorTranslator.FromHtml("#F8FAFC");
        private static readonly Color ColText = ColorTranslator.FromHtml("#0F172A");
        private static readonly Color ColMuted = ColorTranslator.FromHtml("#64748B");
        private static readonly Color ColBorder = ColorTranslator.FromHtml("#E2E8F0");

        public ResultDashboardDialog(ResultSummary s, Action<string> openFile)
        {
            this.SuspendLayout();
            this.AutoScaleDimensions = new SizeF(96F, 96F);
            this.AutoScaleMode = AutoScaleMode.Dpi;
            this.Text = "취합 결과";
            this.ClientSize = new Size(820, 640);
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.ShowIcon = false;
            this.StartPosition = FormStartPosition.CenterParent;
            this.BackColor = ColBg;
            this.Font = new Font("맑은 고딕", 9F);

            // ---- header ----
            Label title = new Label
            {
                Text = "취합 결과",
                Font = new Font("맑은 고딕", 15F, FontStyle.Bold),
                ForeColor = ColText,
                Location = new Point(20, 14),
                AutoSize = true
            };
            Label subtitle = new Label
            {
                Text = string.Format("{0}   ·   {1:yyyy-MM-dd HH:mm}   ·   소요 {2}{3}",
                    System.IO.Path.GetFileName(s.BasePath), s.FinishedAt, ResultSummary.FormatElapsed(s.Elapsed),
                    s.FillEmptyOnly ? "   ·   원본 보호 사용" : ""),
                ForeColor = ColMuted,
                Location = new Point(22, 50),
                Size = new Size(776, 20),
                AutoEllipsis = true
            };

            // ---- status banner ----
            bool review = s.NeedsReview;
            SoftPanel banner = new SoftPanel
            {
                Location = new Point(20, 78),
                Size = new Size(780, 66),
                BorderRadius = 16,
                BackColor = ColorTranslator.FromHtml(review ? "#FFFBEB" : "#EEF2FF"),
                BorderColor = ColorTranslator.FromHtml(review ? "#FDE68A" : "#C7D2FE")
            };
            Label bannerHead = new Label
            {
                Text = (review ? "확인할 항목이 있습니다 — " : "정상 완료 — ") + s.Headline,
                Font = new Font("맑은 고딕", 10.5F, FontStyle.Bold),
                ForeColor = ColorTranslator.FromHtml(review ? "#92400E" : "#3730A3"),
                BackColor = banner.BackColor,
                Location = new Point(16, 11),
                Size = new Size(750, 22),
                AutoEllipsis = true
            };
            List<string> notes = s.ReviewNotes();
            string detail = notes.Count > 0
                ? string.Join("   ·   ", notes.ToArray())
                : (s.FillEmptyOnly ? "원본에 값이 있던 칸, 머리글, 기준열은 하나도 바꾸지 않았습니다." : "덮어쓰기 모드로 실행했습니다.");
            Label bannerDetail = new Label
            {
                Text = detail,
                ForeColor = ColorTranslator.FromHtml(review ? "#B45309" : "#4F46E5"),
                BackColor = banner.BackColor,
                Location = new Point(18, 37),
                Size = new Size(748, 20),
                AutoEllipsis = true
            };
            ToolTip bannerTip = new ToolTip { AutoPopDelay = 20000 };
            bannerTip.SetToolTip(bannerHead, bannerHead.Text);
            bannerTip.SetToolTip(bannerDetail, string.Join(Environment.NewLine, notes.Count > 0 ? notes.ToArray() : new string[] { detail }));
            banner.Controls.Add(bannerHead);
            banner.Controls.Add(bannerDetail);

            // ---- KPI cards ----
            int cardW = 146, gap = 12, cardY = 158;
            Control[] cards = {
                KpiCard(20 + (cardW + gap) * 0, cardY, cardW, "채운 칸", s.Filled, ColFilled, "원본 빈 칸에 반영"),
                KpiCard(20 + (cardW + gap) * 1, cardY, cardW, "원본 보호", s.Protected, ColorTranslator.FromHtml("#475569"),
                    string.Format("값 {0} · 수식 {1}", s.BaseProtected, s.FormulaProtected)),
                KpiCard(20 + (cardW + gap) * 2, cardY, cardW, "충돌", s.ConflictKept + s.Superseded, ColorTranslator.FromHtml("#D97706"),
                    string.Format("기존 유지 {0} · 대체 {1}", s.ConflictKept, s.Superseded)),
                KpiCard(20 + (cardW + gap) * 3, cardY, cardW, "원본에 없는 행", s.NotInBase, ColorTranslator.FromHtml("#DB2777"), "추가하지 않음"),
                KpiCard(20 + (cardW + gap) * 4, cardY, cardW, "기준 불일치 행", s.Misaligned, ColorTranslator.FromHtml("#DB2777"), "행이 밀려 채우지 않음")
            };

            // ---- per-file bars ----
            SoftPanel fileCard = new SoftPanel { Location = new Point(20, 270), Size = new Size(780, 206), BorderRadius = 20 };
            Label fileTitle = SectionTitle("파일별 결과", 18, 12);
            Legend legend = new Legend { Location = new Point(330, 12), Size = new Size(434, 22), BackColor = Color.White };
            Panel barsHost = new Panel { Location = new Point(14, 42), Size = new Size(752, 152), AutoScroll = true, BackColor = Color.White };
            FileBarsChart bars = new FileBarsChart(s.Files) { Location = new Point(0, 0), Width = 732, BackColor = Color.White };
            bars.Height = bars.PreferredLogicalHeight();
            barsHost.Controls.Add(bars);
            fileCard.Controls.AddRange(new Control[] { fileTitle, legend, barsHost });

            // ---- sheet layouts ----
            SoftPanel sheetCard = new SoftPanel { Location = new Point(20, 488), Size = new Size(780, 92), BorderRadius = 20 };
            Label sheetTitle = SectionTitle("시트 인식", 18, 10);
            List<string> lines = new List<string>();
            for (int i = 0; i < s.Sheets.Count && i < 2; i++)
            {
                ResultSummary.SheetStat st = s.Sheets[i];
                lines.Add(string.Format("•  [{0}]  {1}   →   채운 칸 {2:N0}", st.Name, st.Layout, st.Filled));
            }
            if (s.Sheets.Count > 2) lines.Add(string.Format("•  외 {0}개 시트 (보고서의 '대시보드' 시트에서 전체 확인)", s.Sheets.Count - 2));
            if (lines.Count == 0) lines.Add("•  비교한 시트가 없습니다.");
            Label sheetText = new Label
            {
                Text = string.Join("\n", lines.ToArray()),
                ForeColor = ColText,
                BackColor = Color.White,
                Location = new Point(20, 34),
                Size = new Size(744, 52),
                AutoEllipsis = true
            };
            sheetCard.Controls.AddRange(new Control[] { sheetTitle, sheetText });

            // ---- footer ----
            string backup = string.IsNullOrEmpty(s.BackupPath) ? "백업: 만들지 않음" : "백업: " + System.IO.Path.GetFileName(s.BackupPath);
            Label footer = new Label
            {
                Text = backup,
                ForeColor = ColMuted,
                Location = new Point(22, 602),
                Size = new Size(420, 18),
                AutoEllipsis = true
            };

            bool hasReport = !string.IsNullOrEmpty(s.ReportPath) && System.IO.File.Exists(s.ReportPath);
            SoftButton btnReport = new SoftButton
            {
                Text = "변경 내역 보고서 열기",
                Location = new Point(504, 592),
                Size = new Size(184, 38),
                BorderRadius = 19,
                NormalColor = ColFilled,
                HoverColor = ColorTranslator.FromHtml("#4F46E5"),
                ForeColor = Color.White,
                Font = new Font("맑은 고딕", 9.5F, FontStyle.Bold),
                Enabled = hasReport
            };
            if (hasReport && openFile != null) btnReport.Click += (sender, e) => openFile(s.ReportPath);
            new ToolTip().SetToolTip(btnReport, hasReport ? System.IO.Path.GetFileName(s.ReportPath) : "보고서 생성 옵션이 꺼져 있습니다.");

            SoftButton btnClose = new SoftButton
            {
                Text = "닫기",
                Location = new Point(700, 592),
                Size = new Size(100, 38),
                BorderRadius = 12,
                NormalColor = ColorTranslator.FromHtml("#F1F5F9"),
                HoverColor = ColBorder,
                BorderColor = ColorTranslator.FromHtml("#CBD5E1"),
                BorderThickness = 1,
                ForeColor = ColText,
                Font = new Font("맑은 고딕", 9.5F, FontStyle.Bold)
            };
            btnClose.Click += (sender, e) => this.Close();
            this.CancelButton = null;
            this.KeyPreview = true;
            this.KeyDown += (sender, e) => { if (e.KeyCode == Keys.Escape) this.Close(); };

            this.Controls.AddRange(new Control[] { title, subtitle, banner });
            this.Controls.AddRange(cards);
            this.Controls.AddRange(new Control[] { fileCard, sheetCard, footer, btnReport, btnClose });
            this.ResumeLayout(false);
        }

        private static Label SectionTitle(string text, int x, int y)
        {
            return new Label
            {
                Text = text,
                Font = new Font("맑은 고딕", 10F, FontStyle.Bold),
                ForeColor = ColText,
                BackColor = Color.White,
                Location = new Point(x, y),
                AutoSize = true
            };
        }

        private static SoftPanel KpiCard(int x, int y, int w, string label, int value, Color accent, string caption)
        {
            SoftPanel card = new SoftPanel { Location = new Point(x, y), Size = new Size(w, 98), BorderRadius = 18 };
            Label l = new Label { Text = label, ForeColor = ColMuted, BackColor = Color.White, Location = new Point(14, 12), Size = new Size(w - 24, 18), AutoEllipsis = true };
            Label v = new Label
            {
                Text = value.ToString("N0"),
                Font = new Font("맑은 고딕", 20F, FontStyle.Bold),
                ForeColor = value > 0 ? accent : ColorTranslator.FromHtml("#CBD5E1"),
                BackColor = Color.White,
                Location = new Point(12, 32),
                Size = new Size(w - 20, 36)
            };
            Label c = new Label
            {
                Text = caption,
                Font = new Font("맑은 고딕", 8.5F),
                ForeColor = ColMuted,
                BackColor = Color.White,
                Location = new Point(14, 72),
                Size = new Size(w - 24, 18),
                AutoEllipsis = true
            };
            card.Controls.AddRange(new Control[] { l, v, c });
            return card;
        }

        // Colour key for the bars
        private class Legend : Control
        {
            public Legend()
            {
                this.SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true);
                this.Font = new Font("맑은 고딕", 8.5F);
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                Graphics g = e.Graphics;
                g.Clear(this.BackColor);
                g.SmoothingMode = SmoothingMode.AntiAlias;
                string[] names = { "채움", "원본 보호", "충돌", "건너뛴 행" };
                Color[] colors = { ColFilled, ColProtected, ColConflict, ColSkipped };
                int dot = SoftGraphics.Px(9);
                int x = this.Width;
                // Right-aligned: lay out from the right edge
                for (int i = names.Length - 1; i >= 0; i--)
                {
                    Size ts = TextRenderer.MeasureText(names[i], this.Font);
                    x -= ts.Width;
                    TextRenderer.DrawText(g, names[i], this.Font, new Point(x, (this.Height - ts.Height) / 2), ColMuted);
                    x -= dot + SoftGraphics.Px(4);
                    using (SolidBrush b = new SolidBrush(colors[i])) g.FillEllipse(b, x, (this.Height - dot) / 2, dot, dot);
                    x -= SoftGraphics.Px(14);
                }
            }
        }
    }

    // One stacked horizontal bar per modified file: filled / protected / conflict / skipped rows
    public class FileBarsChart : Control
    {
        private const int RowHeight = 36;
        private readonly List<ResultSummary.FileStat> files;
        private readonly ToolTip tip = new ToolTip { AutoPopDelay = 15000 };
        private int hoveredIndex = -1;

        public FileBarsChart(List<ResultSummary.FileStat> files)
        {
            this.files = files ?? new List<ResultSummary.FileStat>();
            this.SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        }

        // Height in logical pixels before DPI scaling (the form scales it)
        public int PreferredLogicalHeight()
        {
            return Math.Max(1, files.Count) * RowHeight + 4;
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (files.Count == 0) return;
            int rowH = Math.Max(1, this.Height / files.Count);
            int idx = e.Y / rowH;
            if (idx < 0 || idx >= files.Count) idx = -1;
            if (idx != hoveredIndex)
            {
                hoveredIndex = idx;
                tip.SetToolTip(this, idx >= 0 ? files[idx].Name + "\n" + FormatSummary(files[idx]) : "");
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            if (hoveredIndex != -1)
            {
                hoveredIndex = -1;
                tip.SetToolTip(this, "");
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) tip.Dispose();
            base.Dispose(disposing);
        }

        private static string FormatSummary(ResultSummary.FileStat f)
        {
            return f.Total == 0
                ? "변경 없음"
                : string.Format("채움 {0:N0}  ·  보호 {1:N0}  ·  충돌 {2:N0}  ·  건너뜀 {3:N0}", f.Filled, f.Protected, f.Conflict, f.SkippedRows);
        }

        // Shrinks the filename font (down to 6.5pt) so the full name stays readable without clipping;
        // wraps onto two lines only if an unusually long name still exceeds the column at 6.5pt.
        private static void DrawFileName(Graphics g, string name, Font baseFont, Rectangle rect, Color color)
        {
            TextFormatFlags singleFlags = TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine;
            for (float size = baseFont.Size; size >= 6.5f - 0.01f; size -= 0.5f)
            {
                using (Font f = Math.Abs(size - baseFont.Size) < 0.01f ? null : new Font(baseFont.FontFamily, size, baseFont.Style))
                {
                    Font use = f ?? baseFont;
                    if (TextRenderer.MeasureText(g, name, use, Size.Empty, TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine).Width <= rect.Width)
                    {
                        TextRenderer.DrawText(g, name, use, rect, color, singleFlags);
                        return;
                    }
                }
            }

            using (Font minFont = new Font(baseFont.FontFamily, 6.5f, baseFont.Style))
            {
                string wrapped = WrapTwoLines(g, name, minFont, rect.Width);
                TextRenderer.DrawText(g, wrapped, minFont, rect, color,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            }
        }

        private static string WrapTwoLines(Graphics g, string text, Font font, int maxWidth)
        {
            if (string.IsNullOrEmpty(text) || maxWidth <= 0) return text ?? "";
            int fit = 0;
            for (int len = 1; len <= text.Length; len++)
            {
                if (TextRenderer.MeasureText(g, text.Substring(0, len), font, Size.Empty, TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine).Width > maxWidth)
                    break;
                fit = len;
            }
            if (fit <= 0 || fit >= text.Length) return text;
            int split = fit;
            for (int i = fit; i >= Math.Max(1, fit - 8); i--)
            {
                char ch = text[i - 1];
                if (ch == ' ' || ch == '_' || ch == '-') { split = i; break; }
            }
            return text.Substring(0, split).TrimEnd() + "\n" + text.Substring(split).TrimStart();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(this.BackColor);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            Color muted = ColorTranslator.FromHtml("#64748B");
            Color text = ColorTranslator.FromHtml("#0F172A");

            if (files.Count == 0)
            {
                TextRenderer.DrawText(g, "취합한 수정본이 없습니다.", this.Font, new Point(SoftGraphics.Px(6), SoftGraphics.Px(8)), muted);
                return;
            }

            int rowH = this.Height / Math.Max(1, files.Count);
            int barH = SoftGraphics.Px(14);
            int max = 1;
            foreach (ResultSummary.FileStat f in files) max = Math.Max(max, f.Total);

            using (Font small = new Font(this.Font.FontFamily, 8.5F))
            {
                int valuesW = SoftGraphics.Px(120);
                foreach (ResultSummary.FileStat f in files)
                {
                    int w = TextRenderer.MeasureText(g, FormatSummary(f), small, Size.Empty, TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine).Width + SoftGraphics.Px(8);
                    if (w > valuesW) valuesW = w;
                }
                valuesW = Math.Min(SoftGraphics.Px(240), valuesW);
                int barW = Math.Min(SoftGraphics.Px(150), Math.Max(SoftGraphics.Px(80), (int)(this.Width * 0.21)));
                int nameW = Math.Max(SoftGraphics.Px(160), this.Width - barW - valuesW - SoftGraphics.Px(22));
                int barX = nameW + SoftGraphics.Px(10);
                barW = Math.Max(SoftGraphics.Px(40), this.Width - barX - valuesW - SoftGraphics.Px(10));

                for (int i = 0; i < files.Count; i++)
                {
                    ResultSummary.FileStat f = files[i];
                    int y = i * rowH;
                    Rectangle nameRect = new Rectangle(SoftGraphics.Px(4), y, nameW - SoftGraphics.Px(6), rowH);
                    DrawFileName(g, f.Name, this.Font, nameRect, text);

                    Rectangle track = new Rectangle(barX, y + (rowH - barH) / 2, barW, barH);
                    using (GraphicsPath path = SoftGraphics.RoundedPath(track, barH / 2))
                    {
                        using (SolidBrush b = new SolidBrush(ColorTranslator.FromHtml("#F1F5F9"))) g.FillPath(b, path);
                        Region oldClip = g.Clip;
                        g.SetClip(path);
                        int x = track.X;
                        int[] values = { f.Filled, f.Protected, f.Conflict, f.SkippedRows };
                        Color[] colors = { ResultDashboardDialog.ColFilled, ResultDashboardDialog.ColProtected, ResultDashboardDialog.ColConflict, ResultDashboardDialog.ColSkipped };
                        for (int k = 0; k < values.Length; k++)
                        {
                            if (values[k] <= 0) continue;
                            int w = Math.Max(SoftGraphics.Px(3), (int)Math.Round((double)track.Width * values[k] / max));
                            using (SolidBrush b = new SolidBrush(colors[k])) g.FillRectangle(b, x, track.Y, w, track.Height);
                            x += w;
                        }
                        g.Clip = oldClip;
                    }

                    string summary = FormatSummary(f);
                    Rectangle valRect = new Rectangle(this.Width - valuesW, y, valuesW - SoftGraphics.Px(2), rowH);
                    TextRenderer.DrawText(g, summary, small, valRect, muted,
                        TextFormatFlags.Right | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
                }
            }
        }
    }
}
