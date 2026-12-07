using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace ExcelDiffAggregator
{
    internal static class SoftGraphics
    {
        private static readonly float DpiScale = ReadDpiScale();

        private static float ReadDpiScale()
        {
            using (Graphics g = Graphics.FromHwnd(IntPtr.Zero))
            {
                return g.DpiX / 96f;
            }
        }

        // Converts a size designed at 96 DPI to device pixels
        public static int Px(int logical)
        {
            return (int)Math.Round(logical * DpiScale);
        }

        public static float Stroke(float logical)
        {
            return logical * DpiScale;
        }

        public static GraphicsPath RoundedPath(Rectangle rect, int radius)
        {
            GraphicsPath path = new GraphicsPath();
            int d = Math.Max(1, Math.Min(radius * 2, Math.Min(rect.Width, rect.Height)));
            path.AddArc(rect.X, rect.Y, d, d, 180, 90);
            path.AddArc(rect.Right - d, rect.Y, d, d, 270, 90);
            path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0, 90);
            path.AddArc(rect.X, rect.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }
    }

    // Soft & Emotional Aesthetic Button (Inherits Control directly to eliminate all Win32 black corner artifacts)
    public class SoftButton : Control
    {
        public int BorderRadius { get; set; }
        public Color NormalColor { get; set; }
        public Color HoverColor { get; set; }
        public Color BorderColor { get; set; }
        public int BorderThickness { get; set; }

        public Image ButtonImage { get; set; }

        private bool isHovered = false;
        private bool isPressed = false;

        public SoftButton()
        {
            this.SetStyle(
                ControlStyles.UserPaint |
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.DoubleBuffer |
                ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.SupportsTransparentBackColor,
                true
            );

            this.BorderRadius = 12;
            this.NormalColor = ColorTranslator.FromHtml("#6366F1"); // Soft Indigo (#6366F1)
            this.HoverColor = ColorTranslator.FromHtml("#4F46E5");
            this.BorderColor = Color.Transparent;
            this.BorderThickness = 0;
            this.BackColor = Color.Transparent;
            this.ForeColor = Color.White;
            this.Font = new Font("맑은 고딕", 9.5F, FontStyle.Bold);
            this.Cursor = Cursors.Hand;
            this.DoubleBuffered = true;

            this.MouseEnter += (s, e) => { isHovered = true; this.Invalidate(); };
            this.MouseLeave += (s, e) => { isHovered = false; isPressed = false; this.Invalidate(); };
            this.MouseDown += (s, e) => { if (e.Button == MouseButtons.Left) { isPressed = true; this.Invalidate(); } };
            this.MouseUp += (s, e) => { isPressed = false; this.Invalidate(); };
        }

        protected override void OnEnabledChanged(EventArgs e)
        {
            base.OnEnabledChanged(e);
            isHovered = false;
            isPressed = false;
            this.Invalidate();
        }

        protected override void OnGotFocus(EventArgs e)
        {
            base.OnGotFocus(e);
            this.Invalidate();
        }

        protected override void OnLostFocus(EventArgs e)
        {
            base.OnLostFocus(e);
            this.Invalidate();
        }

        protected override void OnChangeUICues(UICuesEventArgs e)
        {
            base.OnChangeUICues(e);
            this.Invalidate();
        }

        protected override bool IsInputKey(Keys keyData)
        {
            return keyData == Keys.Enter || keyData == Keys.Space || base.IsInputKey(keyData);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (e.KeyCode == Keys.Enter || e.KeyCode == Keys.Space)
            {
                e.Handled = true;
                this.OnClick(EventArgs.Empty);
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;

            // Paint parent background for 100% seamless transparent corners
            if (this.Parent != null)
            {
                using (SolidBrush parentBrush = new SolidBrush(this.Parent.BackColor))
                {
                    g.FillRectangle(parentBrush, this.ClientRectangle);
                }
            }

            int offset = SoftGraphics.Px(BorderThickness > 0 ? BorderThickness : 1);
            Rectangle rect = new Rectangle(offset, offset, this.Width - (offset * 2), this.Height - (offset * 2));

            using (GraphicsPath path = SoftGraphics.RoundedPath(rect, SoftGraphics.Px(BorderRadius)))
            {
                Color fill = !this.Enabled
                    ? ColorTranslator.FromHtml("#E2E8F0")
                    : (isPressed || isHovered ? HoverColor : NormalColor);
                Color textColor = this.Enabled ? this.ForeColor : ColorTranslator.FromHtml("#94A3B8");
                using (SolidBrush brush = new SolidBrush(fill))
                {
                    g.FillPath(brush, path);
                }

                if (this.Enabled && BorderThickness > 0 && BorderColor != Color.Transparent)
                {
                    using (Pen pen = new Pen(BorderColor, SoftGraphics.Stroke(BorderThickness)))
                    {
                        g.DrawPath(pen, path);
                    }
                }

                if (this.Focused && this.ShowFocusCues)
                {
                    Rectangle ringRect = Rectangle.Inflate(rect, -SoftGraphics.Px(2), -SoftGraphics.Px(2));
                    using (GraphicsPath ring = SoftGraphics.RoundedPath(ringRect, SoftGraphics.Px(Math.Max(1, BorderRadius - 2))))
                    using (Pen ringPen = new Pen(ColorTranslator.FromHtml("#818CF8"), SoftGraphics.Stroke(1.5f)))
                    {
                        g.DrawPath(ringPen, ring);
                    }
                }

                if (ButtonImage != null)
                {
                    Size textSize = TextRenderer.MeasureText(this.Text, this.Font);
                    int totalW = 24 + 6 + textSize.Width;
                    int startX = Math.Max(10, (this.Width - totalW) / 2);
                    int imgY = (this.Height - 24) / 2;

                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.DrawImage(ButtonImage, new Rectangle(startX, imgY, 24, 24));

                    Rectangle textRect = new Rectangle(startX + 28, 0, this.Width - (startX + 28), this.Height);
                    TextRenderer.DrawText(
                        g,
                        this.Text,
                        this.Font,
                        textRect,
                        textColor,
                        TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix
                    );
                }
                else
                {
                    TextRenderer.DrawText(
                        g,
                        this.Text,
                        this.Font,
                        this.ClientRectangle,
                        textColor,
                        TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix
                    );
                }
            }
        }
    }

    // Soft & Emotional Aesthetic Card Panel
    public class SoftPanel : Panel
    {
        public int BorderRadius { get; set; }
        public Color BorderColor { get; set; }

        public SoftPanel()
        {
            this.SetStyle(
                ControlStyles.UserPaint |
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.DoubleBuffer |
                ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.SupportsTransparentBackColor,
                true
            );

            this.BorderRadius = 16;
            this.BorderColor = ColorTranslator.FromHtml("#E2E8F0");
            this.BackColor = Color.White;
            this.DoubleBuffered = true;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;

            // Fill before enabling anti-aliasing so edge pixels are fully covered
            if (this.Parent != null)
            {
                using (SolidBrush parentBrush = new SolidBrush(this.Parent.BackColor))
                {
                    g.FillRectangle(parentBrush, this.ClientRectangle);
                }
            }

            g.SmoothingMode = SmoothingMode.AntiAlias;
            int inset = SoftGraphics.Px(1);
            Rectangle rect = new Rectangle(inset, inset, this.Width - inset * 2 - 1, this.Height - inset * 2 - 1);
            using (GraphicsPath path = SoftGraphics.RoundedPath(rect, SoftGraphics.Px(BorderRadius)))
            {
                using (SolidBrush b = new SolidBrush(this.BackColor))
                {
                    g.FillPath(b, path);
                }

                using (Pen pen = new Pen(BorderColor, SoftGraphics.Stroke(1f)))
                {
                    g.DrawPath(pen, path);
                }
            }
        }
    }

    // Read-only path display that keeps the file name visible by eliding the middle of long paths
    public class PathField : Control
    {
        public string Placeholder { get; set; }
        public Color PlaceholderColor { get; set; }

        private readonly ToolTip tip = new ToolTip();

        public PathField()
        {
            this.SetStyle(
                ControlStyles.UserPaint |
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.OptimizedDoubleBuffer,
                true
            );
            this.SetStyle(ControlStyles.Selectable, false);
            this.TabStop = false;
        }

        protected override void OnTextChanged(EventArgs e)
        {
            base.OnTextChanged(e);
            tip.SetToolTip(this, this.Text);
            this.Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.Clear(this.BackColor);
            bool empty = string.IsNullOrEmpty(this.Text);
            TextRenderer.DrawText(
                e.Graphics,
                empty ? Placeholder : this.Text,
                this.Font,
                this.ClientRectangle,
                empty ? PlaceholderColor : this.ForeColor,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                TextFormatFlags.PathEllipsis | TextFormatFlags.NoPrefix
            );
        }
    }

    // Drop-down list drawn to match the rounded input fields
    public class SoftComboBox : ComboBox
    {
        public int BorderRadius { get; set; }
        public Color BorderColor { get; set; }
        public Color FocusBorderColor { get; set; }
        public Color ArrowColor { get; set; }
        public Color ItemHighlightColor { get; set; }

        public SoftComboBox()
        {
            this.SetStyle(
                ControlStyles.UserPaint |
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.OptimizedDoubleBuffer,
                true
            );
            this.DropDownStyle = ComboBoxStyle.DropDownList;
            this.DrawMode = DrawMode.OwnerDrawFixed;
            this.ItemHeight = SoftGraphics.Px(28);
            this.BorderRadius = 8;
        }

        protected override void OnSelectedIndexChanged(EventArgs e)
        {
            base.OnSelectedIndexChanged(e);
            this.Invalidate();
        }

        protected override void OnDropDownClosed(EventArgs e)
        {
            base.OnDropDownClosed(e);
            this.Invalidate();
        }

        protected override void OnGotFocus(EventArgs e)
        {
            base.OnGotFocus(e);
            this.Invalidate();
        }

        protected override void OnLostFocus(EventArgs e)
        {
            base.OnLostFocus(e);
            this.Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;

            // Fill before enabling anti-aliasing so edge pixels are fully covered
            if (this.Parent != null)
            {
                using (SolidBrush parentBrush = new SolidBrush(this.Parent.BackColor))
                {
                    g.FillRectangle(parentBrush, this.ClientRectangle);
                }
            }

            g.SmoothingMode = SmoothingMode.AntiAlias;
            int inset = SoftGraphics.Px(1);
            Rectangle rect = new Rectangle(inset, inset, this.Width - inset * 2 - 1, this.Height - inset * 2 - 1);
            using (GraphicsPath path = SoftGraphics.RoundedPath(rect, SoftGraphics.Px(BorderRadius)))
            {
                using (SolidBrush fill = new SolidBrush(this.BackColor))
                {
                    g.FillPath(fill, path);
                }
                using (Pen border = new Pen(this.Focused ? FocusBorderColor : BorderColor, SoftGraphics.Stroke(1f)))
                {
                    g.DrawPath(border, path);
                }
            }

            string text = this.SelectedItem == null ? "" : this.SelectedItem.ToString();
            TextRenderer.DrawText(
                g,
                text,
                this.Font,
                new Rectangle(SoftGraphics.Px(10), 0, this.Width - SoftGraphics.Px(38), this.Height),
                this.ForeColor,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix
            );

            int cx = this.Width - SoftGraphics.Px(18);
            int cy = this.Height / 2;
            int arrowHalfWidth = SoftGraphics.Px(4);
            int arrowHalfHeight = SoftGraphics.Px(2);
            using (Pen arrow = new Pen(ArrowColor, SoftGraphics.Stroke(1.5f)))
            {
                g.DrawLines(arrow, new[] {
                    new Point(cx - arrowHalfWidth, cy - arrowHalfHeight),
                    new Point(cx, cy + arrowHalfHeight),
                    new Point(cx + arrowHalfWidth, cy - arrowHalfHeight)
                });
            }
        }

        protected override void OnDrawItem(DrawItemEventArgs e)
        {
            if (e.Index < 0) return;

            bool highlighted = (e.State & DrawItemState.Selected) != 0;
            using (SolidBrush fill = new SolidBrush(highlighted ? ItemHighlightColor : this.BackColor))
            {
                e.Graphics.FillRectangle(fill, e.Bounds);
            }

            Rectangle textRect = new Rectangle(e.Bounds.X + SoftGraphics.Px(10), e.Bounds.Y, e.Bounds.Width - SoftGraphics.Px(12), e.Bounds.Height);
            TextRenderer.DrawText(
                e.Graphics,
                this.Items[e.Index].ToString(),
                this.Font,
                textRect,
                this.ForeColor,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix
            );
        }
    }

    // Soft macOS Style Terminal Panel
    public class SoftTerminalPanel : Panel
    {
        private static readonly Font TitleFont = new Font("Consolas", 8.5F, FontStyle.Bold);

        public int BorderRadius { get; set; }

        public SoftTerminalPanel()
        {
            this.SetStyle(
                ControlStyles.UserPaint |
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.DoubleBuffer |
                ControlStyles.OptimizedDoubleBuffer,
                true
            );

            this.BorderRadius = 14;
            this.BackColor = ColorTranslator.FromHtml("#0F172A");
            this.DoubleBuffered = true;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;

            // Fill before enabling anti-aliasing so edge pixels are fully covered
            if (this.Parent != null)
            {
                using (SolidBrush parentBrush = new SolidBrush(this.Parent.BackColor))
                {
                    g.FillRectangle(parentBrush, this.ClientRectangle);
                }
            }

            g.SmoothingMode = SmoothingMode.AntiAlias;
            int inset = SoftGraphics.Px(1);
            Rectangle rect = new Rectangle(inset, inset, this.Width - inset * 2 - 1, this.Height - inset * 2 - 1);
            using (GraphicsPath path = SoftGraphics.RoundedPath(rect, SoftGraphics.Px(BorderRadius)))
            {
                using (SolidBrush mainBrush = new SolidBrush(ColorTranslator.FromHtml("#0F172A")))
                {
                    g.FillPath(mainBrush, path);
                }

                // Title bar background, following the panel's rounded top corners
                int d = Math.Max(1, SoftGraphics.Px(BorderRadius) * 2);
                int titleHeight = SoftGraphics.Px(34);
                if (this.Height <= SoftGraphics.Px(42))
                {
                    using (SolidBrush titleBrush = new SolidBrush(ColorTranslator.FromHtml("#1E293B")))
                    {
                        g.FillPath(titleBrush, path);
                    }
                    titleHeight = this.Height;
                }
                else
                {
                    using (GraphicsPath titlePath = new GraphicsPath())
                    using (SolidBrush titleBrush = new SolidBrush(ColorTranslator.FromHtml("#1E293B")))
                    {
                        titlePath.AddArc(rect.X, rect.Y, d, d, 180, 90);
                        titlePath.AddArc(rect.Right - d, rect.Y, d, d, 270, 90);
                        titlePath.AddLine(rect.Right, rect.Y + titleHeight, rect.X, rect.Y + titleHeight);
                        titlePath.CloseFigure();
                        g.FillPath(titleBrush, titlePath);
                    }
                }

                // macOS Traffic Lights
                int lightY = SoftGraphics.Px(11);
                int lightSize = SoftGraphics.Px(12);
                using (SolidBrush bRed = new SolidBrush(ColorTranslator.FromHtml("#EF4444")))
                    g.FillEllipse(bRed, SoftGraphics.Px(14), lightY, lightSize, lightSize);
                using (SolidBrush bYellow = new SolidBrush(ColorTranslator.FromHtml("#F59E0B")))
                    g.FillEllipse(bYellow, SoftGraphics.Px(32), lightY, lightSize, lightSize);
                using (SolidBrush bGreen = new SolidBrush(ColorTranslator.FromHtml("#10B981")))
                    g.FillEllipse(bGreen, SoftGraphics.Px(50), lightY, lightSize, lightSize);

                TextRenderer.DrawText(
                    g,
                    "Terminal — Execution & Conflict Logs",
                    TitleFont,
                    new Rectangle(0, 0, this.Width, titleHeight),
                    ColorTranslator.FromHtml("#94A3B8"),
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix
                );

                using (Pen pen = new Pen(ColorTranslator.FromHtml("#334155"), SoftGraphics.Stroke(1f)))
                {
                    g.DrawPath(pen, path);
                }
            }
        }
    }

    public enum ProgressState
    {
        Idle,
        Running,
        Done,
        Error
    }

    // Status line (what is happening + percent) above a pill-shaped progress track
    public class SoftProgressBar : Control
    {
        private static readonly Font PercentFont = new Font("맑은 고딕", 9.5F, FontStyle.Bold);

        private int percent;
        private string status = "";
        private ProgressState state = ProgressState.Idle;

        public int Percent { get { return percent; } }
        public ProgressState State { get { return state; } }

        public SoftProgressBar()
        {
            this.SetStyle(
                ControlStyles.UserPaint |
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.ResizeRedraw,
                true
            );
            this.DoubleBuffered = true;
            this.TabStop = false;
        }

        public void SetProgress(ProgressState newState, int newPercent, string newStatus)
        {
            newPercent = Math.Max(0, Math.Min(100, newPercent));
            newStatus = newStatus ?? "";
            if (newState == state && newPercent == percent && newStatus == status) return;

            state = newState;
            percent = newPercent;
            status = newStatus;
            this.Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;

            if (this.Parent != null)
            {
                using (SolidBrush parentBrush = new SolidBrush(this.Parent.BackColor))
                {
                    g.FillRectangle(parentBrush, this.ClientRectangle);
                }
            }

            Color fillColor;
            Color statusColor;
            Color percentColor;
            switch (state)
            {
                case ProgressState.Running:
                    fillColor = ColorTranslator.FromHtml("#6366F1");     // primary
                    statusColor = ColorTranslator.FromHtml("#334155");
                    percentColor = ColorTranslator.FromHtml("#4F46E5");
                    break;
                case ProgressState.Done:
                    fillColor = ColorTranslator.FromHtml("#10B981");     // emerald
                    statusColor = ColorTranslator.FromHtml("#334155");
                    percentColor = ColorTranslator.FromHtml("#059669");
                    break;
                case ProgressState.Error:
                    fillColor = ColorTranslator.FromHtml("#DC2626");     // rose
                    statusColor = ColorTranslator.FromHtml("#DC2626");
                    percentColor = ColorTranslator.FromHtml("#DC2626");
                    break;
                default:
                    fillColor = ColorTranslator.FromHtml("#CBD5E1");
                    statusColor = ColorTranslator.FromHtml("#94A3B8");
                    percentColor = ColorTranslator.FromHtml("#94A3B8");
                    break;
            }

            int trackHeight = SoftGraphics.Px(8);
            int trackBottomGap = SoftGraphics.Px(1);
            int trackY = this.Height - trackHeight - trackBottomGap;
            int textHeight = Math.Max(1, trackY - SoftGraphics.Px(1));
            int percentWidth = SoftGraphics.Px(48);

            TextRenderer.DrawText(
                g,
                status,
                this.Font,
                new Rectangle(0, 0, Math.Max(1, this.Width - percentWidth), textHeight),
                statusColor,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix
            );
            TextRenderer.DrawText(
                g,
                percent + "%",
                PercentFont,
                new Rectangle(this.Width - percentWidth, 0, percentWidth, textHeight),
                percentColor,
                TextFormatFlags.Right | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix
            );

            Rectangle track = new Rectangle(0, trackY, this.Width - 1, trackHeight);
            using (GraphicsPath trackPath = SoftGraphics.RoundedPath(track, trackHeight / 2))
            using (SolidBrush trackBrush = new SolidBrush(ColorTranslator.FromHtml("#E2E8F0")))
            {
                g.FillPath(trackBrush, trackPath);
            }

            if (percent > 0 || state == ProgressState.Done)
            {
                // Never narrower than the pill's own height, otherwise a low percent draws as a sliver
                int fillWidth = Math.Max(trackHeight, (int)Math.Round(track.Width * percent / 100.0));
                Rectangle fill = new Rectangle(track.X, track.Y, Math.Min(track.Width, fillWidth), track.Height);
                using (GraphicsPath fillPath = SoftGraphics.RoundedPath(fill, trackHeight / 2))
                using (SolidBrush fillBrush = new SolidBrush(fillColor))
                {
                    g.FillPath(fillBrush, fillPath);
                }
            }
        }
    }

    public class ColorChipButton : Control
    {
        public Color FillColor { get; set; }
        public int OleColor { get; set; }
        public string ColorName { get; set; }
        private bool isSelected = false;

        public bool IsSelected
        {
            get { return isSelected; }
            set { isSelected = value; this.Invalidate(); }
        }

        public ColorChipButton(Color fill, int ole, string name)
        {
            this.SetStyle(
                ControlStyles.UserPaint |
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.DoubleBuffer |
                ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.SupportsTransparentBackColor,
                true
            );

            this.FillColor = fill;
            this.OleColor = ole;
            this.ColorName = name;
            this.Size = new Size(24, 24);
            this.TabStop = false;
            this.Cursor = Cursors.Hand;
            this.DoubleBuffered = true;

            ToolTip tt = new ToolTip();
            tt.SetToolTip(this, name);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            if (this.Parent != null)
            {
                using (SolidBrush parentBrush = new SolidBrush(this.Parent.BackColor))
                {
                    g.FillRectangle(parentBrush, this.ClientRectangle);
                }
            }

            Rectangle rect = new Rectangle(SoftGraphics.Px(2), SoftGraphics.Px(2), SoftGraphics.Px(20), SoftGraphics.Px(20));
            using (SolidBrush b = new SolidBrush(FillColor))
            {
                g.FillEllipse(b, rect);
            }

            if (isSelected)
            {
                using (Pen pen = new Pen(ColorTranslator.FromHtml("#6366F1"), SoftGraphics.Stroke(2f)))
                {
                    g.DrawEllipse(pen, rect);
                }
                TextRenderer.DrawText(g, "✓", new Font("맑은 고딕", 8F, FontStyle.Bold), new Rectangle(0, 0, this.Width, this.Height), Color.FromArgb(15, 23, 42), TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
            }
            else
            {
                using (Pen pen = new Pen(Color.FromArgb(203, 213, 225), SoftGraphics.Stroke(1f)))
                {
                    g.DrawEllipse(pen, rect);
                }
            }
        }
    }

    // Render User's Exact 3D Color Rocket Emoji PNG Control
    public class ColorRocketIcon : Control
    {
        private Image rocketImg;

        public ColorRocketIcon()
        {
            this.SetStyle(
                ControlStyles.UserPaint |
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.DoubleBuffer |
                ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.SupportsTransparentBackColor,
                true
            );
            this.Size = new Size(28, 28);
            this.TabStop = false;
            this.BackColor = Color.Transparent;
            this.DoubleBuffered = true;

            // Load embedded rocket PNG first so a standalone MergeBooster.exe displays the icon anywhere
            try
            {
                using (System.IO.Stream rs = System.Reflection.Assembly.GetExecutingAssembly().GetManifestResourceStream("MergeBooster.rocket_hd.png"))
                {
                    if (rs != null)
                    {
                        using (Image tmp = Image.FromStream(rs)) rocketImg = new Bitmap(tmp);
                    }
                }
            }
            catch { }

            if (rocketImg == null)
            {
                string appDir = AppDomain.CurrentDomain.BaseDirectory;
                string p = System.IO.Path.Combine(appDir, "rocket_hd.png");
                if (!System.IO.File.Exists(p)) p = System.IO.Path.Combine(appDir, "rocket.png");
                if (System.IO.File.Exists(p))
                {
                    try { rocketImg = Image.FromFile(p); } catch { }
                }
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.HighQuality;
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;

            if (this.Parent != null)
            {
                using (SolidBrush parentBrush = new SolidBrush(this.Parent.BackColor))
                {
                    g.FillRectangle(parentBrush, this.ClientRectangle);
                }
            }

            if (rocketImg != null)
            {
                g.DrawImage(rocketImg, this.ClientRectangle);
            }
        }
    }

    // Modified-file list entry: shows the file name and folder, keeps the full path for processing
    internal sealed class ModFileEntry
    {
        public readonly string FullPath;

        public ModFileEntry(string fullPath)
        {
            FullPath = fullPath;
        }

        public override string ToString()
        {
            string directory = System.IO.Path.GetDirectoryName(FullPath);
            string folder = System.IO.Path.GetFileName(directory);
            if (string.IsNullOrEmpty(folder)) folder = directory;
            return System.IO.Path.GetFileName(FullPath) + "   ·   " + folder;
        }
    }

    public class MainForm : Form
    {
        [DllImport("uxtheme.dll", CharSet = CharSet.Unicode)]
        private static extern int SetWindowTheme(IntPtr hWnd, string appName, string idList);

        // Grey example text laid over an empty box (call after the box is added to its panel).
        // It is a separate label, so it is never part of box.Text and never used as a value.
        private static Label SetPlaceholder(TextBox box, string text)
        {
            Control host = box.Parent;
            Label hint = new Label
            {
                Text = text,
                AutoSize = false,
                Padding = Padding.Empty,
                TextAlign = box.TextAlign == HorizontalAlignment.Center ? ContentAlignment.MiddleCenter : ContentAlignment.MiddleLeft,
                Font = box.Font,
                ForeColor = ColorTranslator.FromHtml("#A0AEC0"),
                BackColor = box.BackColor,
                Cursor = Cursors.IBeam
            };
            host.Controls.Add(hint);
            hint.BringToFront();
            // Fill the rounded panel (inside its border) and center both the hint and the box
            // vertically, recomputed on layout so DPI scaling cannot push them off-center.
            Action place = () =>
            {
                int inset = 2;
                hint.Bounds = new Rectangle(inset, inset, host.ClientSize.Width - inset * 2, host.ClientSize.Height - inset * 2);
                box.Top = (host.ClientSize.Height - box.Height) / 2;
            };
            host.Layout += (s, e) => place();
            host.Resize += (s, e) => place();
            place();
            Action refresh = () => hint.Visible = box.Text.Length == 0 && !box.Focused;
            hint.Click += (s, e) => box.Focus();
            box.GotFocus += (s, e) => refresh();
            box.LostFocus += (s, e) => refresh();
            box.TextChanged += (s, e) => refresh();
            return hint;
        }

        private PathField txtBasePath;
        private CheckedListBox lstModFiles;
        private Label lblModEmpty;
        private TextBox txtSheetName;
        private CheckBox chkHighlight;
        private CheckBox chkComment;
        private CheckBox chkAutoBackup;
        private SoftComboBox cboConflictPolicy;
        private TextBox txtKeyColumns;
        private MergeOptions lastRunOptions;   // 결과 대시보드에 원본 경로·수정본 순서를 넘기기 위해 보관
        private NumericUpDown numHeaderRow;
        private CheckBox chkProtectFormulas;
        private CheckBox chkPreview;
        private RadioButton rdoFillEmpty;
        private RadioButton rdoUpdate;
        private SoftButton btnAnalyzeBase;
        private Label lblBaseSettings;
        private BackgroundWorker analyzeWorker;
        // 기준파일 대시보드에서 정한 시트별 기준열·머리글 행 (sheetSettingsPath 파일에만 적용)
        private Dictionary<string, SheetSetting> sheetSettings = new Dictionary<string, SheetSetting>(StringComparer.Ordinal);
        private string sheetSettingsPath = "";
        private CheckBox chkIgnoreSpace;
        private CheckBox chkIgnoreCase;
        private CheckBox chkCompareNumbers;
        private NumericUpDown numTolerance;
        private TextBox txtExcludeCols;
        private CheckBox chkReport;
        private SoftButton btnRestore;
        private List<ColorChipButton> colorChips = new List<ColorChipButton>();
        private int selectedColorOle = 13431551;
        private SoftButton btnRun;
        private SoftButton btnReset;
        private SoftButton btnClearBoth;
        private SoftPanel grpOpts;
        private SoftButton btnToggleOpts;
        private Label lblOptsSummary;
        private Control[] optsBodyControls;
        private bool optsExpanded = false;
        private SoftTerminalPanel pnlConsole;
        private SoftButton btnToggleLog;
        private bool logExpanded = false;
        private TextBox txtLog;
        private SoftProgressBar progressBar;
        private BackgroundWorker worker;
        private BackgroundWorker resetWorker;

        private const int OptsCollapsedHeight = 46;
        private const int OptsExpandedHeight = 324;
        private const int LogCollapsedHeight = 36;
        private const int LogExpandedHeight = 132;

        public MainForm()
        {
            InitializeComponent();
        }

        private void InitializeComponent()
        {
            // Soft Rounded Emotional Design Tokens (from design.md)
            Color colBg = ColorTranslator.FromHtml("#F8FAFC");              // Light Slate Background
            Color colSurface = ColorTranslator.FromHtml("#FFFFFF");         // Pure White Card Surface
            Color colPrimary = ColorTranslator.FromHtml("#6366F1");         // Soft Indigo (#6366F1)
            Color colPrimaryHover = ColorTranslator.FromHtml("#4F46E5");
            Color colDangerBg = ColorTranslator.FromHtml("#FEF2F2");        // Soft Pink Rose-50 (#FEF2F2)
            Color colDangerHover = ColorTranslator.FromHtml("#FEE2E2");
            Color colDangerBorder = ColorTranslator.FromHtml("#FCA5A5");   // Rose-300
            Color colDangerText = ColorTranslator.FromHtml("#DC2626");     // Rose-600
            Color colSecondaryBg = ColorTranslator.FromHtml("#F1F5F9");      // Soft Slate-100
            Color colSecondaryHover = ColorTranslator.FromHtml("#E2E8F0");
            Color colSecondaryBorder = ColorTranslator.FromHtml("#CBD5E1"); // Slate-300
            Color colSecondaryText = ColorTranslator.FromHtml("#334155");   // Slate-700
            Color colTextDark = ColorTranslator.FromHtml("#0F172A");        // Deep Navy Black
            Color colTextMuted = ColorTranslator.FromHtml("#64748B");       // Muted Gray
            Color colBorder = ColorTranslator.FromHtml("#E2E8F0");          // Subtle Light Border
            Color colConsoleBg = ColorTranslator.FromHtml("#0F172A");       // Slate-900 Dark Terminal
            Color colConsoleFg = ColorTranslator.FromHtml("#38BDF8");       // Crisp Sky Blue

            this.SuspendLayout();
            this.AutoScaleDimensions = new SizeF(96F, 96F);
            this.AutoScaleMode = AutoScaleMode.Dpi;
            this.Text = "머지부스터 (Merge Booster)";
            this.ClientSize = new Size(744, 588);
            this.FormBorderStyle = FormBorderStyle.FixedSingle; // 창 크기 고정 원복!
            this.MaximizeBox = false;                       // 최대화 버튼 비활성화 원복!
            this.StartPosition = FormStartPosition.CenterScreen;
            this.Font = new Font("맑은 고딕", 9F, FontStyle.Regular);
            this.BackColor = colBg;

            // Load window icon: use embedded executable icon first, then optional adjacent app_icon.ico
            try
            {
                Icon exeIcon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
                if (exeIcon != null)
                {
                    this.Icon = exeIcon;
                    this.ShowIcon = true;
                }
            }
            catch { }
            if (this.Icon == null)
            {
                string iconPath = System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "app_icon.ico");
                if (System.IO.File.Exists(iconPath))
                {
                    try
                    {
                        this.Icon = new Icon(iconPath);
                        this.ShowIcon = true;
                    }
                    catch { }
                }
            }

            Func<int, int, SoftPanel> createCard = (top, height) => new SoftPanel
            {
                Location = new Point(24, top),
                Size = new Size(696, height),
                BorderRadius = 16,
                BorderColor = colBorder,
                BackColor = colSurface
            };

            Func<string, Label> createCardTitle = text => new Label
            {
                Text = text,
                Location = new Point(20, 14),
                Font = new Font("맑은 고딕", 10F, FontStyle.Bold),
                ForeColor = colTextDark,
                AutoSize = true
            };

            Func<string, Point, Size, SoftButton> createSecondaryButton = (text, location, size) => new SoftButton
            {
                Text = text,
                Location = location,
                Size = size,
                BorderRadius = 10,
                NormalColor = colSecondaryBg,
                HoverColor = colSecondaryHover,
                BorderColor = colSecondaryBorder,
                BorderThickness = 1,
                ForeColor = colSecondaryText,
                Font = new Font("맑은 고딕", 9F, FontStyle.Bold)
            };

            // Header
            Panel pnlHeader = new Panel
            {
                Location = new Point(24, 14),
                Size = new Size(696, 60),
                BackColor = colBg
            };

            // User's Exact 3D Color Rocket Emoji PNG Control
            ColorRocketIcon rocketImg = new ColorRocketIcon
            {
                Location = new Point(2, 3)
            };
            pnlHeader.Controls.Add(rocketImg);

            Label lblTitle = new Label
            {
                Text = "머지부스터 (Merge Booster)",
                Font = new Font("맑은 고딕", 14.5F, FontStyle.Bold),
                ForeColor = colTextDark,
                Location = new Point(34, 2),
                AutoSize = true
            };
            pnlHeader.Controls.Add(lblTitle);

            Label lblVersion = new Label
            {
                Text = "v3.5 Merge Engine",
                Font = new Font("맑은 고딕", 8.5F, FontStyle.Regular),
                ForeColor = colTextMuted,
                Location = new Point(426, 8),
                Size = new Size(156, 20),
                TextAlign = ContentAlignment.MiddleRight
            };
            pnlHeader.Controls.Add(lblVersion);

            SoftButton btnManual = new SoftButton
            {
                Text = "사용방법",
                Location = new Point(592, 3),
                Size = new Size(104, 30),
                BorderRadius = 15,
                NormalColor = ColorTranslator.FromHtml("#EEF2FF"),
                HoverColor = ColorTranslator.FromHtml("#E0E7FF"),
                BorderColor = ColorTranslator.FromHtml("#A5B4FC"),
                BorderThickness = 1,
                ForeColor = colPrimaryHover,
                Font = new Font("맑은 고딕", 9F, FontStyle.Bold)
            };
            btnManual.Click += (s, e) => OpenManual();
            new ToolTip().SetToolTip(btnManual, "머지부스터 사용방법(매뉴얼)을 엽니다. (F1)");
            pnlHeader.Controls.Add(btnManual);

            Label lblSubTitle = new Label
            {
                Text = "퇴근 시간을 앞당기는 강력한 엔진! 취합은 머지부스터에 맡기고 여유롭게 커피 한잔 어때요?",
                Font = new Font("맑은 고딕", 9F, FontStyle.Regular),
                ForeColor = colTextMuted,
                Location = new Point(36, 36),
                AutoSize = true
            };
            pnlHeader.Controls.Add(lblSubTitle);
            this.Controls.Add(pnlHeader);

            // Group 1: Base Reference File Card
            SoftPanel grpBase = createCard(82, 90);
            Label lblGrp1Title = createCardTitle("1. 원본(기준) 엑셀 파일 지정");

            SoftPanel pnlTxtBase = new SoftPanel
            {
                Location = new Point(20, 42),
                Size = new Size(212, 36),
                BorderRadius = 10,
                BorderColor = colSecondaryBorder,
                BackColor = colBg
            };
            txtBasePath = new PathField
            {
                Location = new Point(12, 6),
                Size = new Size(188, 24),
                Font = new Font("맑은 고딕", 9F),
                BackColor = colBg,
                ForeColor = colTextDark,
                Placeholder = "원본 엑셀 파일을 선택하세요",
                PlaceholderColor = colTextMuted
            };
            pnlTxtBase.Controls.Add(txtBasePath);

            SoftButton btnSelectBase = createSecondaryButton("찾아보기...", new Point(240, 42), new Size(96, 36));
            btnSelectBase.Click += (s, e) => {
                OpenFileDialog dlg = new OpenFileDialog { Filter = "Excel Files|*.xlsx;*.xlsm;*.xls" };
                if (dlg.ShowDialog() == DialogResult.OK) txtBasePath.Text = dlg.FileName;
            };

            btnAnalyzeBase = new SoftButton
            {
                Text = "기준파일 분석",
                Location = new Point(344, 42),
                Size = new Size(124, 36),
                BorderRadius = 10,
                NormalColor = ColorTranslator.FromHtml("#EEF2FF"),
                HoverColor = ColorTranslator.FromHtml("#E0E7FF"),
                BorderColor = ColorTranslator.FromHtml("#A5B4FC"),
                BorderThickness = 1,
                ForeColor = colPrimaryHover,
                Font = new Font("맑은 고딕", 9F, FontStyle.Bold)
            };
            btnAnalyzeBase.Click += BtnAnalyzeBase_Click;
            new ToolTip { AutoPopDelay = 15000 }.SetToolTip(btnAnalyzeBase,
                "기준파일 대시보드를 엽니다.\n시트별 구조, 열별 빈 칸, 수식·샘플값, 기준열 상태를 확인하고\n시트마다 기준열과 머리글 행을 직접 정할 수 있습니다.");

            SoftButton btnOpenBase = createSecondaryButton("엑셀 열기", new Point(476, 42), new Size(96, 36));
            btnOpenBase.Click += (s, e) => {
                OpenExcelFile(txtBasePath.Text);
            };

            btnRestore = createSecondaryButton("백업 복원", new Point(580, 42), new Size(96, 36));
            btnRestore.Click += BtnRestore_Click;
            new ToolTip().SetToolTip(btnRestore, "자동 백업 목록에서 골라 원본을 이전 상태로 되돌립니다.");

            lblBaseSettings = new Label
            {
                Text = "",
                Font = new Font("맑은 고딕", 8.5F, FontStyle.Regular),
                ForeColor = colPrimaryHover,
                Location = new Point(260, 15),
                Size = new Size(416, 18),
                TextAlign = ContentAlignment.MiddleRight,
                AutoEllipsis = true
            };
            txtBasePath.TextChanged += (s, e) =>
            {
                // Per-sheet settings belong to the file they were made for
                if (!string.Equals(txtBasePath.Text, sheetSettingsPath, StringComparison.OrdinalIgnoreCase)) ClearSheetSettings();
            };

            grpBase.Controls.AddRange(new Control[] { lblGrp1Title, lblBaseSettings, pnlTxtBase, btnSelectBase, btnAnalyzeBase, btnOpenBase, btnRestore });
            Action<string[]> dropBase = files => { if (files.Length > 0) txtBasePath.Text = files[0]; };
            BindExcelDrop(grpBase, dropBase);
            BindExcelDrop(pnlTxtBase, dropBase);
            BindExcelDrop(txtBasePath, dropBase);
            this.Controls.Add(grpBase);

            // Group 2: Target Modified Files Card
            SoftPanel grpMod = createCard(184, 182);
            Label lblGrp2Title = createCardTitle("2. 취합 대상 수정본 엑셀 파일 목록");

            Label lblGrp2Warning = new Label
            {
                Text = "수정본에서 머리글·기준열을 변경하면 행 매칭이 어긋날 수 있습니다",
                Font = new Font("맑은 고딕", 8.5F, FontStyle.Regular),
                ForeColor = ColorTranslator.FromHtml("#B45309"),
                Location = new Point(268, 15),
                Size = new Size(408, 18),
                TextAlign = ContentAlignment.MiddleRight,
                AutoEllipsis = true
            };

            SoftPanel pnlLstMod = new SoftPanel
            {
                Location = new Point(20, 42),
                Size = new Size(510, 124),
                BorderRadius = 12,
                BorderColor = colSecondaryBorder,
                BackColor = colSurface
            };

            lstModFiles = new CheckedListBox
            {
                Location = new Point(8, 8),
                Size = new Size(494, 108),
                CheckOnClick = true,
                Font = new Font("맑은 고딕", 9F),
                BorderStyle = BorderStyle.None,
                BackColor = colSurface
            };
            pnlLstMod.Controls.Add(lstModFiles);

            ToolTip modFileTip = new ToolTip();
            int lastTipIndex = -1;
            lstModFiles.MouseMove += (s, e) => {
                int index = lstModFiles.IndexFromPoint(e.Location);
                if (index == lastTipIndex) return;
                lastTipIndex = index;
                modFileTip.SetToolTip(lstModFiles, index >= 0 ? ((ModFileEntry)lstModFiles.Items[index]).FullPath : "");
            };

            lblModEmpty = new Label
            {
                Text = "[파일 추가]를 누르거나 수정본 엑셀 파일을 끌어다 놓으세요",
                Location = new Point(8, 8),
                Size = new Size(494, 108),
                Font = new Font("맑은 고딕", 9F),
                ForeColor = ColorTranslator.FromHtml("#94A3B8"),
                BackColor = colSurface,
                TextAlign = ContentAlignment.MiddleCenter
            };
            pnlLstMod.Controls.Add(lblModEmpty);
            lblModEmpty.BringToFront();

            SoftButton btnAddMod = createSecondaryButton("파일 추가", new Point(542, 42), new Size(134, 27));
            btnAddMod.Click += (s, e) => {
                OpenFileDialog dlg = new OpenFileDialog
                {
                    Filter = "Excel Files|*.xlsx;*.xlsm;*.xls",
                    Multiselect = true,
                    Title = "수정본 엑셀 파일(들) 선택"
                };
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    AddModFilesWithNotice(dlg.FileNames);
                }
            };

            SoftButton btnOpenMod = createSecondaryButton("엑셀 열기", new Point(542, 74), new Size(134, 27));
            btnOpenMod.Click += (s, e) => {
                if (lstModFiles.SelectedItems.Count == 0)
                {
                    MessageBox.Show("열고자 하는 수정본 엑셀 파일을 목록에서 선택해 주세요.", "선택 오류", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                foreach (ModFileEntry item in lstModFiles.SelectedItems)
                {
                    OpenExcelFile(item.FullPath);
                }
            };

            SoftButton btnMoveUp = createSecondaryButton("▲ 위로", new Point(542, 106), new Size(64, 27));
            btnMoveUp.Font = new Font("맑은 고딕", 8.5F, FontStyle.Bold);
            btnMoveUp.Click += (s, e) => MoveSelectedModFile(-1);

            SoftButton btnMoveDown = createSecondaryButton("▼ 아래로", new Point(612, 106), new Size(64, 27));
            btnMoveDown.Font = new Font("맑은 고딕", 8.5F, FontStyle.Bold);
            btnMoveDown.Click += (s, e) => MoveSelectedModFile(1);
            ToolTip moveTip = new ToolTip();
            moveTip.SetToolTip(btnMoveUp, "선택한 수정본의 취합 순서를 위로 올립니다.");
            moveTip.SetToolTip(btnMoveDown, "선택한 수정본의 취합 순서를 아래로 내립니다.");

            SoftButton btnRemoveMod = new SoftButton
            {
                Text = "선택 삭제",
                Location = new Point(542, 138),
                Size = new Size(134, 28),
                BorderRadius = 10,
                NormalColor = colDangerBg,
                HoverColor = colDangerHover,
                BorderColor = colDangerBorder,
                BorderThickness = 1,
                ForeColor = colDangerText,
                Font = new Font("맑은 고딕", 9F, FontStyle.Bold)
            };
            btnRemoveMod.Click += (s, e) => {
                List<object> toRemove = new List<object>();
                foreach (object item in lstModFiles.SelectedItems)
                {
                    toRemove.Add(item);
                }
                foreach (object item in toRemove)
                {
                    lstModFiles.Items.Remove(item);
                }
                UpdateModEmptyState();
            };

            grpMod.Controls.AddRange(new Control[] { lblGrp2Title, lblGrp2Warning, pnlLstMod, btnAddMod, btnOpenMod, btnMoveUp, btnMoveDown, btnRemoveMod });
            Action<string[]> dropMods = files => AddModFilesWithNotice(files);
            BindExcelDrop(grpMod, dropMods);
            BindExcelDrop(pnlLstMod, dropMods);
            BindExcelDrop(lstModFiles, dropMods);
            BindExcelDrop(lblModEmpty, dropMods);
            this.Controls.Add(grpMod);

            // Group 3: Options Card (collapsible, collapsed by default for a clean main view)
            grpOpts = createCard(378, OptsCollapsedHeight);
            Label lblGrp3Title = createCardTitle("3. 취합 및 비교 세부 옵션");
            lblGrp3Title.Cursor = Cursors.Hand;
            lblGrp3Title.Click += (s, e) => ToggleOptions();

            lblOptsSummary = new Label
            {
                Text = "",
                Font = new Font("맑은 고딕", 8.5F, FontStyle.Regular),
                ForeColor = colTextMuted,
                Location = new Point(214, 15),
                Size = new Size(364, 18),
                TextAlign = ContentAlignment.MiddleRight,
                AutoEllipsis = true,
                Cursor = Cursors.Hand
            };
            lblOptsSummary.Click += (s, e) => ToggleOptions();

            btnToggleOpts = new SoftButton
            {
                Text = "열기 ▾",
                Location = new Point(588, 9),
                Size = new Size(88, 28),
                BorderRadius = 9,
                NormalColor = colSecondaryBg,
                HoverColor = colSecondaryHover,
                BorderColor = colSecondaryBorder,
                BorderThickness = 1,
                ForeColor = colSecondaryText,
                Font = new Font("맑은 고딕", 8.5F, FontStyle.Bold)
            };
            btnToggleOpts.Click += (s, e) => ToggleOptions();

            // Row 1: sheet name and conflict policy
            Label lblSheet = new Label { Text = "비교 시트", Location = new Point(20, 50), AutoSize = true, Font = new Font("맑은 고딕", 9F, FontStyle.Regular), ForeColor = colTextMuted };

            SoftPanel pnlTxtSheet = new SoftPanel
            {
                Location = new Point(88, 42),
                Size = new Size(252, 34),
                BorderRadius = 8,
                BorderColor = colSecondaryBorder,
                BackColor = colBg
            };
            txtSheetName = new TextBox
            {
                Text = "(전체 시트 자동 인식)",
                Location = new Point(10, 9),
                Size = new Size(232, 18),
                TextAlign = HorizontalAlignment.Center, // 상하좌우 완전 가운데 정렬 적용!
                Font = new Font("맑은 고딕", 9F),
                BackColor = colBg,
                BorderStyle = BorderStyle.None
            };
            pnlTxtSheet.Controls.Add(txtSheetName);

            Label lblConflict = new Label
            {
                Text = "충돌 처리 규칙",
                Location = new Point(356, 50),
                AutoSize = true,
                Font = new Font("맑은 고딕", 9F, FontStyle.Regular),
                ForeColor = colTextMuted
            };

            cboConflictPolicy = new SoftComboBox
            {
                Location = new Point(446, 42),
                Size = new Size(230, 34),
                Font = new Font("맑은 고딕", 9F, FontStyle.Regular),
                BackColor = colBg,
                ForeColor = colTextDark,
                BorderColor = colSecondaryBorder,
                FocusBorderColor = colPrimary,
                ArrowColor = colTextMuted,
                ItemHighlightColor = ColorTranslator.FromHtml("#EEF2FF")
            };
            cboConflictPolicy.Items.Add("마지막 파일 우선 (덮어쓰기)");
            cboConflictPolicy.Items.Add("첫 번째 파일 우선 (최초값 보존)");
            cboConflictPolicy.Items.Add("사용자 선택 대화상자 (팝업)");
            cboConflictPolicy.SelectedIndex = 0;

            // Row 2: highlight colors, comment and backup toggles
            chkHighlight = new CheckBox { Text = "음영 표시", Checked = true, Location = new Point(22, 90), AutoSize = true, Font = new Font("맑은 고딕", 9F, FontStyle.Regular), ForeColor = colTextDark };

            colorChips = new List<ColorChipButton>();
            ColorChipButton yellowChip = new ColorChipButton(Color.FromArgb(255, 242, 204), 13431551, "파스텔 노랑 (#FFF2CC)") { Location = new Point(104, 88) };
            ColorChipButton mintChip   = new ColorChipButton(Color.FromArgb(226, 239, 218), 14348258, "파스텔 민트 (#E2EFDA)") { Location = new Point(132, 88) };
            ColorChipButton blueChip   = new ColorChipButton(Color.FromArgb(221, 235, 247), 16247517, "파스텔 블루 (#DDEBF7)") { Location = new Point(160, 88) };
            ColorChipButton pinkChip   = new ColorChipButton(Color.FromArgb(252, 228, 214), 14083324, "파스텔 핑크 (#FCE4D6)") { Location = new Point(188, 88) };
            ColorChipButton purpleChip = new ColorChipButton(Color.FromArgb(232, 226, 240), 15786728, "파스텔 퍼플 (#E8E2F0)") { Location = new Point(216, 88) };

            colorChips.Add(yellowChip);
            colorChips.Add(mintChip);
            colorChips.Add(blueChip);
            colorChips.Add(pinkChip);
            colorChips.Add(purpleChip);

            foreach (var chip in colorChips)
            {
                ColorChipButton btn = chip;
                btn.Click += (s, e) => SelectColorChip(btn);
            }
            SelectColorChip(yellowChip);

            chkComment = new CheckBox { Text = "변경 메모 표시", Checked = true, Location = new Point(358, 90), AutoSize = true, Font = new Font("맑은 고딕", 9F, FontStyle.Regular), ForeColor = colTextDark };

            chkAutoBackup = new CheckBox
            {
                Text = "취합 전 원본 자동 백업",
                Checked = true,
                Location = new Point(490, 90),
                AutoSize = true,
                Font = new Font("맑은 고딕", 9F, FontStyle.Regular),
                ForeColor = colTextDark
            };
            new ToolTip().SetToolTip(chkAutoBackup, "취합 전에 원본을 같은 폴더에 원본이름_backup_날짜_시간.xlsx 로 복사합니다.\n자동 백업은 최근 10개만 보관합니다.");

            ToolTip optTip = new ToolTip { AutoPopDelay = 15000 };
            Font optFont = new Font("맑은 고딕", 9F, FontStyle.Regular);

            // Row 3: what happens when results are written
            chkProtectFormulas = new CheckBox { Text = "수식 칸 보호", Checked = true, Location = new Point(22, 134), AutoSize = true, Font = optFont, ForeColor = colTextDark };
            optTip.SetToolTip(chkProtectFormulas, "원본에 수식(=SUM 등)이 있는 칸은 수정본 값으로 덮어쓰지 않습니다.");
            chkPreview = new CheckBox { Text = "반영 전 미리보기", Checked = true, Location = new Point(150, 134), AutoSize = true, Font = optFont, ForeColor = colTextDark };
            optTip.SetToolTip(chkPreview, "원본에 쓰기 전에 변경 목록을 보여 주고, 반영할 항목을 고르게 합니다.");
            chkReport = new CheckBox { Text = "변경 내역 보고서 생성", Checked = true, Location = new Point(300, 134), AutoSize = true, Font = optFont, ForeColor = colTextDark };
            optTip.SetToolTip(chkReport, "원본 폴더에 원본이름_취합내역_날짜_시간.xlsx 를 만들어 칸별 변경·충돌·건너뜀 내역을 남깁니다.");
            // Row 4: fill mode (empty cells only / also update changed values)
            const string fillTip = "원본의 빈 칸만 채웁니다. 원본에 값이 있는 칸은 그대로 둡니다.\n박oo(6), 010-0000-0000 같은 샘플값이 남은 행은 수정값으로 바꿉니다.";
            const string updateTip = "원본에 값이 있어도 수정본 값이 다르면 바꿉니다.\n머리글·기준열·순번 열·수식 칸은 바꾸지 않고, 원본에 없는 행도 추가하지 않습니다.\n수정본의 빈 칸으로 원본 값을 지우지는 않습니다.";
            Label lblFillMode = new Label { Text = "반영 방식", Location = new Point(20, 178), AutoSize = true, Font = optFont, ForeColor = colTextMuted };
            Panel pnlFillMode = new Panel { Location = new Point(86, 172), Size = new Size(400, 26), BackColor = colSurface };
            rdoFillEmpty = new RadioButton { Text = "빈 칸만 채우기", Checked = true, Location = new Point(2, 3), AutoSize = true, Font = optFont, ForeColor = colTextDark };
            rdoUpdate = new RadioButton { Text = "변경값도 업데이트", Checked = false, Location = new Point(132, 3), AutoSize = true, Font = optFont, ForeColor = colTextDark };
            pnlFillMode.Controls.AddRange(new Control[] { rdoFillEmpty, rdoUpdate });
            optTip.SetToolTip(rdoFillEmpty, fillTip);
            optTip.SetToolTip(rdoUpdate, updateTip);
            optTip.SetToolTip(lblFillMode, fillTip + "\n\n" + updateTip);

            // Row 4: comparison rules (only decide what counts as "changed"; the modified value is written as-is)
            Label lblRules = new Label { Text = "비교 규칙", Location = new Point(20, 218), AutoSize = true, Font = optFont, ForeColor = colTextMuted };
            chkIgnoreSpace = new CheckBox { Text = "공백 무시", Checked = true, Location = new Point(88, 216), AutoSize = true, Font = optFont, ForeColor = colTextDark };
            optTip.SetToolTip(chkIgnoreSpace, "띄어쓰기·줄바꿈·특수 공백만 다른 값은 같은 값으로 봅니다. (예: 홍 길동 = 홍길동)\n키 열 값에도 적용됩니다.");
            chkIgnoreCase = new CheckBox { Text = "대소문자 무시", Checked = false, Location = new Point(182, 216), AutoSize = true, Font = optFont, ForeColor = colTextDark };
            optTip.SetToolTip(chkIgnoreCase, "영문 대소문자만 다른 값은 같은 값으로 봅니다. (예: abc = ABC)\n키 열 값에도 적용됩니다.");
            chkCompareNumbers = new CheckBox { Text = "숫자 값 비교 · 허용 오차", Checked = true, Location = new Point(300, 216), AutoSize = true, Font = optFont, ForeColor = colTextDark };
            numTolerance = new NumericUpDown
            {
                Location = new Point(476, 214),
                Size = new Size(76, 24),
                Minimum = 0,
                Maximum = 1000000,
                DecimalPlaces = 2,
                Increment = 0.01M,
                Value = 0,
                Font = new Font("맑은 고딕", 9F),
                TextAlign = HorizontalAlignment.Right
            };
            string numTip = "숫자는 표시 형식이 아니라 값으로 비교합니다. (예: 1,000 = 1000, 10% = 0.1)\n허용 오차를 0.5로 두면 100과 100.4는 같은 값으로 봅니다.\n0이면 형식 차이와 아주 작은 계산 오차만 무시합니다.";
            optTip.SetToolTip(chkCompareNumbers, numTip);
            optTip.SetToolTip(numTolerance, numTip);
            chkCompareNumbers.CheckedChanged += (s, e) => numTolerance.Enabled = chkCompareNumbers.Checked;

            // Row 5: key column + excluded columns side by side, header row on the right
            Func<int, int, SoftPanel> inputPanel = (x, width) => new SoftPanel
            {
                Location = new Point(x, 252),
                Size = new Size(width, 34),
                BorderRadius = 8,
                BorderColor = colSecondaryBorder,
                BackColor = colBg
            };
            Func<int, TextBox> inputBox = width => new TextBox
            {
                Text = "",
                Location = new Point(10, 9),
                Size = new Size(width - 20, 18),
                TextAlign = HorizontalAlignment.Center,
                Font = new Font("맑은 고딕", 9F),
                BackColor = colBg,
                BorderStyle = BorderStyle.None
            };

            Label lblKey = new Label { Text = "키 열", Location = new Point(20, 260), AutoSize = true, Font = optFont, ForeColor = colTextMuted };
            SoftPanel pnlTxtKey = inputPanel(88, 200);
            txtKeyColumns = inputBox(200);
            pnlTxtKey.Controls.Add(txtKeyColumns);
            SetPlaceholder(txtKeyColumns, "비우면 자동 인식");
            string keyTip = "같은 행을 찾는 기준 열입니다. 비워 두면 시트마다 자동으로 찾습니다.\n(값이 모두 다른 열, 없으면 시군구+읍면동처럼 여러 열 조합)\n직접 정하려면 머리글 이름(예: 사번) 또는 열 문자(예: A), 여러 개는 쉼표로.\n기준열은 원본 값을 바꾸지 않습니다.";
            optTip.SetToolTip(txtKeyColumns, keyTip);
            optTip.SetToolTip(lblKey, keyTip);

            Label lblExclude = new Label { Text = "제외 열", Location = new Point(304, 260), AutoSize = true, Font = optFont, ForeColor = colTextMuted };
            SoftPanel pnlTxtExclude = inputPanel(360, 176);
            txtExcludeCols = inputBox(176);
            pnlTxtExclude.Controls.Add(txtExcludeCols);
            SetPlaceholder(txtExcludeCols, "예: 비고, 담당자");
            string exTip = "수정본 값이 달라도 원본 값을 그대로 둘 열입니다. (예: 제출자 메모, 관리자 전용 열)\n머리글 이름(예: 비고) 또는 열 문자(예: H), 여러 개는 쉼표로.\n비워 두면 모든 열을 비교합니다. 칸 안의 회색 글씨는 예시일 뿐 적용되지 않습니다.";
            optTip.SetToolTip(txtExcludeCols, exTip);
            optTip.SetToolTip(lblExclude, exTip);

            Label lblHeaderRow = new Label { Text = "머리글 행", Location = new Point(552, 260), AutoSize = true, Font = optFont, ForeColor = colTextMuted };
            numHeaderRow = new NumericUpDown
            {
                Location = new Point(616, 256),
                Size = new Size(60, 24),
                Minimum = 0,
                Maximum = 100,
                Value = 0,
                Font = new Font("맑은 고딕", 9F),
                TextAlign = HorizontalAlignment.Center
            };
            string headerTip = "열 이름이 적힌 행 번호입니다. 0이면 시트마다 자동으로 찾습니다 (제목 행·다단 머리글 포함).\n머리글 행과 그 위쪽은 원본 값을 바꾸지 않습니다.";
            optTip.SetToolTip(numHeaderRow, headerTip);
            optTip.SetToolTip(lblHeaderRow, headerTip);

            // Row 6: one-line explanation for the two optional columns
            const string helpFill = "빈 칸만 채움 (값 있는 칸·머리글·기준열 보호)   ·   키 열 비움 / 머리글 행 0 = 자동   ·   시트별 지정은 '기준파일 분석'";
            const string helpOverwrite = "변경값도 업데이트 (머리글·기준열·순번·수식 칸 보호)   ·   키 열 비움 / 머리글 행 0 = 자동   ·   시트별 지정은 '기준파일 분석'";
            Label lblKeyHelp = new Label
            {
                Text = helpFill,
                Location = new Point(20, 294),
                Size = new Size(656, 18),
                Font = new Font("맑은 고딕", 8.5F, FontStyle.Regular),
                ForeColor = colTextMuted,
                AutoEllipsis = true
            };

            rdoUpdate.CheckedChanged += (s, e) =>
            {
                lblKeyHelp.Text = rdoUpdate.Checked ? helpOverwrite : helpFill;
                lblKeyHelp.ForeColor = rdoUpdate.Checked ? Color.FromArgb(180, 83, 9) : colTextMuted;
                UpdateOptsSummary();
            };
            txtSheetName.TextChanged += (s, e) => UpdateOptsSummary();
            cboConflictPolicy.SelectedIndexChanged += (s, e) => UpdateOptsSummary();
            chkAutoBackup.CheckedChanged += (s, e) => UpdateOptsSummary();
            chkPreview.CheckedChanged += (s, e) => UpdateOptsSummary();
            txtKeyColumns.TextChanged += (s, e) => UpdateOptsSummary();
            numHeaderRow.ValueChanged += (s, e) => UpdateOptsSummary();

            optsBodyControls = new Control[] {
                lblSheet, pnlTxtSheet, lblConflict, cboConflictPolicy,
                chkHighlight, yellowChip, mintChip, blueChip, pinkChip, purpleChip,
                chkComment, chkAutoBackup,
                chkProtectFormulas, chkPreview, chkReport, lblFillMode, pnlFillMode,
                lblRules, chkIgnoreSpace, chkIgnoreCase, chkCompareNumbers, numTolerance,
                lblKey, pnlTxtKey, lblExclude, pnlTxtExclude, lblHeaderRow, numHeaderRow,
                lblKeyHelp
            };
            foreach (Control c in optsBodyControls) c.Visible = false;

            grpOpts.Controls.Add(lblGrp3Title);
            grpOpts.Controls.Add(lblOptsSummary);
            grpOpts.Controls.Add(btnToggleOpts);
            grpOpts.Controls.AddRange(optsBodyControls);
            this.Controls.Add(grpOpts);
            UpdateOptsSummary();

            // Primary Soft Action Button
            btnRun = new SoftButton
            {
                Text = "선택한 수정본 파일(들) 순차 취합 실행",
                ButtonImage = null,
                Location = new Point(24, 436),
                Size = new Size(360, 44),
                BorderRadius = 22,
                NormalColor = colPrimary,
                HoverColor = colPrimaryHover,
                ForeColor = Color.White,
                Font = new Font("맑은 고딕", 10F, FontStyle.Bold)
            };
            btnRun.Click += BtnRun_Click;
            this.Controls.Add(btnRun);

            // Danger Action Button
            btnReset = new SoftButton
            {
                Text = "원본 메모 & 음영 일괄 제거",
                ButtonImage = null,
                Location = new Point(392, 436),
                Size = new Size(212, 44),
                BorderRadius = 22,
                NormalColor = colDangerBg,
                HoverColor = colDangerHover,
                BorderColor = colDangerBorder,
                BorderThickness = 1,
                ForeColor = colDangerText,
                Font = new Font("맑은 고딕", 9.5F, FontStyle.Bold)
            };
            btnReset.Click += BtnReset_Click;
            this.Controls.Add(btnReset);

            // Secondary Clear Both Button
            btnClearBoth = new SoftButton
            {
                Text = "전체 비우기",
                ButtonImage = null,
                Location = new Point(612, 436),
                Size = new Size(108, 44),
                BorderRadius = 22,
                NormalColor = colSecondaryBg,
                HoverColor = colSecondaryHover,
                BorderColor = colSecondaryBorder,
                BorderThickness = 1,
                ForeColor = colSecondaryText,
                Font = new Font("맑은 고딕", 9F, FontStyle.Bold)
            };
            btnClearBoth.Click += (s, e) => {
                txtBasePath.Text = "";
                lstModFiles.Items.Clear();
                UpdateModEmptyState();
                progressBar.SetProgress(ProgressState.Idle, 0, "대기 중");
                AppendLog("원본 파일 경로 및 수정본 파일 목록이 모두 비워졌습니다.");
            };
            this.Controls.Add(btnClearBoth);

            // Progress: always visible (grey while idle) so the layout does not jump when a job starts
            progressBar = new SoftProgressBar
            {
                Location = new Point(24, 492),
                Size = new Size(696, 28),
                Font = new Font("맑은 고딕", 9F, FontStyle.Regular)
            };
            progressBar.SetProgress(ProgressState.Idle, 0, "대기 중");
            this.Controls.Add(progressBar);

            // macOS Terminal Panel (#0F172A Slate-900 Dark Terminal, collapsible below status bar)
            pnlConsole = new SoftTerminalPanel
            {
                Location = new Point(24, 530),
                Size = new Size(696, LogCollapsedHeight),
                BorderRadius = 14,
                BackColor = colConsoleBg
            };

            btnToggleLog = new SoftButton
            {
                Text = "열기 ▾",
                Location = new Point(596, 6),
                Size = new Size(86, 24),
                BorderRadius = 8,
                NormalColor = ColorTranslator.FromHtml("#334155"),
                HoverColor = ColorTranslator.FromHtml("#475569"),
                BorderColor = ColorTranslator.FromHtml("#475569"),
                BorderThickness = 1,
                ForeColor = ColorTranslator.FromHtml("#E2E8F0"),
                Font = new Font("맑은 고딕", 8.5F, FontStyle.Bold)
            };
            btnToggleLog.Click += (s, e) => ToggleConsole();
            pnlConsole.Controls.Add(btnToggleLog);

            txtLog = new TextBox
            {
                Location = new Point(14, 42),
                Size = new Size(668, 78),
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                ReadOnly = true,
                Visible = false,
                BackColor = colConsoleBg,
                ForeColor = colConsoleFg,
                Font = new Font("Consolas", 9.5F, FontStyle.Regular),
                BorderStyle = BorderStyle.None
            };
            txtLog.HandleCreated += (s, e) => SetWindowTheme(txtLog.Handle, "DarkMode_Explorer", null);
            pnlConsole.Controls.Add(txtLog);
            this.Controls.Add(pnlConsole);

            worker = new BackgroundWorker();
            worker.WorkerReportsProgress = true;
            worker.DoWork += Worker_DoWork;
            worker.ProgressChanged += Worker_ProgressChanged;
            worker.RunWorkerCompleted += Worker_RunWorkerCompleted;

            analyzeWorker = new BackgroundWorker();
            analyzeWorker.WorkerReportsProgress = true;
            analyzeWorker.DoWork += AnalyzeWorker_DoWork;
            analyzeWorker.ProgressChanged += Worker_ProgressChanged;
            analyzeWorker.RunWorkerCompleted += AnalyzeWorker_RunWorkerCompleted;

            resetWorker = new BackgroundWorker();
            resetWorker.WorkerReportsProgress = true;
            resetWorker.DoWork += ResetWorker_DoWork;
            resetWorker.ProgressChanged += Worker_ProgressChanged;
            resetWorker.RunWorkerCompleted += ResetWorker_RunWorkerCompleted;

            this.KeyPreview = true;
            this.KeyDown += (s, e) => { if (e.KeyCode == Keys.F1) { e.Handled = true; OpenManual(); } };

            this.ResumeLayout(false);
        }

        private void OpenManual()
        {
            using (ManualDialog dlg = new ManualDialog())
            {
                dlg.ShowDialog(this);
            }
        }

        private void ToggleOptions()
        {
            optsExpanded = !optsExpanded;
            ApplyCollapsibleLayout();
        }

        private void ToggleConsole()
        {
            logExpanded = !logExpanded;
            ApplyCollapsibleLayout();
        }

        internal void SetExpanded(bool options, bool console)
        {
            optsExpanded = options;
            logExpanded = console;
            ApplyCollapsibleLayout();
        }

        private void ApplyCollapsibleLayout()
        {
            this.SuspendLayout();
            grpOpts.Height = optsExpanded ? SoftGraphics.Px(OptsExpandedHeight) : SoftGraphics.Px(OptsCollapsedHeight);
            foreach (Control c in optsBodyControls) c.Visible = optsExpanded;
            lblOptsSummary.Visible = !optsExpanded;
            btnToggleOpts.Text = optsExpanded ? "닫기 ▴" : "열기 ▾";

            int btnTop = grpOpts.Bottom + SoftGraphics.Px(12);
            btnRun.Top = btnTop;
            btnReset.Top = btnTop;
            btnClearBoth.Top = btnTop;

            progressBar.Top = btnRun.Bottom + SoftGraphics.Px(12);

            pnlConsole.Top = progressBar.Bottom + SoftGraphics.Px(10);
            pnlConsole.Height = logExpanded ? SoftGraphics.Px(LogExpandedHeight) : SoftGraphics.Px(LogCollapsedHeight);
            txtLog.Visible = logExpanded;
            btnToggleLog.Text = logExpanded ? "닫기 ▴" : "열기 ▾";
            pnlConsole.Invalidate();

            this.ClientSize = new Size(this.ClientSize.Width, pnlConsole.Bottom + SoftGraphics.Px(22));
            this.ResumeLayout(true);
            if (logExpanded)
            {
                txtLog.SelectionStart = txtLog.TextLength;
                txtLog.ScrollToCaret();
            }
        }

        private void UpdateOptsSummary()
        {
            if (lblOptsSummary == null) return;
            List<string> parts = new List<string>();
            parts.Add(rdoUpdate.Checked ? "변경값도 업데이트" : "빈 칸만 채우기");
            string sheet = txtSheetName.Text.Trim();
            parts.Add(string.IsNullOrEmpty(sheet) || sheet == "(전체 시트 자동 인식)" ? "전체 시트" : sheet);
            if (chkAutoBackup.Checked) parts.Add("자동 백업");
            if (chkPreview.Checked) parts.Add("미리보기");
            if (!string.IsNullOrEmpty(txtKeyColumns.Text.Trim())) parts.Add("키:" + txtKeyColumns.Text.Trim());
            if ((int)numHeaderRow.Value > 0) parts.Add("머리글:" + (int)numHeaderRow.Value + "행");
            lblOptsSummary.Text = string.Join(" · ", parts.ToArray());
        }

        // Closing mid-run is what people do when they cannot tell whether the program is still working
        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            bool busy = (worker != null && worker.IsBusy) || (resetWorker != null && resetWorker.IsBusy) || (analyzeWorker != null && analyzeWorker.IsBusy);
            if (busy && e.CloseReason == CloseReason.UserClosing)
            {
                DialogResult answer = MessageBox.Show(
                    this,
                    "작업이 아직 진행 중입니다. 위쪽 진행률 바가 움직이고 있다면 정상 작동 중입니다.\n\n" +
                    "지금 닫으면 작업이 중간에 끊겨 원본 파일이 저장되지 않거나, 엑셀이 백그라운드에 남을 수 있습니다.\n\n" +
                    "그래도 닫으시겠습니까?",
                    "작업 진행 중",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Warning,
                    MessageBoxDefaultButton.Button2
                );
                if (answer != DialogResult.Yes)
                {
                    e.Cancel = true;
                    return;
                }
            }
            base.OnFormClosing(e);
        }

        private static bool IsExcelFile(string path)
        {
            if (string.IsNullOrEmpty(path) || !System.IO.File.Exists(path)) return false;
            string ext = System.IO.Path.GetExtension(path);
            return string.Equals(ext, ".xlsx", StringComparison.OrdinalIgnoreCase)
                || string.Equals(ext, ".xlsm", StringComparison.OrdinalIgnoreCase)
                || string.Equals(ext, ".xls", StringComparison.OrdinalIgnoreCase);
        }

        private static bool PathsEqual(string a, string b)
        {
            if (string.IsNullOrEmpty(a) || string.IsNullOrEmpty(b)) return false;
            try
            {
                return string.Equals(System.IO.Path.GetFullPath(a), System.IO.Path.GetFullPath(b), StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
            }
        }

        private static void BindExcelDrop(Control target, Action<string[]> onDrop)
        {
            target.AllowDrop = true;
            target.DragEnter += (s, e) =>
            {
                if (e.Data.GetDataPresent(DataFormats.FileDrop))
                {
                    string[] dropped = e.Data.GetData(DataFormats.FileDrop) as string[];
                    if (dropped != null)
                    {
                        foreach (string f in dropped)
                        {
                            if (IsExcelFile(f)) { e.Effect = DragDropEffects.Copy; return; }
                        }
                    }
                }
                e.Effect = DragDropEffects.None;
            };
            target.DragDrop += (s, e) =>
            {
                string[] dropped = e.Data.GetData(DataFormats.FileDrop) as string[];
                if (dropped == null) return;
                List<string> valid = new List<string>();
                foreach (string f in dropped) if (IsExcelFile(f)) valid.Add(f);
                if (valid.Count > 0) onDrop(valid.ToArray());
            };
        }

        private void AddModFilesWithNotice(string[] files)
        {
            bool skippedBase = false;
            foreach (string file in files)
            {
                if (!AddModFile(file)) skippedBase = true;
            }
            if (skippedBase)
            {
                MessageBox.Show(this, "원본(기준) 파일과 동일한 파일은 수정본 목록에서 자동으로 제외되었습니다.", "중복 제외", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private bool AddModFile(string path)
        {
            if (PathsEqual(txtBasePath.Text, path))
            {
                AppendLog("⚠️ 원본과 동일한 파일은 수정본 목록에 추가할 수 없습니다: " + System.IO.Path.GetFileName(path));
                return false;
            }
            foreach (ModFileEntry existing in lstModFiles.Items)
            {
                if (PathsEqual(existing.FullPath, path)) return true;
            }
            lstModFiles.Items.Add(new ModFileEntry(path), true);
            UpdateModEmptyState();
            return true;
        }

        private void MoveSelectedModFile(int delta)
        {
            int idx = lstModFiles.SelectedIndex;
            if (idx < 0) return;
            int next = idx + delta;
            if (next < 0 || next >= lstModFiles.Items.Count) return;
            object item = lstModFiles.Items[idx];
            bool isChecked = lstModFiles.GetItemChecked(idx);
            lstModFiles.Items.RemoveAt(idx);
            lstModFiles.Items.Insert(next, item);
            lstModFiles.SetItemChecked(next, isChecked);
            lstModFiles.SelectedIndex = next;
        }

        private void UpdateModEmptyState()
        {
            lblModEmpty.Visible = lstModFiles.Items.Count == 0;
        }

        private void AppendLog(string msg)
        {
            if (this.InvokeRequired)
            {
                this.Invoke(new Action<string>(AppendLog), msg);
            }
            else
            {
                txtLog.AppendText("[" + DateTime.Now.ToString("HH:mm:ss") + "] " + msg + "\r\n");
                DebugLog.Write("LOG", msg);
            }
        }

        private void BtnRun_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(txtBasePath.Text))
            {
                MessageBox.Show("원본 파일 경로를 선택해 주세요.", "경로 오류", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            List<string> checkedFiles = new List<string>();
            foreach (ModFileEntry item in lstModFiles.CheckedItems)
            {
                checkedFiles.Add(item.FullPath);
            }

            if (checkedFiles.Count == 0 && lstModFiles.Items.Count > 0)
            {
                for (int i = 0; i < lstModFiles.Items.Count; i++)
                {
                    lstModFiles.SetItemChecked(i, true);
                    checkedFiles.Add(((ModFileEntry)lstModFiles.Items[i]).FullPath);
                }
            }

            if (checkedFiles.Count == 0)
            {
                MessageBox.Show("취합할 수정본 파일을 최소 1개 이상 목록에 추가해 주세요.", "선택 오류", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            List<string> filteredFiles = new List<string>();
            foreach (string f in checkedFiles)
            {
                if (PathsEqual(txtBasePath.Text, f)) continue;
                filteredFiles.Add(f);
            }
            if (filteredFiles.Count < checkedFiles.Count)
            {
                checkedFiles = filteredFiles;
                if (checkedFiles.Count == 0)
                {
                    MessageBox.Show(this, "원본 파일과 동일한 파일만 선택되어 있어 취합을 진행할 수 없습니다.\n수정본 엑셀 파일을 추가해 주세요.", "선택 오류", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                AppendLog("⚠️ 원본과 동일한 파일이 수정본 목록에 포함되어 자동으로 제외했습니다.");
            }

            btnRun.Enabled = false;
            btnReset.Enabled = false;
            btnClearBoth.Enabled = false;
            btnRestore.Enabled = false;
            btnAnalyzeBase.Enabled = false;
            txtLog.Clear();
            progressBar.SetProgress(ProgressState.Running, 0, "취합 작업을 시작합니다…");
            AppendLog("다중 파일 취합 작업 시작 (" + checkedFiles.Count + "개 파일 선택됨)...");

            string basePath = txtBasePath.Text;
            string[] modPaths = checkedFiles.ToArray();
            string sheetName = txtSheetName.Text.Trim();
            bool highlight = chkHighlight.Checked;
            bool comment = chkComment.Checked;
            int highlightColor = selectedColorOle;
            bool autoBackup = chkAutoBackup.Checked;
            int policyIndex = cboConflictPolicy.SelectedIndex;
            if (!Enum.IsDefined(typeof(ConflictPolicy), policyIndex))
            {
                DebugLog.Write("WARN", "알 수 없는 충돌 정책 인덱스(" + policyIndex + ") → 마지막 파일 우선으로 대체");
                policyIndex = (int)ConflictPolicy.LastWins;
            }
            ConflictPolicy conflictPolicy = (ConflictPolicy)policyIndex;

            MergeOptions options = new MergeOptions();
            options.BasePath = basePath;
            options.ModPaths = modPaths;
            options.SheetName = sheetName;
            options.ApplyHighlight = highlight;
            options.AddComment = comment;
            options.HighlightColorOle = highlightColor;
            options.AutoBackup = autoBackup;
            options.ConflictPolicy = conflictPolicy;
            options.FillEmptyOnly = true;
            options.OverwriteValues = rdoUpdate.Checked;
            options.AutoLayout = true;
            options.KeyColumns = txtKeyColumns.Text.Trim();
            options.HeaderRow = (int)numHeaderRow.Value;
            options.ProtectFormulas = chkProtectFormulas.Checked;
            options.CreateReport = chkReport.Checked;
            options.Preview = chkPreview.Checked ? new PreviewHandler(ShowPreview) : null;
            options.IgnoreWhitespace = chkIgnoreSpace.Checked;
            options.IgnoreCase = chkIgnoreCase.Checked;
            options.CompareNumbers = chkCompareNumbers.Checked;
            options.NumberTolerance = (double)numTolerance.Value;
            options.ExcludeColumns = txtExcludeCols.Text.Trim();
            if (string.Equals(basePath, sheetSettingsPath, StringComparison.OrdinalIgnoreCase))
            {
                foreach (KeyValuePair<string, SheetSetting> kv in sheetSettings) options.SheetSettings[kv.Key] = kv.Value.Clone();
            }

            AppendLog("⚙️ 적용 충돌 정책: " + (cboConflictPolicy.SelectedItem != null ? cboConflictPolicy.SelectedItem.ToString() : conflictPolicy.ToString()));
            DebugLog.Write("DEBUG", string.Format("실행 설정: 원본={0} | 수정본={1} | 시트='{2}' | 음영={3}(OLE {4}) | 메모={5} | 자동백업={6} | 정책={7} | 키='{8}' 머리글행={9} | 수식보호={10} | 미리보기={11} | 보고서={12}",
                basePath, string.Join(" ; ", modPaths), sheetName, highlight, highlightColor, comment, autoBackup, conflictPolicy,
                options.KeyColumns, options.HeaderRow, options.ProtectFormulas, chkPreview.Checked, options.CreateReport));

            lastRunOptions = options;
            worker.RunWorkerAsync(options);
        }

        // ---------- base-file dashboard ----------

        private class AnalyzeRequest
        {
            public string BasePath;
            public MergeOptions Options;
        }

        private class AnalyzeResult
        {
            public string BasePath;
            public MergeOptions Options;
            public List<SheetProfile> Profiles;
        }

        // Options that change what the dashboard detects: typed key/header and the key comparison rules
        private MergeOptions BuildAnalysisOptions(string basePath)
        {
            MergeOptions o = new MergeOptions();
            o.BasePath = basePath;
            o.FillEmptyOnly = true;
            o.AutoLayout = true;
            o.KeyColumns = txtKeyColumns.Text.Trim();
            o.HeaderRow = (int)numHeaderRow.Value;
            o.IgnoreWhitespace = chkIgnoreSpace.Checked;
            o.IgnoreCase = chkIgnoreCase.Checked;
            if (string.Equals(basePath, sheetSettingsPath, StringComparison.OrdinalIgnoreCase))
            {
                foreach (KeyValuePair<string, SheetSetting> kv in sheetSettings) o.SheetSettings[kv.Key] = kv.Value.Clone();
            }
            return o;
        }

        private void BtnAnalyzeBase_Click(object sender, EventArgs e)
        {
            string basePath = txtBasePath.Text;
            if (string.IsNullOrEmpty(basePath))
            {
                MessageBox.Show("먼저 원본(기준) 엑셀 파일을 선택해 주세요.", "경로 오류", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (!System.IO.File.Exists(basePath))
            {
                MessageBox.Show("원본 파일을 찾을 수 없습니다.\n" + basePath, "경로 오류", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (worker.IsBusy || resetWorker.IsBusy || analyzeWorker.IsBusy) return;

            SetBusy(true);
            progressBar.SetProgress(ProgressState.Running, 0, "기준파일 분석 중…");
            AppendLog("📊 기준파일 분석 시작: " + System.IO.Path.GetFileName(basePath));
            analyzeWorker.RunWorkerAsync(new AnalyzeRequest { BasePath = basePath, Options = BuildAnalysisOptions(basePath) });
        }

        private void AnalyzeWorker_DoWork(object sender, DoWorkEventArgs e)
        {
            BackgroundWorker source = (BackgroundWorker)sender;
            AnalyzeRequest req = (AnalyzeRequest)e.Argument;
            List<SheetProfile> profiles = BaseAnalyzer.Analyze(req.BasePath, req.Options, (percent, status) => source.ReportProgress(percent, status));
            e.Result = new AnalyzeResult { BasePath = req.BasePath, Options = req.Options, Profiles = profiles };
        }

        private void AnalyzeWorker_RunWorkerCompleted(object sender, RunWorkerCompletedEventArgs e)
        {
            SetBusy(false);
            if (e.Error != null)
            {
                progressBar.SetProgress(ProgressState.Error, progressBar.Percent, "기준파일 분석 실패");
                AppendLog("❌ 기준파일 분석 실패: " + e.Error.Message);
                if (!logExpanded) SetExpanded(optsExpanded, true);
                MessageBox.Show(this, e.Error.Message, "기준파일 분석 실패", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            AnalyzeResult r = (AnalyzeResult)e.Result;
            progressBar.SetProgress(ProgressState.Done, 100, "기준파일 분석 완료");
            int review = 0;
            foreach (SheetProfile p in r.Profiles) if (p.NeedsKeyReview) review++;
            AppendLog(string.Format("📊 시트 {0}개 분석 완료{1}", r.Profiles.Count, review > 0 ? " · 기준열 확인이 필요한 시트 " + review + "개" : ""));

            using (BaseDashboardDialog dlg = new BaseDashboardDialog(r.BasePath, r.Profiles, r.Options, rdoUpdate.Checked))
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                if (!string.Equals(txtBasePath.Text, r.BasePath, StringComparison.OrdinalIgnoreCase)) return;
                sheetSettings = new Dictionary<string, SheetSetting>(dlg.Settings, StringComparer.Ordinal);
                sheetSettingsPath = r.BasePath;
                if (dlg.OverwriteValues) rdoUpdate.Checked = true;
                else rdoFillEmpty.Checked = true;
                UpdateBaseSettingsLabel();
                string desc = ExcelDiffEngine.DescribeSheetSettings(new MergeOptions { SheetSettings = sheetSettings });
                AppendLog("✅ 대시보드 설정 적용: 반영 방식 = " + (dlg.OverwriteValues ? "변경값도 업데이트" : "빈 칸만 채우기")
                    + (desc.Length > 0 ? " · 시트별 기준 " + desc : " · 모든 시트 자동 인식"));
            }
        }

        private void ClearSheetSettings()
        {
            if (sheetSettings.Count == 0 && sheetSettingsPath.Length == 0) return;
            sheetSettings = new Dictionary<string, SheetSetting>(StringComparer.Ordinal);
            sheetSettingsPath = "";
            UpdateBaseSettingsLabel();
        }

        private void UpdateBaseSettingsLabel()
        {
            if (lblBaseSettings == null) return;
            if (sheetSettings.Count == 0)
            {
                lblBaseSettings.Text = "";
                return;
            }
            string desc = ExcelDiffEngine.DescribeSheetSettings(new MergeOptions { SheetSettings = sheetSettings });
            lblBaseSettings.Text = "🔑 시트별 기준 지정: " + desc;
            new ToolTip { AutoPopDelay = 15000 }.SetToolTip(lblBaseSettings, "기준파일 대시보드에서 지정한 시트별 기준열·머리글 행\n" + desc.Replace(", ", "\n"));
        }

        private void SetBusy(bool busy)
        {
            btnRun.Enabled = !busy;
            btnReset.Enabled = !busy;
            btnClearBoth.Enabled = !busy;
            btnRestore.Enabled = !busy;
            btnAnalyzeBase.Enabled = !busy;
        }

        private void SelectColorChip(ColorChipButton targetChip)
        {
            if (targetChip == null) return;
            foreach (var chip in colorChips)
            {
                chip.IsSelected = (chip == targetChip);
            }
            selectedColorOle = targetChip.OleColor;
        }

        private void Worker_DoWork(object sender, DoWorkEventArgs e)
        {
            BackgroundWorker source = (BackgroundWorker)sender;
            MergeOptions options = (MergeOptions)e.Argument;
            e.Result = ExcelDiffEngine.ProcessMerge(options, AppendLog, (percent, status) => source.ReportProgress(percent, status));
        }

        // Runs on the UI thread with MainForm as owner so the preview dialog always stays in front
        private bool ShowPreview(List<ChangeItem> plannedItems)
        {
            if (this.InvokeRequired)
            {
                return (bool)this.Invoke(new Func<List<ChangeItem>, bool>(ShowPreview), plannedItems);
            }
            using (PreviewDialog dlg = new PreviewDialog(plannedItems))
            {
                return dlg.ShowDialog(this) == DialogResult.OK;
            }
        }

        private void BtnRestore_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(txtBasePath.Text))
            {
                MessageBox.Show("복원할 원본 파일을 먼저 선택해 주세요.", "경로 오류", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            List<BackupManager.BackupEntry> backups = BackupManager.List(txtBasePath.Text);
            if (backups.Count == 0)
            {
                MessageBox.Show("이 원본 파일의 자동 백업이 없습니다.\n(백업은 원본과 같은 폴더에 원본이름_backup_날짜_시간 형식으로 만들어집니다)", "백업 없음", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            using (BackupRestoreDialog dlg = new BackupRestoreDialog(System.IO.Path.GetFileName(txtBasePath.Text), backups))
            {
                if (dlg.ShowDialog(this) != DialogResult.OK || dlg.Selected == null) return;
                try
                {
                    BackupManager.Restore(txtBasePath.Text, dlg.Selected.FullPath, AppendLog);
                    BackupManager.Prune(txtBasePath.Text, 10, AppendLog);
                    progressBar.SetProgress(ProgressState.Done, 100, "백업으로 복원 완료 · " + dlg.Selected.Time.ToString("yyyy-MM-dd HH:mm:ss"));
                    MessageBox.Show("원본을 선택한 백업 상태로 되돌렸습니다.\n복원 직전 상태도 새 백업으로 보관했습니다.", "복원 완료", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    AppendLog("❌ 복원 실패: " + ex.Message);
                    DebugLog.Error("백업 복원 실패", ex);
                    MessageBox.Show("복원하지 못했습니다:\n" + ex.Message, "복원 오류", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        // Shared by the merge and reset workers; runs on the UI thread
        private void Worker_ProgressChanged(object sender, ProgressChangedEventArgs e)
        {
            progressBar.SetProgress(ProgressState.Running, e.ProgressPercentage, e.UserState as string);
        }

        private void Worker_RunWorkerCompleted(object sender, RunWorkerCompletedEventArgs e)
        {
            btnRun.Enabled = true;
            btnReset.Enabled = true;
            btnClearBoth.Enabled = true;
            btnRestore.Enabled = true;
            btnAnalyzeBase.Enabled = true;
            if (e.Error != null)
            {
                progressBar.SetProgress(ProgressState.Error, progressBar.Percent, "오류로 중단되었습니다 — 아래 로그를 확인해 주세요");
                AppendLog("❌ 오류 발생: " + e.Error.Message);
                DebugLog.Error("취합 작업 실패", e.Error);
                if (!logExpanded) SetExpanded(optsExpanded, true);
                MessageBox.Show(this, "취합 중 오류가 발생했습니다:\n" + e.Error.Message, "오류", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                MergeResult result = (MergeResult)e.Result;
                if (result.Cancelled)
                {
                    progressBar.SetProgress(ProgressState.Idle, 0, "취소됨 · 원본은 바뀌지 않았습니다");
                    MessageBox.Show("미리보기에서 취소해 원본은 바뀌지 않았습니다.", "취소됨", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                int count = result.AppliedCells;
                string newRows = result.NewRows > 0 ? " · 새 행 " + result.NewRows + "개" : "";
                progressBar.SetProgress(ProgressState.Done, 100, "취합 완료 · 총 " + count + "개 셀 반영" + newRows);
                AppendLog("🎉 취합 완료! 총 " + count + "개 셀 변경사항 누적 반영됨." + newRows);

                ResultSummary summary = ResultSummary.From(result, lastRunOptions);
                if (summary.NeedsReview)
                {
                    AppendLog("⚠️ 확인할 항목: " + string.Join(" · ", summary.ReviewNotes().ToArray()));
                }
                try
                {
                    using (ResultDashboardDialog dlg = new ResultDashboardDialog(summary, OpenExcelFile))
                    {
                        dlg.ShowDialog(this);
                    }
                }
                catch (Exception exDash)
                {
                    // The dashboard is only a view: if it fails, still tell the user the merge result
                    DebugLog.Error("결과 대시보드 표시 실패", exDash);
                    MessageBox.Show("취합이 완료되었습니다.\n\n" + summary.Headline, "완료", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        }

        private void BtnReset_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(txtBasePath.Text))
            {
                MessageBox.Show("초기화할 원본 파일 경로를 먼저 선택해 주세요.", "경로 오류", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            DialogResult dr = MessageBox.Show(
                "선택한 원본 파일의 시트에서 취합으로 반영된 메모(주석)와 하이라이트 음영만 선택 초기화하시겠습니까?\n(원본 고유 서식 및 사용자 개별 주석은 그대로 유지됩니다)\n\n대상 파일: " + System.IO.Path.GetFileName(txtBasePath.Text),
                "메모 및 음영 선택 초기화 확인",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question
            );

            if (dr != DialogResult.Yes) return;

            btnRun.Enabled = false;
            btnReset.Enabled = false;
            btnClearBoth.Enabled = false;
            btnRestore.Enabled = false;
            btnAnalyzeBase.Enabled = false;
            txtLog.Clear();
            progressBar.SetProgress(ProgressState.Running, 0, "메모 & 음영 제거를 시작합니다…");
            AppendLog("원본 파일의 메모 및 음영 제거 작업 시작...");

            string basePath = txtBasePath.Text;
            string sheetName = txtSheetName.Text.Trim();

            resetWorker.RunWorkerAsync(new object[] { basePath, sheetName });
        }

        private void ResetWorker_DoWork(object sender, DoWorkEventArgs e)
        {
            BackgroundWorker source = (BackgroundWorker)sender;
            object[] args = (object[])e.Argument;
            int count = ExcelDiffEngine.ResetHighlightsAndComments(
                (string)args[0],
                (string)args[1],
                AppendLog,
                (percent, status) => source.ReportProgress(percent, status)
            );
            e.Result = count;
        }

        private void ResetWorker_RunWorkerCompleted(object sender, RunWorkerCompletedEventArgs e)
        {
            btnRun.Enabled = true;
            btnReset.Enabled = true;
            btnClearBoth.Enabled = true;
            btnRestore.Enabled = true;
            btnAnalyzeBase.Enabled = true;
            if (e.Error != null)
            {
                progressBar.SetProgress(ProgressState.Error, progressBar.Percent, "오류로 중단되었습니다 — 아래 로그를 확인해 주세요");
                AppendLog("❌ 초기화 중 오류 발생: " + e.Error.Message);
                DebugLog.Error("초기화 작업 실패", e.Error);
                if (!logExpanded) SetExpanded(optsExpanded, true);
                MessageBox.Show(this, "초기화 중 오류가 발생했습니다:\n" + e.Error.Message, "오류", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                int count = (int)e.Result;
                progressBar.SetProgress(ProgressState.Done, 100, "초기화 완료 · " + count + "개 시트 정리됨");
                AppendLog("🎉 초기화 완료! 총 " + count + "개 시트의 메모 및 음영이 깨끗하게 제거되었습니다.");
                MessageBox.Show("성공적으로 원본 파일의 메모 및 음영 배경색이 제거되었습니다!", "초기화 완료", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void OpenExcelFile(string filePath)
        {
            if (string.IsNullOrEmpty(filePath))
            {
                MessageBox.Show("엑셀 파일 경로가 지정되지 않았습니다.", "경로 오류", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            try
            {
                string fullPath = System.IO.Path.GetFullPath(filePath);
                if (!System.IO.File.Exists(fullPath))
                {
                    MessageBox.Show("해당 엑셀 파일이 존재하지 않습니다:\n" + fullPath, "파일 오류", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                System.Diagnostics.Process.Start(fullPath);
            }
            catch (Exception ex)
            {
                MessageBox.Show("엑셀 파일 실행 중 오류가 발생했습니다:\n" + ex.Message, "실행 오류", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
