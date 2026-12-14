using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Windows.Forms;

namespace DnRequest
{
    /// <summary>입력 창·설정 창의 색과 글꼴</summary>
    internal static class Theme
    {
        public const string FontName = "맑은 고딕";
        /// <summary>머리 띠 (알림 영역 아이콘과 같은 남색)</summary>
        public static readonly Color Header = Color.FromArgb(0x20, 0x38, 0x64);
        public static readonly Color HeaderText = Color.White;
        public static readonly Color HeaderSub = Color.FromArgb(0xBF, 0xCD, 0xE4);
        public static readonly Color Accent = Color.FromArgb(0x2F, 0x5C, 0xB8);
        public static readonly Color AccentDark = Color.FromArgb(0x24, 0x4A, 0x96);
        public static readonly Color Body = Color.White;
        public static readonly Color Footer = Color.FromArgb(0xF4, 0xF6, 0xFA);
        public static readonly Color Line = Color.FromArgb(0xD5, 0xDB, 0xE5);
        public static readonly Color Text = Color.FromArgb(0x1F, 0x29, 0x37);
        public static readonly Color Label = Color.FromArgb(0x37, 0x41, 0x51);
        public static readonly Color Muted = Color.FromArgb(0x6B, 0x72, 0x80);
        public static readonly Color ChipBack = Color.FromArgb(0xEC, 0xF1, 0xFB);
        public static readonly Color ChipHover = Color.FromArgb(0xD9, 0xE4, 0xF8);
        public static readonly Color Badge = Color.FromArgb(0xFF, 0xC5, 0x4D);
        public static readonly Color BadgeText = Color.FromArgb(0x3D, 0x2C, 0x00);

        public static GraphicsPath Rounded(RectangleF r, float radius)
        {
            float d = Math.Min(radius * 2, Math.Min(r.Width, r.Height));
            var p = new GraphicsPath();
            if (d <= 1)
            {
                p.AddRectangle(r);
                return p;
            }
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }
    }

    /// <summary>
    /// 입력 창·설정 창 공통 틀: 남색 머리 띠 / 흰 본문(이름은 칸 위에) / 회색 아래 띠(단추).
    ///  - 줄 번호를 직접 정해 넣어, 숨겨지는 칸(주소 목록 등)이 있어도 다른 칸이 밀리지 않음
    ///  - 크기는 픽셀이 아니라 글자 크기(한글 한 글자 폭, Em) 기준이라 화면 배율(125%, 150%)이 커도 잘리지 않음
    /// </summary>
    internal sealed class DialogKit
    {
        /// <summary>한글 한 글자 폭 (픽셀, 지금 화면 배율 기준)</summary>
        public readonly int Em;
        /// <summary>본문 칸의 폭</summary>
        public readonly int Width;
        public readonly Font LabelFont, HintFont, TitleFont, KickerFont;
        private readonly Form form;
        private readonly TableLayoutPanel root, body;
        private readonly int pad;
        private int bodyRow;
        private bool firstField = true;

        public DialogKit(Form form, string windowTitle, int contentEms)
        {
            this.form = form;
            form.Text = windowTitle;
            form.Font = new Font(Theme.FontName, 9F);
            form.ForeColor = Theme.Text;
            form.BackColor = Theme.Body;
            // 크기는 Em 기준으로 직접 계산하므로 자동 배율은 쓰지 않음 (두 번 커지지 않게)
            form.AutoScaleMode = AutoScaleMode.None;
            form.FormBorderStyle = FormBorderStyle.FixedDialog;
            form.MaximizeBox = false;
            form.MinimizeBox = false;
            form.ShowInTaskbar = true;
            form.TopMost = true;
            form.StartPosition = FormStartPosition.CenterScreen;
            form.AutoSize = true;
            form.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            form.Padding = Padding.Empty;

            // 한 글자만 재면 앞뒤 여백이 붙어 크게 나오므로 20자를 여백 없이 재서 나눔
            Em = Math.Max(8, (int)Math.Ceiling(TextRenderer.MeasureText(new string('가', 20), form.Font, Size.Empty, TextFormatFlags.NoPadding).Width / 20.0));
            Width = Em * contentEms;
            pad = Em * 2;
            LabelFont = new Font(Theme.FontName, 9F, FontStyle.Bold);
            HintFont = new Font(Theme.FontName, 8.5F);
            TitleFont = new Font(Theme.FontName, 14F, FontStyle.Bold);
            KickerFont = new Font(Theme.FontName, 8.5F, FontStyle.Bold);

            root = Column(Width + pad * 2);
            root.Margin = Padding.Empty;
            body = Column(Width);
            body.BackColor = Theme.Body;
            body.Padding = new Padding(pad, Em, pad, Em * 3 / 2);
            form.Controls.Add(root);
        }

        private static TableLayoutPanel Column(int width)
        {
            var t = new TableLayoutPanel
            {
                ColumnCount = 1,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Margin = Padding.Empty,
                Padding = Padding.Empty,
            };
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, width));
            return t;
        }

        private static int Add(TableLayoutPanel t, Control c, ref int row)
        {
            t.RowCount = row + 1;
            t.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            t.Controls.Add(c, 0, row);
            return row++;
        }

        private int rootRow;

        // ---------------------------------------------------------------------
        // 머리 띠
        // ---------------------------------------------------------------------
        /// <summary>남색 머리 띠: 작은 말머리 / 큰 제목 / 설명. 오른쪽 위에 표시(배지)를 붙일 수 있음</summary>
        public Pill Header(string kicker, string title, string subtitle)
        {
            var band = new TableLayoutPanel
            {
                ColumnCount = 2,
                BackColor = Theme.Header,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                Margin = Padding.Empty,
                Padding = new Padding(pad, Em * 3 / 2, pad, Em * 3 / 2),
            };
            band.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, Width - Em * 8));
            band.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, Em * 8));
            int r = 0;
            void Line(Control c)
            {
                band.RowCount = r + 1;
                band.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                band.Controls.Add(c, 0, r++);
            }
            Line(new Label { Text = kicker, AutoSize = true, Font = KickerFont, ForeColor = Theme.HeaderSub, Margin = Padding.Empty });
            Line(new Label
            {
                Text = title,
                AutoSize = true,
                Font = TitleFont,
                ForeColor = Theme.HeaderText,
                MaximumSize = new Size(Width - Em * 8, 0),
                Margin = new Padding(0, Em / 3, 0, Em / 4),
                UseMnemonic = false,
            });
            if (!string.IsNullOrEmpty(subtitle))
            {
                Line(new Label
                {
                    Text = subtitle,
                    AutoSize = true,
                    ForeColor = Theme.HeaderSub,
                    MaximumSize = new Size(Width - Em * 8, 0),
                    Margin = Padding.Empty,
                    UseMnemonic = false,
                });
            }
            var pill = new Pill(Em) { Visible = false, Anchor = AnchorStyles.Top | AnchorStyles.Right };
            band.Controls.Add(pill, 1, 0);
            band.SetRowSpan(pill, Math.Max(1, r));
            Add(root, band, ref rootRow);
            return pill;
        }

        /// <summary>본문을 머리 띠 다음에 붙임 (Header 를 부른 뒤, 본문 칸을 넣기 전에)</summary>
        public void BeginBody() => Add(root, body, ref rootRow);

        // ---------------------------------------------------------------------
        // 본문
        // ---------------------------------------------------------------------
        /// <summary>칸 이름(위) + 칸 + 안내(아래, 없으면 null)</summary>
        public void Field(string label, Control input, string hint = null)
        {
            Add(body, new Label
            {
                Text = label,
                AutoSize = true,
                Font = LabelFont,
                ForeColor = Theme.Label,
                Margin = new Padding(0, firstField ? Em / 2 : Em, 0, Em / 3),
                UseMnemonic = false,
            }, ref bodyRow);
            firstField = false;
            input.Margin = Padding.Empty;
            Add(body, input, ref bodyRow);
            if (hint != null) Add(body, Hint(hint), ref bodyRow);
        }

        /// <summary>칸 바로 아래에 붙는 것 (주소 목록, 확인란 등)</summary>
        public void Under(Control c, int topGap = -1)
        {
            c.Margin = new Padding(0, topGap < 0 ? Em / 3 : topGap, 0, 0);
            Add(body, c, ref bodyRow);
        }

        /// <summary>구역 사이 가는 선</summary>
        public void Separator()
        {
            Add(body, new Panel { Height = 1, Width = Width, BackColor = Theme.Line, Margin = new Padding(0, Em * 3 / 2, 0, Em / 4) }, ref bodyRow);
        }

        /// <summary>회색 안내 글 (본문 폭에서 줄바꿈)</summary>
        public Label Hint(string text, int indent = 0)
        {
            return new Label
            {
                Text = text,
                AutoSize = true,
                Font = HintFont,
                ForeColor = Theme.Muted,
                MaximumSize = new Size(Width - indent, 0),
                Margin = new Padding(indent, Em / 3, 0, 0),
                UseMnemonic = false,
            };
        }

        public InputBox Input(TextBox box, int lines = 1) => new InputBox(box, Width, Em, lines);

        // ---------------------------------------------------------------------
        // 아래 띠
        // ---------------------------------------------------------------------
        /// <summary>회색 아래 띠: 왼쪽 안내 글, 오른쪽 단추 (primary 가 맨 오른쪽)</summary>
        public void Footer(string note, FlatButton secondary, FlatButton primary)
        {
            var band = new TableLayoutPanel
            {
                ColumnCount = 2,
                BackColor = Theme.Footer,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                Margin = Padding.Empty,
                Padding = new Padding(pad, Em, pad, Em),
            };
            // 단추 칸은 단추 크기만큼, 나머지는 안내 글
            int gap = Em * 2 / 3;
            int buttonsWidth = primary.Width + gap + secondary.Width;
            int noteWidth = Math.Max(Em * 6, Width - buttonsWidth - Em);
            band.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, noteWidth));
            band.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, Width - noteWidth));
            band.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            band.Paint += (s, e) =>
            {
                using (var pen = new Pen(Theme.Line)) e.Graphics.DrawLine(pen, 0, 0, band.Width, 0);
            };
            band.Controls.Add(new Label
            {
                Text = note ?? "",
                AutoSize = true,
                Font = HintFont,
                ForeColor = Theme.Muted,
                MaximumSize = new Size(noteWidth, 0),
                Anchor = AnchorStyles.Left,
                Margin = Padding.Empty,
                UseMnemonic = false,
            }, 0, 0);
            var buttons = new FlowLayoutPanel
            {
                FlowDirection = FlowDirection.RightToLeft,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = false,
                Anchor = AnchorStyles.Right,
                Margin = Padding.Empty,
                BackColor = Theme.Footer,
            };
            primary.Margin = Padding.Empty;
            secondary.Margin = new Padding(0, 0, gap, 0);
            buttons.Controls.Add(primary);
            buttons.Controls.Add(secondary);
            band.Controls.Add(buttons, 1, 0);
            Add(root, band, ref rootRow);
            form.AcceptButton = primary;
            form.CancelButton = secondary;
        }

        public FlatButton Primary(string text) => new FlatButton(text, true, Em);
        public FlatButton Secondary(string text) => new FlatButton(text, false, Em);
    }

    /// <summary>테두리가 얇은 입력 칸 (누르면 테두리가 파랗게)</summary>
    internal sealed class InputBox : Panel
    {
        public readonly TextBox Box;

        public InputBox(TextBox box, int width, int em, int lines)
        {
            Box = box;
            DoubleBuffered = true;
            BackColor = Color.White;
            int padX = em * 2 / 3, padY = Math.Max(4, em / 2);
            Padding = new Padding(padX, padY, padX - 2, padY);
            box.BorderStyle = BorderStyle.None;
            box.BackColor = Color.White;
            box.ForeColor = Theme.Text;
            box.Dock = DockStyle.Fill;
            box.Margin = Padding.Empty;
            int line = TextRenderer.MeasureText("가A", box.Font).Height;
            if (lines > 1)
            {
                box.Multiline = true;
                box.AcceptsReturn = true;
                box.ScrollBars = ScrollBars.Vertical;
                box.WordWrap = true;
            }
            Size = new Size(width, line * lines + padY * 2 + (lines > 1 ? 2 : 0));
            Controls.Add(box);
            box.GotFocus += (s, e) => Invalidate();
            box.LostFocus += (s, e) => Invalidate();
            Click += (s, e) => box.Focus();
            Cursor = Cursors.IBeam;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            bool focus = Box.Focused;
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            using (var pen = new Pen(focus ? Theme.Accent : Theme.Line, focus ? 2f : 1f))
            using (var path = Theme.Rounded(new RectangleF(focus ? 1 : 0.5f, focus ? 1 : 0.5f, Width - (focus ? 2 : 1.5f), Height - (focus ? 2 : 1.5f)), 4))
            {
                e.Graphics.DrawPath(pen, path);
            }
        }
    }

    /// <summary>둥근 단추. primary = 파란 바탕 흰 글씨, 아니면 흰 바탕 테두리</summary>
    internal sealed class FlatButton : Button
    {
        private readonly bool primary;
        private bool hover, down;

        public FlatButton(string text, bool primary, int em)
        {
            this.primary = primary;
            Text = text;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            FlatStyle = FlatStyle.Flat;
            FlatAppearance.BorderSize = 0;
            Font = new Font(Theme.FontName, 9F, primary ? FontStyle.Bold : FontStyle.Regular);
            Cursor = Cursors.Hand;
            var size = TextRenderer.MeasureText(text, Font);
            Size = new Size(Math.Max(em * 7, size.Width + em * 3), size.Height + em);
            BackColor = Theme.Footer;
            UseMnemonic = false;
        }

        protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { hover = false; down = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e) { down = true; Invalidate(); base.OnMouseDown(e); }
        protected override void OnMouseUp(MouseEventArgs e) { down = false; Invalidate(); base.OnMouseUp(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Parent?.BackColor ?? Theme.Footer);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var r = new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f);
            Color back = primary ? (down || hover ? Theme.AccentDark : Theme.Accent) : (down ? Theme.ChipHover : hover ? Theme.ChipBack : Color.White);
            using (var path = Theme.Rounded(r, 5))
            using (var brush = new SolidBrush(back))
            {
                g.FillPath(brush, path);
                if (!primary)
                {
                    using (var pen = new Pen(Theme.Line)) g.DrawPath(pen, path);
                }
                if (Focused && ShowFocusCues)
                {
                    using (var pen = new Pen(primary ? Color.White : Theme.Accent) { DashStyle = DashStyle.Dot })
                    using (var inner = Theme.Rounded(new RectangleF(3, 3, Width - 7, Height - 7), 3))
                        g.DrawPath(pen, inner);
                }
            }
            TextRenderer.DrawText(g, Text, Font, ClientRectangle, primary ? Color.White : Theme.Label,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
        }
    }

    /// <summary>눌러서 칸에 넣는 주소 (둥근 조각)</summary>
    internal sealed class Chip : Button
    {
        private bool hover;

        public Chip(string text, int em)
        {
            Text = text;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true);
            FlatStyle = FlatStyle.Flat;
            FlatAppearance.BorderSize = 0;
            Font = new Font(Theme.FontName, 8.5F);
            Cursor = Cursors.Hand;
            TabStop = false;
            UseMnemonic = false;
            var size = TextRenderer.MeasureText(text, Font, Size.Empty, TextFormatFlags.NoPadding);
            Size = new Size(size.Width + em, size.Height + em / 3 + 2);
        }

        protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { hover = false; Invalidate(); base.OnMouseLeave(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Parent?.BackColor ?? Theme.Body);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (var path = Theme.Rounded(new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f), Height / 2f))
            using (var brush = new SolidBrush(hover ? Theme.ChipHover : Theme.ChipBack))
                g.FillPath(brush, path);
            TextRenderer.DrawText(g, Text, Font, ClientRectangle, Theme.Accent,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding);
        }
    }

    /// <summary>머리 띠 오른쪽 위의 둥근 표시 (예: "대기 2건")</summary>
    internal sealed class Pill : Control
    {
        private readonly int em;

        public Pill(int em)
        {
            this.em = em;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.SupportsTransparentBackColor, true);
            Font = new Font(Theme.FontName, 8.5F, FontStyle.Bold);
            BackColor = Theme.Header;
            Margin = Padding.Empty;
        }

        public void SetText(string text)
        {
            Text = text ?? "";
            Visible = Text.Length > 0;
            var size = TextRenderer.MeasureText(Text, Font, Size.Empty, TextFormatFlags.NoPadding);
            Size = new Size(size.Width + em * 3 / 2, size.Height + em / 2);
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Theme.Header);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
            using (var path = Theme.Rounded(new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f), Height / 2f))
            using (var brush = new SolidBrush(Theme.Badge))
                g.FillPath(brush, path);
            TextRenderer.DrawText(g, Text, Font, ClientRectangle, Theme.BadgeText,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding);
        }
    }
}
