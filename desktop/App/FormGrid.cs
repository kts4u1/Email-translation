using System;
using System.Drawing;
using System.Windows.Forms;

namespace DnRequest
{
    /// <summary>
    /// 입력 창·설정 창 공통 배치: 2칸 표(이름 | 값)에 줄 번호를 직접 정해 넣는다.
    ///  - 칸 아래 주소 목록처럼 숨겨지는 칸이 있어도 뒤의 칸이 한 칸씩 밀리지 않음
    ///    (TableLayoutPanel 은 순서대로 넣으면 숨긴 칸을 건너뛰고 다음 칸을 그 자리에 놓음)
    ///  - 폭은 픽셀이 아니라 글자 크기(한글 한 글자 폭) 기준이라 화면 배율(125%, 150%)이 커도 글자가 잘리지 않음
    /// </summary>
    internal sealed class FormGrid
    {
        public readonly TableLayoutPanel Panel;
        /// <summary>한글 한 글자 폭 (픽셀, 지금 화면 배율 기준)</summary>
        public readonly int Em;
        /// <summary>값 칸의 폭</summary>
        public readonly int ValueWidth;
        private int row;

        public FormGrid(Font font, int valueEms)
        {
            // 한 글자만 재면 앞뒤 여백이 붙어 크게 나오므로 20자를 여백 없이 재서 나눔
            Em = Math.Max(8, (int)Math.Ceiling(TextRenderer.MeasureText(new string('가', 20), font, Size.Empty, TextFormatFlags.NoPadding).Width / 20.0));
            ValueWidth = Em * valueEms;
            Panel = new TableLayoutPanel
            {
                ColumnCount = 2,
                RowCount = 0,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
            };
            Panel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            Panel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, ValueWidth));
        }

        private int NextRow()
        {
            Panel.RowCount = row + 1;
            Panel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            return row++;
        }

        /// <summary>이름 | 값 한 줄. label 이 null 이면 값 칸에만 넣음 (칸 아래 안내·목록)</summary>
        public void Row(string label, Control value, int topGap = 0)
        {
            int r = NextRow();
            if (label != null)
            {
                Panel.Controls.Add(new Label
                {
                    Text = label,
                    AutoSize = true,
                    Anchor = value is TextBox t && t.Multiline ? AnchorStyles.Left | AnchorStyles.Top : AnchorStyles.Left,
                    Margin = new Padding(0, 6 + topGap, Em, 6),
                }, 0, r);
            }
            if (value is TextBox box)
            {
                if (box.Multiline)
                {
                    // 여러 줄 칸은 크기를 직접 정함 (자동 크기 줄에서 Dock 하면 높이가 글자 수에 따라 바뀜)
                    box.Size = new Size(ValueWidth, box.Height);
                    box.Anchor = AnchorStyles.Left | AnchorStyles.Top;
                }
                else
                {
                    box.Dock = DockStyle.Fill;
                }
                box.Margin = new Padding(0, 3 + topGap, 0, 3);
            }
            Panel.Controls.Add(value, 1, r);
        }

        /// <summary>두 칸을 모두 쓰는 줄 (제목, 단추 등)</summary>
        public void Wide(Control control)
        {
            int r = NextRow();
            Panel.Controls.Add(control, 0, r);
            Panel.SetColumnSpan(control, 2);
        }

        /// <summary>회색 안내 글 (값 칸 폭에서 줄바꿈)</summary>
        public Label Hint(string text, bool wide = false)
        {
            return new Label
            {
                Text = text,
                AutoSize = true,
                ForeColor = Color.DimGray,
                Margin = new Padding(0, 0, 0, Em * 2 / 3),
                MaximumSize = new Size(ValueWidth + (wide ? Em * 8 : 0), 0),
            };
        }

        /// <summary>오른쪽 정렬 단추 줄</summary>
        public FlowLayoutPanel Buttons(params Button[] buttons)
        {
            var panel = new FlowLayoutPanel
            {
                FlowDirection = FlowDirection.RightToLeft,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                WrapContents = false,
                Margin = new Padding(0, Em, 0, 0),
            };
            foreach (var b in buttons)
            {
                b.AutoSize = true;
                b.AutoSizeMode = AutoSizeMode.GrowAndShrink;
                b.Padding = new Padding(Em / 2, 2, Em / 2, 2);
                panel.Controls.Add(b);
            }
            return panel;
        }

        /// <summary>창 공통 설정: 글꼴, 고정 크기 대화 상자, 내용에 맞춘 크기</summary>
        public static void SetupDialog(Form form, string title)
        {
            form.Text = title;
            form.Font = new Font("맑은 고딕", 9F);
            // 크기는 글자 폭(Em) 기준으로 직접 계산하므로 자동 배율은 쓰지 않음 (두 번 커지지 않게)
            form.AutoScaleMode = AutoScaleMode.None;
            form.FormBorderStyle = FormBorderStyle.FixedDialog;
            form.MaximizeBox = false;
            form.MinimizeBox = false;
            form.ShowInTaskbar = true;
            form.TopMost = true;
            form.StartPosition = FormStartPosition.CenterScreen;
            form.AutoSize = true;
            form.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            form.Padding = new Padding(12);
        }
    }
}
