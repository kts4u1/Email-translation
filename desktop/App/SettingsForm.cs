using System;
using System.Drawing;
using System.Windows.Forms;

namespace DnRequest
{
    /// <summary>메일 양식(받는 사람·참조·제목·본문 글)을 고치는 설정 창. 저장하면 DNRequest.ini 의 [Mail] 에 적는다</summary>
    internal sealed class SettingsForm : Form
    {
        private const int ValueWidth = 520;

        private readonly TextBox to = new TextBox();
        private readonly TextBox cc = new TextBox();
        private readonly TextBox subject = new TextBox();
        private readonly TextBox intro = new TextBox();

        public string To => to.Text;
        public string Cc => cc.Text;
        public string Subject => subject.Text;
        public string Intro => intro.Text;

        public SettingsForm(ConverterSettings current)
        {
            Text = TrayApp.Title + " - 설정";
            Font = new Font("맑은 고딕", 9F);
            AutoScaleMode = AutoScaleMode.Font;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = true;
            TopMost = true;
            StartPosition = FormStartPosition.CenterScreen;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;
            Padding = new Padding(12);

            var grid = new TableLayoutPanel
            {
                ColumnCount = 2,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
            };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, ValueWidth));

            AddWide(grid, new Label
            {
                Text = "DN Request 메일 양식",
                AutoSize = true,
                Font = new Font("맑은 고딕", 10F, FontStyle.Bold),
                Margin = new Padding(0, 0, 0, 6),
            });

            to.Text = current.To ?? "";
            cc.Text = current.Cc ?? "";
            subject.Text = current.SubjectTemplate ?? "";
            intro.Text = (current.Intro ?? "").Replace("\r\n", "\n").Replace('\r', '\n').Replace("\n", "\r\n");
            intro.Multiline = true;
            intro.AcceptsReturn = true;
            intro.ScrollBars = ScrollBars.Vertical;
            intro.WordWrap = true;
            intro.Height = 130;

            AddRow(grid, "받는 사람", to);
            AddRow(grid, "참조", cc);
            AddRow(grid, "", Hint("주소는 세미콜론(;)으로 구분합니다. 메일 주소, \"표시 이름 <메일 주소>\", Outlook 주소록의 이름 모두 됩니다.\n" +
                                  "{senderEmail} = 요청 메일을 보낸 사람, {engineerEmail} = 요청한 엔지니어"));
            AddRow(grid, "제목", subject, 6);
            AddRow(grid, "", Hint("{subject} = 받은 요청 메일의 제목 (RE:/FW: 는 뗌). 그 밖에 {wo} {hospital} {caseNo} {modality} {engineer}"));
            AddRow(grid, "본문 글", intro, 6);
            AddRow(grid, "", Hint("한 줄이 한 단락입니다. 모두 표 위에 들어갑니다.\n" +
                                  "{표} 만 있는 줄을 넣으면 그 아래 줄은 표 밑에 들어갑니다. (예: 감사합니다. 를 표 아래로)"));

            var ok = new Button { Text = "저장", DialogResult = DialogResult.OK, AutoSize = true, Padding = new Padding(8, 2, 8, 2) };
            var cancel = new Button { Text = "취소", DialogResult = DialogResult.Cancel, AutoSize = true, Padding = new Padding(8, 2, 8, 2) };
            var buttons = new FlowLayoutPanel
            {
                FlowDirection = FlowDirection.RightToLeft,
                AutoSize = true,
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 12, 0, 0),
            };
            buttons.Controls.Add(cancel);
            buttons.Controls.Add(ok);
            AddWide(grid, buttons);
            AddWide(grid, Hint("저장하면 다음 메일부터 적용됩니다. 그 밖의 설정은 아이콘 메뉴의 [설정 파일 열기] 에서 고칩니다."));

            Controls.Add(grid);
            AcceptButton = ok;
            CancelButton = cancel;
            Shown += (s, e) =>
            {
                Activate();
                to.Focus();
                to.SelectionStart = to.Text.Length;
            };
        }

        private static Label Hint(string text)
        {
            return new Label { Text = text, AutoSize = true, ForeColor = Color.DimGray, Margin = new Padding(0, 0, 0, 8), MaximumSize = new Size(ValueWidth, 0) };
        }

        private static void AddRow(TableLayoutPanel grid, string label, Control box, int topGap = 0)
        {
            grid.RowCount++;
            grid.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left | AnchorStyles.Top, Margin = new Padding(0, 6 + topGap, 12, 6) });
            if (box is TextBox t)
            {
                // 여러 줄 칸은 크기를 직접 정함 (자동 크기 행에서 Dock 하면 높이가 글자 수에 따라 바뀜)
                if (t.Multiline)
                {
                    t.Size = new Size(ValueWidth, t.Height);
                    t.Anchor = AnchorStyles.Left | AnchorStyles.Top;
                }
                else
                {
                    t.Dock = DockStyle.Fill;
                }
                t.Margin = new Padding(0, 3 + topGap, 0, 3);
            }
            grid.Controls.Add(box);
        }

        private static void AddWide(TableLayoutPanel grid, Control control)
        {
            grid.RowCount++;
            grid.Controls.Add(control);
            grid.SetColumnSpan(control, 2);
        }
    }
}
