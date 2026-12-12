using System;
using System.Drawing;
using System.Windows.Forms;

namespace DnRequest
{
    /// <summary>원본 메일에 없는 Work order / MR 번호 / 휴대폰을 묻는 창</summary>
    internal sealed class AskForm : Form
    {
        private readonly TextBox wo = new TextBox();
        private readonly TextBox caseNo = new TextBox();
        private readonly TextBox phone = new TextBox();
        private readonly bool askPhone;

        public AskAnswer Answer { get; private set; }

        public AskForm(AskRequest request)
        {
            askPhone = request.AskPhone;
            Text = TrayApp.Title + " - 정보 입력";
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
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 260));

            string who = (request.Hospital.Length > 0 ? "[" + request.Hospital + "] " : "") + request.Engineer;
            AddWide(grid, new Label
            {
                Text = (request.Manual ? "선택한 메일" : "새 요청 메일") + ": " + who + "\n부품: " + request.Parts,
                AutoSize = true,
                Font = new Font("맑은 고딕", 10F, FontStyle.Bold),
                Margin = new Padding(0, 0, 0, 6),
            });
            AddWide(grid, new Label
            {
                Text = "원본 메일에 없는 값입니다. 비워 두면 초안에 노란 빈칸(____)으로 표시됩니다.",
                AutoSize = true,
                ForeColor = Color.DimGray,
                Margin = new Padding(0, 0, 0, 8),
            });

            wo.Text = request.Wo;
            AddRow(grid, "Work order", wo);
            AddRow(grid, "MR 번호", caseNo);
            if (askPhone)
            {
                AddRow(grid, request.Engineer + " 휴대폰", phone);
                AddWide(grid, new Label
                {
                    Text = "입력한 번호는 설정 파일에 저장되어 다음부터 자동으로 씁니다.",
                    AutoSize = true,
                    ForeColor = Color.DimGray,
                });
            }

            var ok = new Button { Text = "초안 만들기", DialogResult = DialogResult.OK, AutoSize = true, Padding = new Padding(8, 2, 8, 2) };
            var skip = new Button { Text = "건너뛰기", DialogResult = DialogResult.Cancel, AutoSize = true, Padding = new Padding(8, 2, 8, 2) };
            var buttons = new FlowLayoutPanel
            {
                FlowDirection = FlowDirection.RightToLeft,
                AutoSize = true,
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 12, 0, 0),
            };
            buttons.Controls.Add(skip);
            buttons.Controls.Add(ok);
            AddWide(grid, buttons);

            Controls.Add(grid);
            AcceptButton = ok;
            CancelButton = skip;
            ok.Click += (s, e) =>
            {
                Answer = new AskAnswer { Wo = wo.Text.Trim(), CaseNo = caseNo.Text.Trim(), Phone = askPhone ? phone.Text.Trim() : "" };
            };
            Shown += (s, e) =>
            {
                Activate();
                (wo.Text.Length > 0 ? caseNo : wo).Focus();
            };
        }

        private static void AddRow(TableLayoutPanel grid, string label, TextBox box)
        {
            grid.RowCount++;
            grid.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 6, 12, 6) });
            box.Dock = DockStyle.Fill;
            box.Margin = new Padding(0, 3, 0, 3);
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
