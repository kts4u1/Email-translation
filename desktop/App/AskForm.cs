using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace DnRequest
{
    /// <summary>원본 메일에 없는 Work order / MR 번호 / 휴대폰과 받는 사람·참조를 묻는 창</summary>
    internal sealed class AskForm : Form
    {
        private const int ValueWidth = 440;
        private const int MaxLinks = 8;

        private readonly TextBox wo = new TextBox();
        private readonly TextBox caseNo = new TextBox();
        private readonly TextBox phone = new TextBox();
        private readonly TextBox to = new TextBox();
        private readonly TextBox cc = new TextBox();
        private readonly FlowLayoutPanel toLinks = LinkPanel();
        private readonly FlowLayoutPanel ccLinks = LinkPanel();
        private readonly CheckBox saveDefault = new CheckBox();
        private readonly List<string> toSuggestions, ccSuggestions;
        private readonly bool askPhone;

        public AskAnswer Answer { get; private set; }

        public AskForm(AskRequest request)
        {
            askPhone = request.AskPhone;
            toSuggestions = request.ToSuggestions ?? new List<string>();
            ccSuggestions = request.CcSuggestions ?? new List<string>();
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
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, ValueWidth));

            string who = (request.Hospital.Length > 0 ? "[" + request.Hospital + "] " : "") + request.Engineer;
            AddWide(grid, new Label
            {
                Text = (request.Manual ? "선택한 메일" : "새 요청 메일") + ": " + who + "\n부품: " + request.Parts,
                AutoSize = true,
                Font = new Font("맑은 고딕", 10F, FontStyle.Bold),
                Margin = new Padding(0, 0, 0, 6),
            });
            AddWide(grid, Hint("원본 메일에 없는 값입니다. 비워 두면 초안에서 Work order 는 \"WO-\" 만 넣고, MR 번호는 비워 둡니다."));

            wo.Text = request.Wo;
            AddRow(grid, "Work order", wo);
            AddRow(grid, "MR 번호", caseNo);
            if (askPhone)
            {
                AddRow(grid, request.Engineer + " 휴대폰", phone);
                AddWide(grid, Hint("입력한 번호는 설정 파일에 저장되어 다음부터 자동으로 씁니다."));
            }

            // 받는 사람·참조: 기본값을 넣어 두고, 주소록(자주 쓴 순서)에서 눌러서 추가
            to.Text = request.To ?? "";
            cc.Text = request.Cc ?? "";
            AddRow(grid, "받는 사람", to, 12);
            AddRow(grid, "", toLinks);
            AddRow(grid, "참조", cc);
            AddRow(grid, "", ccLinks);
            saveDefault.Text = "이 받는 사람·참조를 기본으로 저장 (다음 메일부터 처음에 들어감)";
            saveDefault.AutoSize = true;
            saveDefault.Margin = new Padding(0, 4, 0, 0);
            AddRow(grid, "", saveDefault);
            AddRow(grid, "", Hint("보낸 주소는 자동으로 기억해 칸 아래에 자주 쓴 순서로 나옵니다. 주소는 세미콜론(;)으로 구분합니다."));
            to.TextChanged += (s, e) => RefreshLinks();
            cc.TextChanged += (s, e) => RefreshLinks();
            RefreshLinks();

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
                Answer = new AskAnswer
                {
                    Wo = wo.Text.Trim(),
                    CaseNo = caseNo.Text.Trim(),
                    Phone = askPhone ? phone.Text.Trim() : "",
                    To = to.Text,
                    Cc = cc.Text,
                    SaveAsDefault = saveDefault.Checked,
                };
            };
            Shown += (s, e) =>
            {
                Activate();
                (wo.Text.Length > 0 ? caseNo : wo).Focus();
            };
        }

        // 두 칸 어디에도 아직 없는 주소만, 자주 쓴 순서로
        private void RefreshLinks()
        {
            var present = new HashSet<string>(
                Converter.SplitRecipients(to.Text + ";" + cc.Text).Select(a => a.ToLowerInvariant()));
            Fill(toLinks, toSuggestions.Where(a => !present.Contains(a.ToLowerInvariant())).Take(MaxLinks).ToList(), to);
            Fill(ccLinks, ccSuggestions.Where(a => !present.Contains(a.ToLowerInvariant())).Take(MaxLinks).ToList(), cc);
        }

        private static void Fill(FlowLayoutPanel panel, List<string> addresses, TextBox target)
        {
            panel.SuspendLayout();
            panel.Controls.Clear();
            if (addresses.Count > 0)
                panel.Controls.Add(new Label { Text = "자주 쓴 주소:", AutoSize = true, ForeColor = Color.DimGray, Margin = new Padding(0, 2, 4, 2) });
            foreach (string addr in addresses)
            {
                var link = new LinkLabel { Text = "+ " + addr, AutoSize = true, Margin = new Padding(0, 2, 10, 2), LinkBehavior = LinkBehavior.HoverUnderline };
                string a = addr;
                link.LinkClicked += (s, e) => Append(target, a);
                panel.Controls.Add(link);
            }
            panel.Visible = addresses.Count > 0;
            panel.ResumeLayout();
        }

        private static void Append(TextBox box, string addr)
        {
            string t = box.Text.TrimEnd();
            box.Text = t.Length == 0 ? addr : t.EndsWith(";") ? t + " " + addr : t + "; " + addr;
            box.SelectionStart = box.Text.Length;
            box.Focus();
        }

        private static FlowLayoutPanel LinkPanel()
        {
            return new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                MaximumSize = new Size(ValueWidth, 0),
                Margin = new Padding(0, 0, 0, 2),
            };
        }

        private static Label Hint(string text)
        {
            return new Label { Text = text, AutoSize = true, ForeColor = Color.DimGray, Margin = new Padding(0, 0, 0, 8), MaximumSize = new Size(ValueWidth, 0) };
        }

        private static void AddRow(TableLayoutPanel grid, string label, Control box, int topGap = 0)
        {
            grid.RowCount++;
            grid.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 6 + topGap, 12, 6) });
            if (box is TextBox)
            {
                box.Dock = DockStyle.Fill;
                box.Margin = new Padding(0, 3 + topGap, 0, 3);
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
