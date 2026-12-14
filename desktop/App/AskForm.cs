using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace DnRequest
{
    /// <summary>원본 메일에 없는 Work order / 휴대폰과 받는 사람·참조를 묻는 창</summary>
    internal sealed class AskForm : Form
    {
        private const int MaxLinks = 8;

        private readonly TextBox wo = new TextBox();
        private readonly TextBox phone = new TextBox();
        private readonly TextBox to = new TextBox();
        private readonly TextBox cc = new TextBox();
        private readonly FlowLayoutPanel toLinks, ccLinks;
        private readonly CheckBox saveDefault = new CheckBox();
        private readonly List<string> toSuggestions, ccSuggestions;
        private readonly bool askPhone;

        public AskAnswer Answer { get; private set; }

        public AskForm(AskRequest request)
        {
            askPhone = request.AskPhone;
            toSuggestions = request.ToSuggestions ?? new List<string>();
            ccSuggestions = request.CcSuggestions ?? new List<string>();
            FormGrid.SetupDialog(this, TrayApp.Title + " - 정보 입력");
            var grid = new FormGrid(Font, 42);
            toLinks = LinkPanel(grid.ValueWidth);
            ccLinks = LinkPanel(grid.ValueWidth);

            string who = (request.Hospital.Length > 0 ? "[" + request.Hospital + "] " : "") + request.Engineer;
            grid.Wide(new Label
            {
                Text = (request.Manual ? "선택한 메일" : "새 요청 메일") + ": " + who + "\n부품: " + request.Parts,
                AutoSize = true,
                Font = new Font("맑은 고딕", 10F, FontStyle.Bold),
                Margin = new Padding(0, 0, 0, 6),
            });
            grid.Wide(grid.Hint("원본 메일에 없는 값입니다. 비워 두면 초안의 Work order 칸에 \"WO-\" 만 넣습니다.", true));

            wo.Text = request.Wo;
            grid.Row("Work order", wo);
            if (askPhone)
            {
                grid.Row(request.Engineer + " 휴대폰", phone);
                grid.Row(null, grid.Hint("입력한 번호는 설정 파일에 저장되어 다음부터 자동으로 씁니다."));
            }

            // 받는 사람·참조: 기본값을 넣어 두고, 주소록(자주 쓴 순서)에서 눌러서 추가
            to.Text = request.To ?? "";
            cc.Text = request.Cc ?? "";
            grid.Row("받는 사람", to, 8);
            grid.Row(null, toLinks);
            grid.Row("참조", cc);
            grid.Row(null, ccLinks);
            saveDefault.Text = "이 받는 사람·참조를 기본으로 저장";
            saveDefault.AutoSize = true;
            saveDefault.Margin = new Padding(0, 4, 0, 2);
            grid.Row(null, saveDefault);
            grid.Row(null, grid.Hint("체크하면 다음 메일부터 이 주소가 처음부터 들어갑니다. 주소는 세미콜론(;)으로 구분하고, " +
                                     "보낸 주소는 자동으로 기억해 칸 아래에 자주 쓴 순서로 나옵니다."));
            to.TextChanged += (s, e) => RefreshLinks();
            cc.TextChanged += (s, e) => RefreshLinks();
            RefreshLinks();

            var ok = new Button { Text = "초안 만들기", DialogResult = DialogResult.OK };
            var skip = new Button { Text = "건너뛰기", DialogResult = DialogResult.Cancel };
            grid.Wide(grid.Buttons(skip, ok));

            Controls.Add(grid.Panel);
            AcceptButton = ok;
            CancelButton = skip;
            ok.Click += (s, e) =>
            {
                Answer = new AskAnswer
                {
                    Wo = wo.Text.Trim(),
                    Phone = askPhone ? phone.Text.Trim() : "",
                    To = to.Text,
                    Cc = cc.Text,
                    SaveAsDefault = saveDefault.Checked,
                };
            };
            Shown += (s, e) =>
            {
                Activate();
                (askPhone && wo.Text.Length > 0 ? phone : wo).Focus();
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

        private static FlowLayoutPanel LinkPanel(int width)
        {
            return new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                MaximumSize = new Size(width, 0),
                Margin = new Padding(0, 0, 0, 2),
            };
        }
    }
}
