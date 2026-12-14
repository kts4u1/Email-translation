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
        private const int CheckSeconds = 10;

        private readonly TextBox wo = new TextBox();
        private readonly TextBox phone = new TextBox();
        private readonly TextBox to = new TextBox();
        private readonly TextBox cc = new TextBox();
        private readonly FlowLayoutPanel toLinks, ccLinks;
        private readonly CheckBox saveDefault = new CheckBox();
        private readonly List<string> toSuggestions, ccSuggestions;
        private readonly bool askPhone;
        private readonly DialogKit kit;
        private readonly Pill waiting;
        private readonly Timer timer = new Timer();

        public AskAnswer Answer { get; private set; }

        public AskForm(AskRequest request)
        {
            askPhone = request.AskPhone;
            toSuggestions = request.ToSuggestions ?? new List<string>();
            ccSuggestions = request.CcSuggestions ?? new List<string>();
            kit = new DialogKit(this, "DN Request - 정보 입력", 40);

            // 머리 띠: 병원 / 엔지니어 · 부품, 오른쪽 위에 기다리는 메일 수
            string title = request.Hospital.Length > 0 ? request.Hospital : request.Engineer.Length > 0 ? request.Engineer : "요청 메일";
            var sub = new List<string>();
            if (request.Hospital.Length > 0 && request.Engineer.Length > 0) sub.Add(request.Engineer);
            if (request.Parts.Length > 0) sub.Add(request.Parts.Replace(" / ", "  ·  "));
            waiting = kit.Header(request.Manual ? "선택한 메일 변환" : "새 요청 메일", title, string.Join("  ·  ", sub));
            ShowWaiting(request.Waiting);
            kit.BeginBody();

            wo.Text = request.Wo;
            kit.Field("Work order", kit.Input(wo), "원본 메일에 없는 번호입니다. 비워 두면 초안에 \"WO-\" 만 넣습니다.");
            if (askPhone)
                kit.Field(request.Engineer + " 휴대폰", kit.Input(phone), "입력한 번호는 저장되어 다음부터 자동으로 씁니다.");

            // 받는 사람·참조: 기본값을 넣어 두고, 주소록(자주 쓴 순서)에서 눌러서 추가
            kit.Separator();
            toLinks = LinkPanel();
            ccLinks = LinkPanel();
            to.Text = request.To ?? "";
            cc.Text = request.Cc ?? "";
            kit.Field("받는 사람", kit.Input(to));
            kit.Under(toLinks);
            kit.Field("참조", kit.Input(cc));
            kit.Under(ccLinks);
            saveDefault.Text = "이 받는 사람·참조를 다음 메일에도 기본으로 넣기";
            saveDefault.AutoSize = true;
            saveDefault.ForeColor = Theme.Label;
            saveDefault.UseMnemonic = false;
            kit.Under(saveDefault, kit.Em);
            kit.Under(kit.Hint("주소는 세미콜론(;)으로 구분합니다. 한 번 보낸 주소는 칸 아래에 자주 쓴 순서로 나옵니다."), kit.Em / 3);
            to.TextChanged += (s, e) => RefreshLinks();
            cc.TextChanged += (s, e) => RefreshLinks();
            RefreshLinks();

            var ok = kit.Primary("초안 만들기");
            var skip = kit.Secondary("건너뛰기");
            ok.DialogResult = DialogResult.OK;
            skip.DialogResult = DialogResult.Cancel;
            kit.Footer("Enter  초안 만들기\nEsc  건너뛰기", skip, ok);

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

            // 입력 창이 떠 있는 동안 새로 온 요청 메일 수를 확인해 머리 띠에 표시
            if (request.CheckWaiting != null)
            {
                timer.Interval = CheckSeconds * 1000;
                timer.Tick += (s, e) =>
                {
                    timer.Stop();
                    try
                    {
                        ShowWaiting(request.CheckWaiting());
                    }
                    catch (Exception)
                    {
                        // 확인하지 못해도 입력은 계속
                    }
                    if (!IsDisposed && Visible) timer.Start();
                };
                Shown += (s, e) => timer.Start();
                FormClosed += (s, e) => timer.Stop();
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) timer.Dispose();
            base.Dispose(disposing);
        }

        private void ShowWaiting(int n) => waiting.SetText(n > 0 ? "대기 " + n + "건" : "");

        // 두 칸 어디에도 아직 없는 주소만, 자주 쓴 순서로
        private void RefreshLinks()
        {
            var present = new HashSet<string>(
                Converter.SplitRecipients(to.Text + ";" + cc.Text).Select(a => a.ToLowerInvariant()));
            Fill(toLinks, toSuggestions.Where(a => !present.Contains(a.ToLowerInvariant())).Take(MaxLinks).ToList(), to);
            Fill(ccLinks, ccSuggestions.Where(a => !present.Contains(a.ToLowerInvariant())).Take(MaxLinks).ToList(), cc);
        }

        private void Fill(FlowLayoutPanel panel, List<string> addresses, TextBox target)
        {
            panel.SuspendLayout();
            panel.Controls.Clear();
            if (addresses.Count > 0)
            {
                panel.Controls.Add(new Label
                {
                    Text = "자주 쓴 주소",
                    AutoSize = true,
                    Font = kit.HintFont,
                    ForeColor = Theme.Muted,
                    Margin = new Padding(0, kit.Em / 4, kit.Em / 2, 0),
                });
            }
            foreach (string addr in addresses)
            {
                var chip = new Chip("+ " + addr, kit.Em) { Margin = new Padding(0, 0, kit.Em / 3, kit.Em / 4) };
                string a = addr;
                chip.Click += (s, e) => Append(target, a);
                panel.Controls.Add(chip);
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

        private FlowLayoutPanel LinkPanel()
        {
            return new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                MaximumSize = new Size(kit.Width, 0),
                BackColor = Theme.Body,
            };
        }
    }
}
