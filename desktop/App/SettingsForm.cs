using System;
using System.Drawing;
using System.Windows.Forms;

namespace DnRequest
{
    /// <summary>메일 양식(받는 사람·참조·제목·본문 글)을 고치는 설정 창. 저장하면 DNRequest.ini 의 [Mail] 에 적는다</summary>
    internal sealed class SettingsForm : Form
    {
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
            FormGrid.SetupDialog(this, TrayApp.Title + " - 설정");
            var grid = new FormGrid(Font, 46);

            grid.Wide(new Label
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
            intro.Height = Font.Height * 7 + 8;

            grid.Row("받는 사람", to);
            grid.Row("참조", cc);
            grid.Row(null, grid.Hint("주소는 세미콜론(;)으로 구분합니다. 메일 주소, \"표시 이름 <메일 주소>\", Outlook 주소록의 이름 모두 됩니다.\n" +
                                     "{senderEmail} = 요청 메일을 보낸 사람, {engineerEmail} = 요청한 엔지니어"));
            grid.Row("제목", subject, 6);
            grid.Row(null, grid.Hint("{subject} = 받은 요청 메일의 제목 (RE:/FW: 는 뗌). 그 밖에 {wo} {hospital} {modality} {engineer}"));
            grid.Row("본문 글", intro, 6);
            grid.Row(null, grid.Hint("한 줄이 한 단락이고, 모두 표 위에 들어갑니다.\n" +
                                     "{표} 만 있는 줄을 넣으면 그 아래 줄은 표 밑에 들어갑니다. (예: 감사합니다. 를 표 아래로)"));

            var ok = new Button { Text = "저장", DialogResult = DialogResult.OK };
            var cancel = new Button { Text = "취소", DialogResult = DialogResult.Cancel };
            grid.Row(null, grid.Hint("저장하면 다음 메일부터 적용됩니다. 그 밖의 설정은 아이콘 메뉴의 [설정 파일 열기] 에서 고칩니다."));
            grid.Wide(grid.Buttons(cancel, ok));

            Controls.Add(grid.Panel);
            AcceptButton = ok;
            CancelButton = cancel;
            Shown += (s, e) =>
            {
                Activate();
                to.Focus();
                to.SelectionStart = to.Text.Length;
            };
        }
    }
}
