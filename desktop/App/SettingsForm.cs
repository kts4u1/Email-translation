using System;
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
            var kit = new DialogKit(this, "DN Request - 설정", 44);
            kit.Header("설정", "메일 양식", "변환한 DN Request 초안에 들어갈 받는 사람·참조·제목·본문 글");
            kit.BeginBody();

            to.Text = current.To ?? "";
            cc.Text = current.Cc ?? "";
            subject.Text = current.SubjectTemplate ?? "";
            intro.Text = (current.Intro ?? "").Replace("\r\n", "\n").Replace('\r', '\n').Replace("\n", "\r\n");

            kit.Field("받는 사람", kit.Input(to));
            kit.Field("참조", kit.Input(cc),
                "주소는 세미콜론(;)으로 구분합니다. 메일 주소, \"표시 이름 <메일 주소>\", Outlook 주소록의 이름 모두 됩니다.\n" +
                "{senderEmail} = 요청 메일을 보낸 사람,  {engineerEmail} = 요청한 엔지니어");
            kit.Field("제목", kit.Input(subject),
                "{subject} = 받은 요청 메일의 제목 (RE:/FW: 는 뗌).  그 밖에 {wo} {hospital} {modality} {engineer}");
            kit.Field("본문 글", kit.Input(intro, 6),
                "한 줄이 한 단락이고, 모두 표 위에 들어갑니다.\n" +
                "{표} 만 있는 줄을 넣으면 그 아래 줄은 표 밑에 들어갑니다. (예: 감사합니다. 를 표 아래로)");

            var ok = kit.Primary("저장");
            var cancel = kit.Secondary("취소");
            ok.DialogResult = DialogResult.OK;
            cancel.DialogResult = DialogResult.Cancel;
            kit.Footer("저장하면 다음 메일부터 적용됩니다.\n그 밖의 설정: 아이콘 메뉴 → 설정 파일 열기", cancel, ok);

            Shown += (s, e) =>
            {
                Activate();
                to.Focus();
                to.SelectionStart = to.Text.Length;
            };
        }
    }
}
