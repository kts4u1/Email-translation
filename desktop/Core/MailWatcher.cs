using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;

namespace DnRequest
{
    /// <summary>입력 창에 보여 줄 요약과, 물어볼 항목</summary>
    public sealed class AskRequest
    {
        public string Hospital = "", Engineer = "", Parts = "";
        public string Wo = "";
        public bool AskPhone;
        public bool Manual;
        /// <summary>처음에 넣어 둘 받는 사람·참조 (설정의 기본값, "; " 로 구분)</summary>
        public string To = "", Cc = "";
        /// <summary>주소록: 받는 사람 / 참조로 많이 쓴 주소부터</summary>
        public List<string> ToSuggestions = new List<string>(), CcSuggestions = new List<string>();
    }

    /// <summary>입력 창의 답 (null = 건너뛰기)</summary>
    public sealed class AskAnswer
    {
        public string Wo = "", CaseNo = "", Phone = "";
        /// <summary>받는 사람·참조 (null: 설정의 기본값 그대로)</summary>
        public string To, Cc;
        /// <summary>이 받는 사람·참조를 다음부터 처음에 넣을 기본값으로 저장</summary>
        public bool SaveAsDefault;
    }

    /// <summary>설정 파일에 저장 (테스트에서는 가짜로 바꾼다)</summary>
    public interface ISettingsStore
    {
        /// <summary>새로 알게 된 엔지니어 휴대폰</summary>
        void SavePhone(string name, string phone);
        /// <summary>초안에 넣은 받는 사람·참조를 주소록에 기록</summary>
        void RecordRecipients(IList<string> to, IList<string> cc);
        /// <summary>기본 받는 사람·참조 (설정 양식: {engineerEmail} 포함)</summary>
        void SaveDefaultRecipients(string to, string cc);
    }

    /// <summary>화면 (WinForms). 테스트에서는 가짜로 바꾼다</summary>
    public interface IUserInterface
    {
        AskAnswer Ask(AskRequest request);
        void Info(string message);
    }

    /// <summary>실행 중인 Outlook (없으면 null)</summary>
    public interface IOutlookConnector
    {
        object GetApplication();
    }

    public enum WatchState { Running, Paused, NoOutlook, Error }

    /// <summary>
    /// 받은 편지함을 주기적으로 확인해, 프로그램이 켜져 있는 동안 받은 요청 메일을
    /// DN Request 초안(보내기 직전 상태의 새 메일 창)으로 띄운다.
    /// 켜기 전(또는 일시 중지 중)에 받은 메일은 Outlook 이 나중에 동기화해 보여 줘도 변환하지 않는다.
    /// Outlook 객체는 dynamic(지연 바인딩)으로 다룬다. 테스트에서는 같은 이름의 가짜 객체를 쓴다.
    /// </summary>
    public sealed class MailWatcher
    {
        private const int OlMail = 43;
        private const int OlInspector = 35;
        private const int OlFolderInbox = 6;
        private const int OlTo = 1, OlCc = 2;
        /// <summary>메일 서버와 PC 시계 차이를 감안한 여유 (분)</summary>
        private const double GraceMinutes = 1;

        private readonly Func<AppSettings> settings;
        private readonly IOutlookConnector connector;
        private readonly IUserInterface ui;
        private readonly Action<string> log;
        private readonly Func<DateTime> now;
        private readonly ISettingsStore store;

        private dynamic app;
        private dynamic items;
        private int lastCount = -1;
        private string lastTopId;
        private readonly HashSet<string> seen = new HashSet<string>();
        private DateTime watchingSince;
        private bool busy;

        public WatchState State { get; private set; } = WatchState.NoOutlook;
        public bool Paused { get; private set; }
        public string LastError { get; private set; } = "";
        public int Converted { get; private set; }
        /// <summary>이 시각 이후에 받은 메일만 자동 변환 (켠 시각 / 다시 시작한 시각)</summary>
        public DateTime WatchingSince => watchingSince;

        /// <param name="store">엔지니어 휴대폰·주소록·기본 받는 사람을 설정 파일에 저장</param>
        public MailWatcher(Func<AppSettings> settings, IOutlookConnector connector, IUserInterface ui,
            Action<string> log, Func<DateTime> now, ISettingsStore store)
        {
            this.settings = settings;
            this.connector = connector;
            this.ui = ui;
            this.log = log ?? (_ => { });
            this.now = now ?? (() => DateTime.Now);
            this.store = store;
            watchingSince = this.now();
            this.log("자동 변환 시작: " + watchingSince.ToString("HH:mm") + " 이후 받은 메일");
        }

        // ---------------------------------------------------------------------
        // 켜기 / 일시 중지
        // ---------------------------------------------------------------------
        public void Pause()
        {
            Paused = true;
            State = WatchState.Paused;
        }

        /// <summary>다시 시작. 일시 중지 중에 받은 메일은 변환하지 않는다</summary>
        public void Resume()
        {
            Paused = false;
            watchingSince = now();
            lastCount = -1;
            State = WatchState.Running;
            log("자동 변환 다시 시작: " + watchingSince.ToString("HH:mm") + " 이후 받은 메일");
        }

        // ---------------------------------------------------------------------
        // 주기적 확인
        // ---------------------------------------------------------------------
        public WatchState Poll()
        {
            if (Paused) return State = WatchState.Paused;
            if (busy) return State;
            busy = true;
            try
            {
                if (!Connect()) return State = WatchState.NoOutlook;
                var s = settings();
                int count = (int)items.Count;
                string top = TopId();
                if (count == lastCount && top == lastTopId) return State = WatchState.Running;

                var fresh = new List<dynamic>();
                foreach (var entry in Recent(Since(s)))
                {
                    if (seen.Add(entry.Key)) fresh.Add(entry.Value);
                }
                lastCount = count;
                lastTopId = top;
                foreach (var mail in fresh)
                {
                    try
                    {
                        if (IsRequestMail(mail, s)) Convert(mail, false, s);
                    }
                    catch (Exception e)
                    {
                        log("메일 처리 중 오류: " + e.Message);
                    }
                }
                LastError = "";
                return State = WatchState.Running;
            }
            catch (Exception e)
            {
                // Outlook 이 꺼졌거나 바쁨: 다음 확인 때 다시 연결
                Disconnect();
                if (LastError != e.Message) log("Outlook 확인 실패: " + e.Message);
                LastError = e.Message;
                return State = WatchState.Error;
            }
            finally
            {
                busy = false;
            }
        }

        private bool Connect()
        {
            if (app != null && items != null) return true;
            object a = connector.GetApplication();
            if (a == null)
            {
                Disconnect();
                return false;
            }
            app = a;
            dynamic inbox = app.Session.GetDefaultFolder(OlFolderInbox);
            items = inbox.Items;
            items.Sort("[ReceivedTime]", true); // 최근 메일부터
            lastCount = -1;
            lastTopId = null;
            log("Outlook 연결됨");
            return true;
        }

        private void Disconnect()
        {
            Release(items);
            items = null;
            app = null;
            lastCount = -1;
            lastTopId = null;
        }

        private string TopId()
        {
            dynamic first = items.GetFirst();
            if (first == null) return "";
            string id = (string)first.EntryID;
            Release(first);
            return id;
        }

        /// <summary>자동 변환 대상: 켠 시각 이후, MaxAgeHours 안에 받은 메일</summary>
        private DateTime Since(AppSettings s)
        {
            DateTime a = watchingSince.AddMinutes(-GraceMinutes);
            DateTime b = now().AddHours(-s.MaxAgeHours);
            return a > b ? a : b;
        }

        /// <summary>since 이후 받은 항목: (EntryID, 항목). 최근 것부터</summary>
        private List<KeyValuePair<string, dynamic>> Recent(DateTime since)
        {
            var list = new List<KeyValuePair<string, dynamic>>();
            dynamic item = items.GetFirst();
            int guard = 0;
            while (item != null && guard++ < 2000)
            {
                DateTime received;
                string id;
                try
                {
                    received = (DateTime)item.ReceivedTime;
                    id = (string)item.EntryID;
                }
                catch (Exception)
                {
                    item = items.GetNext();
                    continue;
                }
                if (received < since) break;
                list.Add(new KeyValuePair<string, dynamic>(id, item));
                item = items.GetNext();
            }
            return list;
        }

        // ---------------------------------------------------------------------
        // 요청 메일 판별
        // ---------------------------------------------------------------------
        public bool IsRequestMail(dynamic mail, AppSettings s)
        {
            if ((int)mail.Class != OlMail) return false;
            string subject = (string)mail.Subject ?? "";
            if (s.SkipReplies && JsRegex.Test(@"^\s*(re|fw|fwd|회신|전달)\s*[:：]", subject, "i")) return false;
            if (Converter.ParseSubject(subject) == null) return false;
            if (!JsRegex.Test(@"12\s*NC|order\s*[-–—~]?\s*q'?ty", (string)mail.Body ?? "", "i")) return false;
            DateTime received = (DateTime)mail.ReceivedTime;
            if ((now() - received).TotalHours > s.MaxAgeHours || received < Since(s)) return false;
            if (HasCategory(mail, s.MarkCategory)) return false;
            return true;
        }

        private static bool HasCategory(dynamic mail, string category)
        {
            if (string.IsNullOrEmpty(category)) return false;
            string cats = (string)mail.Categories ?? "";
            return cats.Split(',', ';').Any(c => c.Trim().Equals(category, StringComparison.OrdinalIgnoreCase));
        }

        // ---------------------------------------------------------------------
        // 변환 → 초안
        // ---------------------------------------------------------------------
        /// <returns>초안을 띄웠으면 true</returns>
        public bool Convert(dynamic mail, bool manual, AppSettings s)
        {
            string subject = (string)mail.Subject ?? "";
            string body = (string)mail.Body ?? "";
            string html = (string)mail.HTMLBody ?? "";
            var parsed = Converter.ParseEmail(html, body, subject);
            var model = Converter.CreateRequest(parsed, s.Conversion);
            if (model.Rows.Count == 0)
            {
                if (manual) ui.Info("이 메일에서 부품(DN 12NC / Order) 정보를 찾지 못했습니다.\n\n제목: " + subject);
                else log("부품 정보 없음, 건너뜀: " + subject);
                return false;
            }

            model.Wo = Converter.FindWO(subject + "\n" + body);
            if (model.EngineerEmail.Length == 0) model.EngineerEmail = SenderAddress(mail);
            var defaults = Converter.RenderEmail(model, s.Conversion);
            List<string> to = defaults.To, cc = defaults.Cc;
            if (s.AskNumbers)
            {
                int dn = model.Rows.Count(r => r.Type == "DN");
                int order = model.Rows.Count - dn;
                var answer = ui.Ask(new AskRequest
                {
                    Hospital = model.Hospital,
                    Engineer = model.Engineer,
                    Parts = "DN " + dn + "건 / Order " + order + "건",
                    Wo = model.Wo,
                    AskPhone = Converter.FormatPhone(model.Phone).Length == 0,
                    Manual = manual,
                    To = string.Join("; ", to),
                    Cc = string.Join("; ", cc),
                    ToSuggestions = AddressBook.Suggest(s.AddressBook, "to", null, 30),
                    CcSuggestions = AddressBook.Suggest(s.AddressBook, "cc", null, 30),
                });
                if (answer == null)
                {
                    log("건너뜀 (입력 창에서 취소): " + subject);
                    return false;
                }
                model.Wo = answer.Wo ?? "";
                model.CaseNo = answer.CaseNo ?? "";
                string phone = Converter.FormatPhone(answer.Phone);
                if (phone.Length > 0 && Converter.FormatPhone(model.Phone).Length == 0)
                {
                    model.Phone = phone;
                    if (model.Engineer.Length > 0)
                    {
                        Save("휴대폰 번호 저장", () => store?.SavePhone(model.Engineer, phone));
                    }
                }
                if (answer.To != null) to = Converter.SplitRecipients(answer.To);
                if (answer.Cc != null) cc = Converter.SplitRecipients(answer.Cc);
                if (answer.SaveAsDefault)
                {
                    string toTpl = AddressBook.ToTemplate(to, model.EngineerEmail, s.Conversion.To);
                    string ccTpl = AddressBook.ToTemplate(cc, model.EngineerEmail, s.Conversion.Cc);
                    Save("기본 받는 사람 저장", () => store?.SaveDefaultRecipients(toTpl, ccTpl));
                    log("기본 받는 사람·참조 저장: " + toTpl + " / " + ccTpl);
                }
            }

            ShowDraft(model, s, "", to, cc);
            Save("주소록 기록", () => store?.RecordRecipients(to, cc));
            MarkProcessed(mail, s.MarkCategory);
            Converted++;
            log("초안을 띄움: " + subject);
            return true;
        }

        private void Save(string what, Action action)
        {
            try
            {
                action();
            }
            catch (Exception e)
            {
                log(what + " 실패: " + e.Message);
            }
        }

        /// <summary>새 메일 창을 띄운다 (보내지 않음). 기본 서명이 있으면 본문은 서명 위에 넣는다</summary>
        /// <param name="to">받는 사람 (null 이면 넣지 않음)</param>
        private dynamic ShowDraft(RequestModel model, AppSettings s, string subjectPrefix, List<string> to, List<string> cc)
        {
            var r = Converter.RenderEmail(model, s.Conversion, placeholders: true);
            bool withRecipients = to != null;
            dynamic draft = app.CreateItem(0);
            if (withRecipients)
            {
                foreach (var a in to) draft.Recipients.Add(a).Type = OlTo;
                foreach (var a in cc ?? new List<string>()) draft.Recipients.Add(a).Type = OlCc;
            }
            draft.Subject = subjectPrefix + r.Subject;
            draft.Display(false);
            draft.HTMLBody = InsertBody((string)draft.HTMLBody ?? "", r.Html);
            if (withRecipients)
            {
                try
                {
                    draft.Recipients.ResolveAll();
                }
                catch (Exception e)
                {
                    log("받는 사람 확인 실패: " + e.Message);
                }
            }
            try
            {
                draft.GetInspector.Activate();
            }
            catch (Exception)
            {
                // 창을 앞으로 가져오지 못해도 초안은 열려 있음
            }
            return draft;
        }

        public static string InsertBody(string current, string html)
        {
            int p = current.IndexOf("<body", StringComparison.OrdinalIgnoreCase);
            int q = p >= 0 ? current.IndexOf('>', p) : -1;
            return q >= 0 ? current.Substring(0, q + 1) + html + "<br>" + current.Substring(q + 1) : html + current;
        }

        private static string SenderAddress(dynamic mail)
        {
            string addr = "";
            try
            {
                dynamic sender = mail.Sender;
                if (sender != null)
                {
                    dynamic xu = sender.GetExchangeUser();
                    if (xu != null) addr = (string)xu.PrimarySmtpAddress ?? "";
                }
            }
            catch (Exception)
            {
                // Exchange 사용자가 아님
            }
            try
            {
                if (addr.Length == 0 && ((string)mail.SenderEmailAddress ?? "").Contains("@")) addr = (string)mail.SenderEmailAddress;
                if (addr.Length == 0) addr = (string)mail.SenderName ?? "";
            }
            catch (Exception)
            {
                // 보낸 사람 정보 없음
            }
            return addr;
        }

        private void MarkProcessed(dynamic mail, string category)
        {
            if (string.IsNullOrEmpty(category)) return;
            try
            {
                if (HasCategory(mail, category)) return;
                string cats = (string)mail.Categories ?? "";
                mail.Categories = cats.Length == 0 ? category : cats + ", " + category;
                mail.Save();
            }
            catch (Exception e)
            {
                log("분류 표시 실패: " + e.Message);
            }
        }

        // ---------------------------------------------------------------------
        // 직접 실행하는 기능
        // ---------------------------------------------------------------------
        /// <summary>Outlook 에서 선택한(또는 열어 둔) 메일 변환. 회신·이미 변환한 메일도 변환</summary>
        public int ConvertSelected()
        {
            if (busy) return 0;
            busy = true;
            try
            {
                if (!Connect())
                {
                    ui.Info("Outlook 이 실행 중이 아닙니다. Outlook 을 먼저 실행하세요.");
                    return 0;
                }
                var s = settings();
                var mails = new List<dynamic>();
                dynamic win = app.ActiveWindow();
                if (win != null && (int)win.Class == OlInspector)
                {
                    mails.Add(win.CurrentItem);
                }
                else if (win != null)
                {
                    dynamic sel = win.Selection;
                    int n = (int)sel.Count;
                    for (int i = 1; i <= n; i++) mails.Add(sel.Item(i));
                }
                int done = 0, candidates = 0;
                foreach (var mail in mails)
                {
                    if ((int)mail.Class != OlMail) continue;
                    candidates++;
                    if (Convert(mail, true, s)) done++;
                }
                if (candidates == 0) ui.Info("Outlook 에서 변환할 요청 메일을 선택하세요.");
                return done;
            }
            catch (Exception e)
            {
                Disconnect();
                log("선택한 메일 변환 실패: " + e.Message);
                ui.Info("변환하지 못했습니다.\n\n" + e.Message);
                return 0;
            }
            finally
            {
                busy = false;
            }
        }

        /// <summary>설치 확인: 예시 데이터(가상의 값)로 초안을 띄운다. 받는 사람은 넣지 않는다</summary>
        public bool SelfTest()
        {
            if (busy) return false;
            busy = true;
            try
            {
                if (!Connect())
                {
                    ui.Info("Outlook 이 실행 중이 아닙니다. Outlook 을 먼저 실행하세요.");
                    return false;
                }
                var s = settings();
                string text = string.Join("\n", new[]
                {
                    "Engineer\t홍길동",
                    "Hospital\t한빛대병원 Ingenia 3.0T CX",
                    "DN type (2H/4H/NDAM...)\tNDAM",
                    "DN location\t한빛대병원 7 동 1 층 MRI 실",
                    "DN 12NC - Qty\tFRU, DS HEAD 32 CH 3.0T - 453530335876  1 개",
                    "Order - Qty\tFRU, DS HEAD 32 CH 3.0T - 453530335876  1 개",
                });
                var model = Converter.CreateRequest(Converter.ParseEmail("", text, "MR / CM / 한빛대병원 / DN 1개 / Part Order 1개"), s.Conversion);
                model.Wo = "WO-10000001";
                model.CaseNo = "800000001";
                if (model.Phone.Length == 0) model.Phone = "010-0000-0000";
                ShowDraft(model, s, "[테스트] ", null, null);
                var r = Converter.RenderEmail(model, s.Conversion, placeholders: true);
                ui.Info("예시 데이터로 초안을 띄웠습니다. (보내지 말고 닫으세요)\n\n" +
                        "실제 메일의 받는 사람: " + string.Join("; ", r.To) + "\n" +
                        "실제 메일의 참조: " + string.Join("; ", r.Cc));
                return true;
            }
            catch (Exception e)
            {
                Disconnect();
                log("시험 실패: " + e.Message);
                ui.Info("초안을 띄우지 못했습니다.\n\n" + e.Message);
                return false;
            }
            finally
            {
                busy = false;
            }
        }

        private static void Release(object o)
        {
            try
            {
                if (o != null && Marshal.IsComObject(o)) Marshal.ReleaseComObject(o);
            }
            catch (Exception)
            {
                // 이미 해제됨
            }
        }
    }
}
