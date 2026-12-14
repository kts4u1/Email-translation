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
        /// <summary>이 메일 다음에 기다리는 요청 메일 수</summary>
        public int Waiting;
        /// <summary>입력 창이 떠 있는 동안 새 요청 메일을 확인해 기다리는 수를 돌려줌 (없으면 null)</summary>
        public Func<int> CheckWaiting;
    }

    /// <summary>입력 창의 답 (null = 건너뛰기)</summary>
    public sealed class AskAnswer
    {
        public string Wo = "", Phone = "";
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
        /// <summary>예 / 아니요</summary>
        bool Confirm(string message);
        /// <summary>잠깐 보이는 알림 (작업을 막지 않음)</summary>
        void Notify(string message);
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
    /// 요청 메일은 대기열에 받은 순서대로 넣고 하나씩 처리한다: 입력 창은 한 번에 하나, 그리고
    /// (WaitForDraft) 앞 메일의 초안 창을 보내거나 닫은 뒤에 다음 입력 창을 띄운다.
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

        /// <summary>확인하는 받은 편지함 하나 (계정마다)</summary>
        private sealed class Inbox
        {
            public dynamic Folder;
            public string Name = "";
            public int LastCount = -1;
            public string LastTopId;
        }

        /// <summary>요청 메일 형식이 아님 (기록하지 않고 넘어감)</summary>
        private const string NotRequest = "";
        private const int MaxAttempts = 3;

        private dynamic app;
        private List<Inbox> inboxes;
        private readonly HashSet<string> seen = new HashSet<string>();
        private readonly Dictionary<string, int> failures = new Dictionary<string, int>();
        private DateTime watchingSince;
        /// <summary>받은 편지함을 확인하는 중 (다시 들어오지 않게)</summary>
        private bool scanning;
        /// <summary>입력 창·초안을 띄우는 중 (한 번에 하나만)</summary>
        private bool handling;
        /// <summary>입력 창이 떠 있는 동안 Outlook 연결이 끊겼으면, 끝난 뒤에 다시 연결</summary>
        private bool reconnectAfter;
        private bool checkedEarlier;

        /// <summary>변환을 기다리는 요청 메일 (받은 순서)</summary>
        private sealed class Pending
        {
            public string Id = "", Subject = "";
            public dynamic Mail;
            public DateTime Received;
        }
        private readonly List<Pending> queue = new List<Pending>();
        /// <summary>마지막으로 띄운 초안 (이 창이 닫히면 다음 요청 메일)</summary>
        private dynamic openDraft;
        private string openDraftSubject = "";

        public WatchState State { get; private set; } = WatchState.NoOutlook;
        public bool Paused { get; private set; }
        public string LastError { get; private set; } = "";
        public int Converted { get; private set; }
        /// <summary>마지막으로 받은 편지함을 확인한 시각과 메일 수 (상태 표시용)</summary>
        public DateTime? LastChecked { get; private set; }
        public string LastSummary { get; private set; } = "";
        /// <summary>이 시각 이후에 받은 메일만 자동 변환 (켠 시각 / 다시 시작한 시각)</summary>
        public DateTime WatchingSince => watchingSince;
        /// <summary>변환을 기다리는 요청 메일 수</summary>
        public int Waiting => queue.Count;
        /// <summary>앞 메일의 초안 창이 열려 있어 다음 요청 메일을 기다리는 중</summary>
        public bool WaitingForDraft { get; private set; }
        /// <summary>입력 창·초안을 띄우는 중</summary>
        public bool Busy => handling || scanning;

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
            ForceRescan();
            State = WatchState.Running;
            log("자동 변환 다시 시작: " + watchingSince.ToString("HH:mm") + " 이후 받은 메일");
        }

        // ---------------------------------------------------------------------
        // 주기적 확인
        // ---------------------------------------------------------------------
        public WatchState Poll()
        {
            if (Paused) return State = WatchState.Paused;
            if (scanning || handling) return State;
            var s = settings();
            if (!Scan(s)) return State;
            ProcessQueue(s, false);
            return State;
        }

        /// <summary>
        /// 입력 창이 떠 있는 동안에도 부를 수 있다: 새 요청 메일을 대기열에 넣기만 하고 기다리는 수를 돌려준다
        /// </summary>
        public int CheckWaiting()
        {
            if (!Paused && !scanning) Scan(settings());
            return queue.Count;
        }

        /// <summary>앞 메일의 초안 창이 열려 있어도 다음 요청 메일을 지금 띄운다 (아이콘 메뉴)</summary>
        public bool OpenNextNow()
        {
            if (scanning || handling || queue.Count == 0) return false;
            if (!Connect()) return false;
            ProcessQueue(settings(), true);
            return true;
        }

        /// <summary>받은 편지함을 확인해 새 요청 메일을 대기열에 넣는다</summary>
        private bool Scan(AppSettings s)
        {
            scanning = true;
            try
            {
                if (!Connect())
                {
                    State = WatchState.NoOutlook;
                    return false;
                }
                if (!checkedEarlier && !handling)
                {
                    checkedEarlier = true;
                    if (s.AskEarlierMails) OfferEarlierMails(s);
                }

                var fresh = new List<KeyValuePair<string, dynamic>>();
                var summary = new List<string>();
                foreach (var box in inboxes)
                {
                    // 확인할 때마다 Items 를 새로 가져온다. 처음 가져온 Items 를 계속 쓰면
                    // 나중에 온 메일이 개수·순서에 반영되지 않는 경우가 있어 새 메일을 놓친다.
                    dynamic items = SortedItems(box.Folder);
                    try
                    {
                        int count = (int)items.Count;
                        summary.Add(box.Name + " " + count + "개");
                        string top = TopId(items);
                        if (count == box.LastCount && top == box.LastTopId) continue;
                        if (box.LastCount >= 0 && count > box.LastCount)
                            log("새 메일 " + (count - box.LastCount) + "개: " + box.Name + " (" + count + "개)");
                        foreach (var entry in Recent(items, Since(s)))
                        {
                            if (seen.Add(entry.Key)) fresh.Add(entry);
                        }
                        box.LastCount = count;
                        box.LastTopId = top;
                    }
                    finally
                    {
                        Release(items);
                    }
                }
                var added = new List<Pending>();
                foreach (var entry in fresh)
                {
                    var p = Check(entry.Key, entry.Value, s);
                    if (p != null) added.Add(p);
                }
                Enqueue(added);
                LastChecked = now();
                LastSummary = string.Join(", ", summary);
                LastError = "";
                State = WatchState.Running;
                return true;
            }
            catch (Exception e)
            {
                // Outlook 이 꺼졌거나 바쁨: 다음 확인 때 다시 연결.
                // 입력 창이 떠 있는 동안에는 지금 쓰는 연결을 끊지 않고, 끝난 뒤에 끊는다
                if (handling) reconnectAfter = true;
                else Disconnect();
                if (LastError != e.Message) log("Outlook 확인 실패: " + e.Message);
                LastError = e.Message;
                State = WatchState.Error;
                return false;
            }
            finally
            {
                scanning = false;
            }
        }

        /// <summary>
        /// 새로 보인 메일 하나: 자동 변환할 요청 메일이면 대기열 항목을 돌려준다.
        /// 요청 메일 같은데 건너뛰면 이유를 기록하고, 아직 읽지 못한 메일은 다음 확인 때 다시 본다
        /// </summary>
        private Pending Check(string id, dynamic mail, AppSettings s)
        {
            string subject = "";
            string reason;
            DateTime received;
            try
            {
                subject = (string)mail.Subject ?? "";
                reason = SkipReason(mail, s, true);
                received = (DateTime)mail.ReceivedTime;
            }
            catch (Exception e)
            {
                // 본문을 아직 받지 못했거나 Outlook 이 잠시 거절: 다음 확인 때 다시
                failures.TryGetValue(id, out int n);
                failures[id] = ++n;
                if (n < MaxAttempts)
                {
                    seen.Remove(id);
                    ForceRescan();
                    log("메일 확인 실패, 다시 시도 (" + n + "): " + subject + " - " + e.Message);
                }
                else
                {
                    log("메일 확인 실패, 건너뜀: " + subject + " - " + e.Message);
                }
                return null;
            }
            if (reason == null) return new Pending { Id = id, Mail = mail, Subject = subject, Received = received };
            if (reason != NotRequest) log("건너뜀 (" + reason + "): " + subject);
            return null;
        }

        /// <summary>받은 순서대로 대기열 끝에 넣는다. 앞 메일을 처리하는 중이면 알림</summary>
        private void Enqueue(List<Pending> added)
        {
            if (added.Count == 0) return;
            bool behind = handling || queue.Count > 0 || openDraft != null;
            foreach (var p in added.OrderBy(x => x.Received))
            {
                if (queue.Any(q => q.Id == p.Id)) continue;
                queue.Add(p);
                log("요청 메일 받음" + (behind || queue.Count > 1 ? " (대기 " + queue.Count + "번째)" : "") + ": " + p.Subject);
            }
            if (behind)
            {
                ui.Notify("새 요청 메일 " + added.Count + "개를 받았습니다. (기다리는 메일 " + queue.Count + "개)\n"
                    + "지금 메일의 초안을 보내거나 닫으면 받은 순서대로 이어서 뜹니다.");
            }
        }

        /// <summary>
        /// 대기열의 요청 메일을 받은 순서대로 하나씩 변환한다.
        /// WaitForDraft 이면 앞 메일의 초안 창이 열려 있는 동안 기다린다 (force: 기다리지 않음)
        /// </summary>
        private void ProcessQueue(AppSettings s, bool force)
        {
            if (handling) return;
            while (queue.Count > 0)
            {
                if (!force && s.WaitForDraft && DraftOpen())
                {
                    if (!WaitingForDraft) log("초안 창이 열려 있어 다음 요청 메일은 기다림 (대기 " + queue.Count + "개)");
                    WaitingForDraft = true;
                    return;
                }
                force = false;
                WaitingForDraft = false;
                var p = queue[0];
                queue.RemoveAt(0);
                handling = true;
                try
                {
                    Handle(p, s);
                }
                finally
                {
                    handling = false;
                }
                if (reconnectAfter)
                {
                    reconnectAfter = false;
                    Disconnect();
                    return;
                }
            }
            WaitingForDraft = false;
        }

        /// <summary>대기열에서 꺼낸 요청 메일 하나 변환 (기다리는 동안 직접 변환했으면 건너뜀)</summary>
        private void Handle(Pending p, AppSettings s)
        {
            try
            {
                string reason = SkipReason(p.Mail, s, false);
                if (reason != null)
                {
                    if (reason != NotRequest) log("건너뜀 (" + reason + "): " + p.Subject);
                    return;
                }
            }
            catch (Exception e)
            {
                log("메일을 열지 못해 건너뜀 (지웠거나 옮김): " + p.Subject + " - " + e.Message);
                return;
            }
            try
            {
                Convert(p.Mail, false, s);
            }
            catch (Exception e)
            {
                log("메일 처리 중 오류: " + e.Message);
            }
        }

        /// <summary>마지막으로 띄운 초안 창이 아직 열려 있는지 (보냈거나 닫았으면 false)</summary>
        private bool DraftOpen()
        {
            if (openDraft == null || app == null) return false;
            bool open = false;
            try
            {
                dynamic inspectors = app.Inspectors;
                int n = (int)inspectors.Count;
                for (int i = 1; i <= n && !open; i++)
                {
                    dynamic item = inspectors.Item(i).CurrentItem;
                    if (item == null) continue;
                    if (ReferenceEquals((object)item, (object)openDraft)) open = true;
                    // 같은 개체로 돌려주지 않는 경우: 보내지 않은 메일이고 제목이 같으면 그 초안으로 본다
                    else if ((int)item.Class == OlMail && !(bool)item.Sent && ((string)item.Subject ?? "") == openDraftSubject) open = true;
                }
            }
            catch (Exception)
            {
                open = false;
            }
            if (!open)
            {
                openDraft = null;
                openDraftSubject = "";
            }
            return open;
        }

        /// <summary>켜기 전에 받은 요청 메일(MaxAgeHours 안, 아직 변환하지 않음)이 있으면 지금 변환할지 묻는다</summary>
        private void OfferEarlierMails(AppSettings s)
        {
            DateTime until = Since(s);
            var earlier = new List<KeyValuePair<string, dynamic>>();
            foreach (var box in inboxes)
            {
                dynamic items = SortedItems(box.Folder);
                try
                {
                    foreach (var entry in Recent(items, now().AddHours(-s.MaxAgeHours)))
                    {
                        try
                        {
                            if ((DateTime)entry.Value.ReceivedTime >= until) continue; // 켠 뒤에 받은 메일은 평소대로
                            if (SkipReason(entry.Value, s, false) == null) earlier.Add(entry);
                        }
                        catch (Exception)
                        {
                            // 읽지 못한 항목은 묻지 않음
                        }
                    }
                }
                finally
                {
                    Release(items);
                }
            }
            if (earlier.Count == 0) return;
            earlier = earlier.OrderBy(e => (DateTime)e.Value.ReceivedTime).ToList();
            log("켜기 전에 받은 요청 메일 " + earlier.Count + "개");
            var lines = earlier.Take(5).Select(e => "· " + ((DateTime)e.Value.ReceivedTime).ToString("MM-dd HH:mm") + "  " + (string)e.Value.Subject).ToList();
            if (earlier.Count > 5) lines.Add("· 외 " + (earlier.Count - 5) + "개");
            bool yes = ui.Confirm("프로그램을 켜기 전에 받은 요청 메일이 " + earlier.Count + "개 있습니다.\n\n"
                + string.Join("\n", lines)
                + "\n\n지금 변환할까요?\n(아니요: 그대로 둡니다. 나중에 메일을 선택하고 아이콘 메뉴의 [선택한 메일 변환])");
            if (!yes)
            {
                log("켜기 전에 받은 요청 메일은 변환하지 않음");
                return;
            }
            // 받은 순서대로 대기열에 넣는다 (켠 뒤에 받은 메일보다 앞)
            var list = new List<Pending>();
            foreach (var entry in earlier)
            {
                seen.Add(entry.Key);
                try
                {
                    list.Add(new Pending { Id = entry.Key, Mail = entry.Value, Subject = (string)entry.Value.Subject ?? "", Received = (DateTime)entry.Value.ReceivedTime });
                }
                catch (Exception e)
                {
                    log("메일을 읽지 못함: " + e.Message);
                }
            }
            queue.InsertRange(0, list.Where(p => !queue.Any(q => q.Id == p.Id)));
            log("켜기 전에 받은 요청 메일 " + list.Count + "개를 받은 순서대로 변환");
        }

        private bool Connect()
        {
            if (app != null && inboxes != null) return true;
            object a = connector.GetApplication();
            if (a == null)
            {
                Disconnect();
                return false;
            }
            app = a;
            inboxes = OpenInboxes();
            log("Outlook 연결됨 - 확인하는 받은 편지함: " + string.Join(", ", inboxes.Select(b => b.Name + " (" + b.LastCount + "개)")));
            foreach (var box in inboxes) box.LastCount = -1;
            return true;
        }

        /// <summary>
        /// 모든 계정의 받은 편지함 (요청 메일이 기본 데이터 파일이 아닌 계정으로 와도 보이게).
        /// 계정 목록을 읽지 못하면 기본 받은 편지함만.
        /// </summary>
        private List<Inbox> OpenInboxes()
        {
            var list = new List<Inbox>();
            var ids = new List<string>();
            dynamic session = app.Session;
            bool Same(string a, string b)
            {
                if (a == b) return true;
                try
                {
                    return (bool)session.CompareEntryIDs(a, b); // 같은 폴더도 ID 표기가 다를 수 있음
                }
                catch (Exception)
                {
                    return false;
                }
            }
            void Add(dynamic folder)
            {
                string id = (string)folder.EntryID;
                if (ids.Any(x => Same(x, id))) return;
                ids.Add(id);
                int count;
                dynamic items = SortedItems(folder);
                try
                {
                    count = (int)items.Count;
                }
                finally
                {
                    Release(items);
                }
                string path = "";
                try
                {
                    path = ((string)folder.FolderPath ?? "").TrimStart('\\');
                }
                catch (Exception)
                {
                    // 이름은 기록에만 씀
                }
                list.Add(new Inbox { Folder = folder, Name = path.Length > 0 ? path : "받은 편지함", LastCount = count });
            }

            // 열지 못한 받은 편지함은 하나라도 열렸을 때만 기록 (하나도 못 열면 Outlook 오류로 한 번만 기록)
            var problems = new List<string>();
            Exception firstError = null;
            try
            {
                Add(session.GetDefaultFolder(OlFolderInbox));
            }
            catch (Exception e)
            {
                firstError = e;
                problems.Add("기본 받은 편지함을 열지 못함: " + e.Message);
            }
            try
            {
                dynamic accounts = session.Accounts;
                int n = (int)accounts.Count;
                for (int i = 1; i <= n; i++)
                {
                    string name = "";
                    try
                    {
                        dynamic account = accounts.Item(i);
                        name = (string)account.DisplayName ?? "";
                        Add(account.DeliveryStore.GetDefaultFolder(OlFolderInbox));
                    }
                    catch (Exception e)
                    {
                        firstError = firstError ?? e;
                        problems.Add("계정의 받은 편지함을 열지 못함 (" + name + "): " + e.Message);
                    }
                }
            }
            catch (Exception e)
            {
                problems.Add("계정 목록을 읽지 못해 기본 받은 편지함만 확인: " + e.Message);
            }
            if (list.Count == 0) throw firstError ?? new InvalidOperationException("받은 편지함을 찾지 못했습니다");
            foreach (string p in problems) log(p);
            return list;
        }

        private void Disconnect()
        {
            if (inboxes != null)
            {
                foreach (var box in inboxes) Release(box.Folder);
            }
            inboxes = null;
            app = null;
        }

        /// <summary>다음 확인 때 받은 편지함을 다시 훑게 함</summary>
        private void ForceRescan()
        {
            if (inboxes == null) return;
            foreach (var box in inboxes)
            {
                box.LastCount = -1;
                box.LastTopId = null;
            }
        }

        /// <summary>받은 편지함의 항목, 최근에 받은 것부터</summary>
        private static dynamic SortedItems(dynamic folder)
        {
            dynamic items = folder.Items;
            items.Sort("[ReceivedTime]", true);
            return items;
        }

        private static string TopId(dynamic items)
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
        private static List<KeyValuePair<string, dynamic>> Recent(dynamic items, DateTime since)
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
        public bool IsRequestMail(dynamic mail, AppSettings s) => SkipReason(mail, s, true) == null;

        /// <summary>
        /// null: 자동 변환할 요청 메일. NotRequest(""): 요청 메일 형식이 아님.
        /// 그 밖: 요청 메일 제목인데 건너뛰는 이유 (기록에 남김)
        /// </summary>
        private string SkipReason(dynamic mail, AppSettings s, bool checkTime)
        {
            if ((int)mail.Class != OlMail) return NotRequest;
            string subject = (string)mail.Subject ?? "";
            bool reply = JsRegex.Test(@"^\s*(re|fw|fwd|회신|전달)\s*[:：]", subject, "i");
            if (Converter.ParseSubject(subject) == null) return NotRequest;
            if (s.SkipReplies && reply) return "회신·전달 메일";
            if (!JsRegex.Test(@"12\s*NC|order\s*[-–—~]?\s*q'?ty", (string)mail.Body ?? "", "i")) return "본문에 DN 12NC / Order - Qty 칸이 없음";
            if (HasCategory(mail, s.MarkCategory)) return "이미 변환한 메일 (분류: " + s.MarkCategory + ")";
            if (!checkTime) return null;
            DateTime received = (DateTime)mail.ReceivedTime;
            if ((now() - received).TotalHours > s.MaxAgeHours) return "받은 지 " + s.MaxAgeHours + "시간이 지난 메일";
            if (received < Since(s)) return "켜기 전에 받은 메일 (" + received.ToString("MM-dd HH:mm") + ", 켠 시각 " + watchingSince.ToString("HH:mm") + ")";
            return null;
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
            model.SenderEmail = SenderAddress(mail);
            if (model.EngineerEmail.Length == 0) model.EngineerEmail = model.SenderEmail;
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
                    Waiting = queue.Count,
                    CheckWaiting = manual ? (Func<int>)null : CheckWaiting,
                });
                if (answer == null)
                {
                    log("건너뜀 (입력 창에서 취소): " + subject);
                    return false;
                }
                model.Wo = answer.Wo ?? "";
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
                    string toTpl = AddressBook.ToTemplate(to, model.EngineerEmail, s.Conversion.To, model.SenderEmail);
                    string ccTpl = AddressBook.ToTemplate(cc, model.EngineerEmail, s.Conversion.Cc, model.SenderEmail);
                    Save("기본 받는 사람 저장", () => store?.SaveDefaultRecipients(toTpl, ccTpl));
                    log("기본 받는 사람·참조 저장: " + toTpl + " / " + ccTpl);
                }
            }

            openDraft = ShowDraft(model, s, "", to, cc);
            try
            {
                openDraftSubject = (string)openDraft.Subject ?? "";
            }
            catch (Exception)
            {
                openDraftSubject = "";
            }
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
                foreach (var a in to) draft.Recipients.Add(Converter.RecipientAddress(a)).Type = OlTo;
                foreach (var a in cc ?? new List<string>()) draft.Recipients.Add(Converter.RecipientAddress(a)).Type = OlCc;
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
            if (handling || scanning) return 0;
            handling = true;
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
                handling = false;
            }
        }

        /// <summary>설치 확인: 예시 데이터(가상의 값)로 초안을 띄운다. 받는 사람은 넣지 않는다</summary>
        public bool SelfTest()
        {
            if (handling || scanning) return false;
            handling = true;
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
                handling = false;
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
