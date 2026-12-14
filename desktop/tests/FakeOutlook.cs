using System;
using System.Collections.Generic;
using System.Linq;

namespace DnRequest.Tests
{
    // =========================================================================
    // 가짜 Outlook. MailWatcher 는 Outlook 객체를 dynamic 으로 다루므로
    // 같은 이름의 속성·메서드를 가진 객체로 바꿔 Linux 에서 실행할 수 있다.
    // 이름은 Outlook 개체 모델(MailItem, Items, Recipients ...)과 같게 맞춘다.
    // =========================================================================

    public sealed class FakeApp
    {
        public readonly FakeSession Session = new FakeSession();
        public readonly List<FakeMail> Drafts = new List<FakeMail>();
        public object Window;
        public Func<Exception> FailNext;
        /// <summary>초안이 아닌 열린 창 (예: 사용자가 연 원본 메일)</summary>
        public readonly List<object> OtherWindows = new List<object>();
        /// <summary>Inspector.CurrentItem 이 같은 개체가 아니라 같은 내용의 다른 개체를 돌려주는 경우</summary>
        public bool InspectorReturnsCopy;

        /// <summary>열린 메일 창: 띄운 뒤 보내거나 닫지 않은 초안 + 그 밖의 창</summary>
        public FakeInspectors Inspectors
        {
            get
            {
                var open = Drafts.Where(d => d.Displayed && !d.Closed)
                    .Select(d => InspectorReturnsCopy ? (object)new FakeMail { Class = d.Class, Subject = d.Subject, IsDraft = true } : d);
                return new FakeInspectors(open.Concat(OtherWindows).ToList());
            }
        }

        public FakeMail CreateItem(int type)
        {
            if (type != 0) throw new InvalidOperationException("CreateItem type " + type);
            var m = new FakeMail { Class = 43, IsDraft = true };
            Drafts.Add(m);
            return m;
        }

        public object ActiveWindow() => Window;
    }

    public sealed class FakeInspectors
    {
        private readonly List<object> items;
        public FakeInspectors(List<object> items) => this.items = items;
        public int Count => items.Count;
        public FakeInspectorWindow Item(int index) => new FakeInspectorWindow { CurrentItem = items[index - 1] }; // 1부터
    }

    public sealed class FakeSession
    {
        public readonly FakeFolder Inbox = new FakeFolder { EntryID = "inbox-1", FolderPath = @"\\me@example.com\받은 편지함" };
        private readonly FakeAccounts accounts = new FakeAccounts();
        /// <summary>계정 목록을 읽을 수 없는 경우</summary>
        public Exception AccountsFail;
        public FakeAccounts Accounts => AccountsFail != null ? throw AccountsFail : accounts;

        public FakeSession()
        {
            // 보통은 기본 데이터 파일의 계정이 첫 번째 (같은 받은 편지함을 다른 ID 표기로 돌려줌)
            accounts.List.Add(new FakeAccount { DisplayName = "me@example.com", DeliveryStore = new FakeStore { Inbox = Inbox, Alias = "INBOX-1" } });
        }

        public FakeFolder GetDefaultFolder(int type)
        {
            if (type != 6) throw new InvalidOperationException("folder " + type);
            return Inbox;
        }

        public bool CompareEntryIDs(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
    }

    public sealed class FakeAccounts
    {
        public readonly List<FakeAccount> List = new List<FakeAccount>();
        public int Count => List.Count;
        public FakeAccount Item(int index) => List[index - 1];
    }

    public sealed class FakeAccount
    {
        public string DisplayName;
        public FakeStore DeliveryStore;
    }

    public sealed class FakeStore
    {
        public FakeFolder Inbox;
        /// <summary>같은 폴더의 다른 ID 표기 (CompareEntryIDs 로만 같다고 나옴)</summary>
        public string Alias;
        public Exception Fail;

        public FakeFolder GetDefaultFolder(int type)
        {
            if (Fail != null) throw Fail;
            if (type != 6) throw new InvalidOperationException("folder " + type);
            return Alias == null ? Inbox : new FakeFolder(Inbox, Alias);
        }
    }

    public sealed class FakeFolder
    {
        private readonly FakeFolder same;
        private readonly FakeItems live;
        public string EntryID = "", FolderPath = "";
        /// <summary>
        /// Items 가 가져온 때의 목록만 보여 줌 (나중에 온 메일이 반영되지 않는 Items).
        /// 이런 경우에도 새 메일을 놓치지 않는지 확인한다
        /// </summary>
        public bool SnapshotItems;
        public int ItemsCalls;

        public FakeFolder() => live = new FakeItems();

        /// <summary>같은 폴더의 다른 ID 표기</summary>
        public FakeFolder(FakeFolder same, string entryId)
        {
            this.same = same;
            EntryID = entryId;
            FolderPath = same.FolderPath;
        }

        /// <summary>실제 폴더 내용 (테스트에서 메일을 넣는 곳)</summary>
        public FakeItems Live => same != null ? same.Live : live;

        public FakeItems Items
        {
            get
            {
                if (same != null) return same.Items;
                ItemsCalls++;
                return SnapshotItems ? live.Copy() : live;
            }
        }
    }

    public sealed class FakeItems
    {
        public readonly List<FakeMail> All = new List<FakeMail>();
        private List<FakeMail> view = new List<FakeMail>();
        private int pos;
        private bool sorted;
        public int GetNextCalls;
        public Exception Fail;

        public int Count
        {
            get
            {
                if (Fail != null) throw Fail;
                return All.Count;
            }
        }

        public void Sort(string property, bool descending)
        {
            if (property != "[ReceivedTime]" || !descending) throw new InvalidOperationException("sort " + property);
            sorted = true;
        }

        public FakeMail GetFirst()
        {
            if (Fail != null) throw Fail;
            if (!sorted) throw new InvalidOperationException("Sort 를 먼저 불러야 함");
            view = All.OrderByDescending(m => m.ReceivedTime).ToList();
            pos = 0;
            return GetNext();
        }

        public FakeItems Copy()
        {
            var c = new FakeItems { Fail = Fail };
            c.All.AddRange(All);
            return c;
        }

        public FakeMail GetNext()
        {
            GetNextCalls++;
            return pos < view.Count ? view[pos++] : null;
        }
    }

    public sealed class FakeMail
    {
        public int Class = 43;
        public string Subject = "", HTMLBody = "", Categories = "", EntryID = "", SenderEmailAddress = "", SenderName = "";
        private string body = "";
        /// <summary>본문을 읽을 때 이만큼 실패 (본문을 아직 받지 못한 메일 등)</summary>
        public int BodyFailures;

        public string Body
        {
            get
            {
                if (BodyFailures > 0)
                {
                    BodyFailures--;
                    throw new InvalidOperationException("본문을 아직 받지 못함");
                }
                return body;
            }
            set => body = value;
        }
        public DateTime ReceivedTime;
        public FakeAddressEntry Sender;
        public readonly FakeRecipients Recipients = new FakeRecipients();
        public readonly FakeInspector GetInspector = new FakeInspector();
        public bool IsDraft, Displayed;
        /// <summary>받은 메일·보낸 메일 = true, 보내지 않은 초안 = false</summary>
        public bool Sent;
        /// <summary>사용자가 초안 창을 보냈거나 닫음</summary>
        public bool Closed;
        public int Saved;

        public void Display(bool modal)
        {
            if (modal) throw new InvalidOperationException("모달로 띄우면 안 됨");
            if (HTMLBody.Length == 0) HTMLBody = FakeOutlook.Signature; // 실제 Outlook 처럼 창을 띄울 때 서명이 들어감
            Displayed = true;
        }

        public void Save() => Saved++;

        public List<string> To => Recipients.List.Where(r => r.Type == 1).Select(r => r.Name).ToList();
        public List<string> Cc => Recipients.List.Where(r => r.Type == 2).Select(r => r.Name).ToList();
    }

    public sealed class FakeAddressEntry
    {
        public string Smtp;
        public FakeExchangeUser GetExchangeUser() => Smtp == null ? null : new FakeExchangeUser { PrimarySmtpAddress = Smtp };
    }

    public sealed class FakeExchangeUser
    {
        public string PrimarySmtpAddress;
    }

    public sealed class FakeRecipients
    {
        public readonly List<FakeRecipient> List = new List<FakeRecipient>();
        public bool Resolved;

        public FakeRecipient Add(string name)
        {
            var r = new FakeRecipient { Name = name, Type = 1 };
            List.Add(r);
            return r;
        }

        public bool ResolveAll()
        {
            Resolved = true;
            return true;
        }

        public int Count => List.Count;
    }

    public sealed class FakeRecipient
    {
        public string Name;
        public int Type;
    }

    public sealed class FakeInspector
    {
        public int Activated;
        public void Activate() => Activated++;
    }

    public sealed class FakeExplorer
    {
        public int Class = 34;
        public FakeSelection Selection = new FakeSelection();
    }

    public sealed class FakeInspectorWindow
    {
        public int Class = 35;
        public object CurrentItem;
    }

    public sealed class FakeSelection
    {
        public readonly List<object> List = new List<object>();
        public int Count => List.Count;
        public object Item(int index) => List[index - 1]; // Outlook 컬렉션은 1부터
    }

    /// <summary>가짜 Outlook + 가짜 화면 + MailWatcher 한 벌</summary>
    public sealed class FakeOutlook : IOutlookConnector, IUserInterface, ISettingsStore
    {
        public const string Signature = "<html><head><style>p{margin:0}</style></head><body lang=KO link=\"#0563C1\"><div class=WordSection1><p class=MsoNormal>-- 서명 --</p></div></body></html>";

        public FakeApp App = new FakeApp();
        public bool Running = true;
        public DateTime Now = new DateTime(2026, 12, 14, 9, 0, 0);
        public readonly Queue<AskAnswer> Answers = new Queue<AskAnswer>();
        public readonly List<AskRequest> Asked = new List<AskRequest>();
        public readonly List<string> Infos = new List<string>();
        public readonly List<string> Confirms = new List<string>();
        /// <summary>예/아니요 창의 답 (없으면 아니요)</summary>
        public readonly Queue<bool> ConfirmAnswers = new Queue<bool>();
        public readonly List<string> Logs = new List<string>();
        public readonly List<string> SavedPhones = new List<string>();
        public readonly List<string> SavedDefaults = new List<string>();
        /// <summary>알림 (작업을 막지 않는 풍선 도움말)</summary>
        public readonly List<string> Notices = new List<string>();
        /// <summary>입력 창이 떠 있는 동안 일어나는 일 (예: 새 메일이 옴)</summary>
        public Action<AskRequest> DuringAsk;
        /// <summary>
        /// true: 확인할 때마다 그 전에 띄운 초안을 사용자가 이미 보냈다고 본다 (한 메일씩 끝내는 보통의 사용).
        /// false: 초안 창을 직접 닫을 때까지 열려 있음
        /// </summary>
        public bool UserSendsDrafts = true;
        public int Recorded;
        public AppSettings Settings;
        public readonly MailWatcher Watcher;
        private int seq;

        public FakeOutlook(AppSettings settings)
        {
            Settings = settings;
            Watcher = new MailWatcher(() => Settings, this, this, Logs.Add, () => Now, this);
        }

        // 설정 파일 대신 Settings 를 바로 고침 (실제 프로그램은 파일에 쓰고 다시 읽음)
        public void SavePhone(string name, string phone)
        {
            SavedPhones.Add(name + "=" + phone);
            Settings.Conversion.Engineers.Add(new Engineer { Name = name, Phone = phone });
        }

        public void RecordRecipients(IList<string> to, IList<string> cc)
        {
            Recorded++;
            AddressBook.Record(Settings.AddressBook, to, cc, Now.ToString("yyyy-MM-dd"));
        }

        public void SaveDefaultRecipients(string to, string cc)
        {
            SavedDefaults.Add(to + " / " + cc);
            Settings.Conversion.To = to;
            Settings.Conversion.Cc = cc;
        }

        public FakeItems Inbox => App.Session.Inbox.Live;

        public object GetApplication() => Running ? App : null;

        public AskAnswer Ask(AskRequest request)
        {
            Asked.Add(request);
            DuringAsk?.Invoke(request);
            return Answers.Count > 0 ? Answers.Dequeue() : new AskAnswer();
        }

        public void Info(string message) => Infos.Add(message);

        public void Notify(string message) => Notices.Add(message);

        public bool Confirm(string message)
        {
            Confirms.Add(message);
            return ConfirmAnswers.Count > 0 && ConfirmAnswers.Dequeue();
        }

        /// <summary>다른 계정의 받은 편지함 추가</summary>
        public FakeItems AddAccount(string name)
        {
            var inbox = new FakeFolder { EntryID = "inbox-" + name, FolderPath = @"\\" + name + @"\Inbox" };
            App.Session.Accounts.List.Add(new FakeAccount { DisplayName = name, DeliveryStore = new FakeStore { Inbox = inbox } });
            return inbox.Live;
        }

        /// <summary>받은 편지함에 메일이 들어옴 (기본: 지금 받음)</summary>
        public FakeMail Receive(string subject, string body, string html = "", double minutesAgo = 0, Action<FakeMail> edit = null, FakeItems into = null)
        {
            var m = new FakeMail
            {
                Subject = subject,
                Body = body,
                HTMLBody = html,
                ReceivedTime = Now.AddMinutes(-minutesAgo),
                EntryID = "id" + (++seq),
                SenderName = "Hong, Gildong",
                Sent = true,
                Sender = new FakeAddressEntry { Smtp = "gildong.hong@example.com" },
            };
            edit?.Invoke(m);
            (into ?? Inbox).All.Add(m);
            return m;
        }

        public void Tick(double minutes = 0.2)
        {
            Now = Now.AddMinutes(minutes);
            if (UserSendsDrafts) SendOpenDrafts();
            Watcher.Poll();
        }

        /// <summary>열려 있는 초안 창을 모두 보내거나 닫음</summary>
        public void SendOpenDrafts()
        {
            foreach (var d in App.Drafts) d.Closed = true;
        }
    }
}
