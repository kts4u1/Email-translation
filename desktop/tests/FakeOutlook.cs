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

        public FakeMail CreateItem(int type)
        {
            if (type != 0) throw new InvalidOperationException("CreateItem type " + type);
            var m = new FakeMail { Class = 43, IsDraft = true };
            Drafts.Add(m);
            return m;
        }

        public object ActiveWindow() => Window;
    }

    public sealed class FakeSession
    {
        public readonly FakeFolder Inbox = new FakeFolder();

        public FakeFolder GetDefaultFolder(int type)
        {
            if (type != 6) throw new InvalidOperationException("folder " + type);
            return Inbox;
        }
    }

    public sealed class FakeFolder
    {
        public readonly FakeItems Items = new FakeItems();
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

        public FakeMail GetNext()
        {
            GetNextCalls++;
            return pos < view.Count ? view[pos++] : null;
        }
    }

    public sealed class FakeMail
    {
        public int Class = 43;
        public string Subject = "", Body = "", HTMLBody = "", Categories = "", EntryID = "", SenderEmailAddress = "", SenderName = "";
        public DateTime ReceivedTime;
        public FakeAddressEntry Sender;
        public readonly FakeRecipients Recipients = new FakeRecipients();
        public readonly FakeInspector GetInspector = new FakeInspector();
        public bool IsDraft, Displayed;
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
        public readonly List<string> Logs = new List<string>();
        public readonly List<string> SavedPhones = new List<string>();
        public readonly List<string> SavedDefaults = new List<string>();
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

        public FakeItems Inbox => App.Session.Inbox.Items;

        public object GetApplication() => Running ? App : null;

        public AskAnswer Ask(AskRequest request)
        {
            Asked.Add(request);
            return Answers.Count > 0 ? Answers.Dequeue() : new AskAnswer();
        }

        public void Info(string message) => Infos.Add(message);

        /// <summary>받은 편지함에 메일이 들어옴 (기본: 지금 받음)</summary>
        public FakeMail Receive(string subject, string body, string html = "", double minutesAgo = 0, Action<FakeMail> edit = null)
        {
            var m = new FakeMail
            {
                Subject = subject,
                Body = body,
                HTMLBody = html,
                ReceivedTime = Now.AddMinutes(-minutesAgo),
                EntryID = "id" + (++seq),
                SenderName = "Hong, Gildong",
                Sender = new FakeAddressEntry { Smtp = "gildong.hong@example.com" },
            };
            edit?.Invoke(m);
            Inbox.All.Add(m);
            return m;
        }

        public void Tick(double minutes = 0.2)
        {
            Now = Now.AddMinutes(minutes);
            Watcher.Poll();
        }
    }
}
