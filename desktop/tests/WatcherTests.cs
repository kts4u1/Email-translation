using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace DnRequest.Tests
{
    /// <summary>가짜 Outlook 으로 MailWatcher 와 설정 파일 동작 확인 (이름·번호는 모두 가상의 값)</summary>
    internal static class WatcherTests
    {
        private static int passed, failed, failedCases;
        private static string current = "";

        private static void Check(bool ok, string what)
        {
            if (ok) return;
            failed++;
            Console.WriteLine("  실패: [" + current + "] " + what);
        }

        private static void Eq<T>(T expected, T actual, string what)
        {
            Check(EqualityComparer<T>.Default.Equals(expected, actual), what + "\n    기대: " + expected + "\n    실제: " + actual);
        }

        private static void Seq(IEnumerable<string> expected, IEnumerable<string> actual, string what)
        {
            Check(expected.SequenceEqual(actual), what + "\n    기대: " + string.Join(" | ", expected) + "\n    실제: " + string.Join(" | ", actual));
        }

        private static void Case(string name, Action body)
        {
            current = name;
            int before = failed;
            try
            {
                body();
            }
            catch (Exception e)
            {
                failed++;
                Console.WriteLine("  예외: [" + name + "] " + e);
            }
            if (failed == before)
            {
                passed++;
                Console.WriteLine("ok - " + name);
            }
            else
            {
                failedCases++;
                Console.WriteLine("not ok - " + name);
            }
        }

        // ---------------------------------------------------------------------
        // 예시 메일 (가상의 값)
        // ---------------------------------------------------------------------
        private const string Subject = "MR / CM / 한빛대병원 / DN 1개 / Part Order 1개";

        private static readonly string[][] Rows =
        {
            new[] { "Engineer", "홍길동" },
            new[] { "Hospital", "한빛대병원 Ingenia 3.0T CX" },
            new[] { "Customer contact", "010-9999-8888" },
            new[] { "DN type (2H/4H/NDAM...)", "NDAM" },
            new[] { "DN location", "한빛대병원 7 동 1 층 MRI 실" },
            new[] { "DN 12NC – Qty", "FRU, DS HEAD 32 CH 3.0T - 453530335876  1 개" },
            new[] { "Order – Qty", "FRU, DS HEAD 32 CH 3.0T - 453530335876  1 개" },
        };

        private static string Text(string[][] rows) => string.Join("\r\n", rows.Select(r => r[0] + "\t" + r[1]));

        private static string Html(string[][] rows)
        {
            var sb = new StringBuilder("<html><body><table border=1>");
            foreach (var r in rows) sb.Append("<tr><td><b>").Append(Converter.EscapeHtml(r[0])).Append("</b></td><td>").Append(Converter.EscapeHtml(r[1])).Append("</td></tr>");
            return sb.Append("</table><p>감사합니다.</p></body></html>").ToString();
        }

        private static string[][] WithEngineer(string name) => Rows.Select(r => r[0] == "Engineer" ? new[] { r[0], name } : r).ToArray();

        private static AppSettings Settings(Action<AppSettings> edit = null)
        {
            var s = AppSettings.Parse(AppSettings.DefaultText + "\r\n[Mail]\r\nTo = ups-team@example.com; Lastname, Firstname\r\nCc = {engineerEmail}; scm-dl@example.com\r\n[Engineers]\r\n홍길동 = 01000000000 | Hong, Gildong\r\n");
            edit?.Invoke(s);
            return s;
        }

        private static FakeMail Request(FakeOutlook o, string subject = Subject, double minutesAgo = 0, string[][] rows = null, Action<FakeMail> edit = null)
        {
            rows = rows ?? Rows;
            return o.Receive(subject, Text(rows), Html(rows), minutesAgo, edit);
        }

        private static FakeOutlook Started(AppSettings s = null)
        {
            var o = new FakeOutlook(s ?? Settings());
            o.Tick();
            return o;
        }

        public static int Run()
        {
            Case("켜기 전에 받은 메일은 건너뛰고, 켠 뒤에 받은 요청 메일만 초안으로 띄움", () =>
            {
                var o = new FakeOutlook(Settings());
                var before = Request(o, minutesAgo: 30);
                o.Tick();
                Eq(WatchState.Running, o.Watcher.State, "상태");
                Eq(1, o.Confirms.Count, "켜기 전에 받은 요청 메일은 변환할지 물어봄");
                Eq(0, o.App.Drafts.Count, "아니요 → 켜기 전 메일은 변환하지 않음");
                Eq("", before.Categories, "켜기 전 메일은 표시하지 않음");

                o.Answers.Enqueue(new AskAnswer { Wo = "WO-12345678" });
                var mail = Request(o);
                o.Tick();
                Eq(1, o.App.Drafts.Count, "초안 수");
                var d = o.App.Drafts[0];
                Seq(new[] { "ups-team@example.com", "Lastname, Firstname" }, d.To, "받는 사람");
                Seq(new[] { "Hong, Gildong", "scm-dl@example.com" }, d.Cc, "참조 ({engineerEmail} = 엔지니어 목록의 메일)");
                Eq(Subject, d.Subject, "제목 = 받은 메일 제목");
                Check(d.HTMLBody.Contains(">WO-12345678<o:p>") && !d.HTMLBody.Contains(">MR <o:p>") && !d.HTMLBody.Contains(">MR<o:p></o:p></span></p><table"), "표의 Work order, MR 번호 줄 없음");
                Check(d.Displayed && d.Recipients.Resolved && d.GetInspector.Activated == 1, "창을 띄우고 받는 사람 확인, 앞으로 가져옴");
                Eq(0, d.Saved, "초안은 저장하거나 보내지 않음");
                Check(d.HTMLBody.Contains("<table") && d.HTMLBody.Contains("453530335876") && d.HTMLBody.Contains("명일 NDAM")
                      && d.HTMLBody.Contains("한빛대병원 7동 1층 MRI실 (입고시 요청)") && d.HTMLBody.Contains("010-0000-0000"), "본문 표\n" + d.HTMLBody);
                Check(d.HTMLBody.IndexOf("<table", StringComparison.Ordinal) < d.HTMLBody.IndexOf("-- 서명 --", StringComparison.Ordinal), "본문은 서명 위");
                Check(d.HTMLBody.Contains("<style>p{margin:0}</style>"), "서명 메일의 서식 유지");
                Check(!d.HTMLBody.Contains("____"), "다 입력하면 빈칸 없음");
                Eq("DN 변환", mail.Categories, "원본 메일 분류");
                Eq(1, mail.Saved, "원본 메일 저장");
                Eq(1, o.Asked.Count, "입력 창");
                var a = o.Asked[0];
                Eq("한빛대병원", a.Hospital, "입력 창: 병원 (제목의 병원 이름)");
                Eq("홍길동", a.Engineer, "입력 창: 엔지니어");
                Eq("DN 1건 / Order 1건", a.Parts, "입력 창: 부품");
                Check(!a.AskPhone && !a.Manual, "목록에 있는 엔지니어는 휴대폰을 묻지 않음");
                Eq(1, o.Watcher.Converted, "변환 수");

                int calls = o.Inbox.GetNextCalls;
                o.Tick();
                o.Tick();
                Eq(1, o.App.Drafts.Count, "같은 메일을 두 번 변환하지 않음");
                Check(o.Inbox.GetNextCalls - calls <= 4, "받은 편지함이 그대로면 다시 훑지 않음 (" + (o.Inbox.GetNextCalls - calls) + ")");
            });

            Case("켤 때 켜기 전에 받은 요청 메일을 보여 주고, 예 → 오래된 것부터 변환 (다시 묻지 않음)", () =>
            {
                var o = new FakeOutlook(Settings());
                var first = Request(o, minutesAgo: 120);
                var second = Request(o, "MR / CM / 두리병원 / DN 1개", minutesAgo: 30);
                Request(o, "RE: " + Subject, minutesAgo: 20);            // 회신
                Request(o, minutesAgo: 10, edit: m => m.Categories = "DN 변환"); // 이미 변환
                Request(o, minutesAgo: 60 * 30);                         // 24시간 지남
                o.Receive("점심 메뉴", "오늘 점심은?", minutesAgo: 5);
                o.ConfirmAnswers.Enqueue(true);
                o.Tick();
                Eq(1, o.Confirms.Count, "한 번 물어봄");
                var msg = o.Confirms[0];
                Check(msg.Contains("2개") && msg.Contains(Subject) && msg.Contains("두리병원") && msg.Contains("12-14 07:00"), "안내\n" + msg);
                Eq(1, o.App.Drafts.Count, "첫 메일의 초안 (다음 메일은 이 초안을 보낸 뒤)");
                Eq(1, o.Watcher.Waiting, "기다리는 메일");
                o.Tick();
                Eq(2, o.App.Drafts.Count, "두 메일 변환");
                Eq("한빛대병원", o.Asked[0].Hospital, "오래된 것부터");
                Eq("두리병원", o.Asked[1].Hospital, "그다음");
                Check(first.Categories == "DN 변환" && second.Categories == "DN 변환", "변환 표시");

                o.Tick(1);
                o.Tick(1);
                Eq(1, o.Confirms.Count, "다시 묻지 않음");
                Eq(2, o.App.Drafts.Count, "다시 변환하지 않음");
                Request(o);
                o.Tick();
                Eq(3, o.App.Drafts.Count, "켠 뒤 받은 메일은 평소대로");
            });

            Case("받은 편지함 Items 가 나중에 온 메일을 반영하지 않아도, 확인할 때마다 새로 가져와 놓치지 않음", () =>
            {
                var o = new FakeOutlook(Settings());
                o.App.Session.Inbox.SnapshotItems = true;
                for (int i = 0; i < 3; i++) o.Receive("다른 메일 " + i, "", minutesAgo: 60 + i);
                o.Tick();
                o.Tick();
                Eq(0, o.App.Drafts.Count, "아직 없음");
                o.Answers.Enqueue(new AskAnswer());
                Request(o);
                o.Tick();
                Eq(1, o.App.Drafts.Count, "켠 뒤 받은 요청 메일 변환");
                Check(o.Logs.Contains(@"새 메일 1개: me@example.com\받은 편지함 (4개)"), "새 메일 기록\n" + string.Join("\n", o.Logs));
                Check(o.App.Session.Inbox.ItemsCalls >= 3, "확인할 때마다 Items 를 새로 가져옴");
                Eq(@"me@example.com\받은 편지함 4개", o.Watcher.LastSummary, "상태 표시용 요약");
                Eq(o.Now, o.Watcher.LastChecked, "마지막 확인 시각");
            });

            Case("AskEarlierMails = false 이면 켜기 전 메일은 묻지 않음", () =>
            {
                var o = new FakeOutlook(Settings(s => s.AskEarlierMails = false));
                Request(o, minutesAgo: 30);
                o.Tick();
                Eq(0, o.Confirms.Count, "묻지 않음");
                Eq(0, o.App.Drafts.Count, "초안 없음");
                var parsed = AppSettings.Parse(AppSettings.DefaultText.Replace("AskEarlierMails = true", "AskEarlierMails = false"));
                Check(!parsed.AskEarlierMails && AppSettings.Parse(AppSettings.DefaultText).AskEarlierMails, "설정 파일에서 읽음");
            });

            Case("모든 계정의 받은 편지함 확인 (같은 받은 편지함은 한 번만), 확인하는 곳을 기록", () =>
            {
                var o = new FakeOutlook(Settings());
                var other = o.AddAccount("other@example.com");
                o.Tick();
                var line = o.Logs.Single(l => l.StartsWith("Outlook 연결됨"));
                Eq(@"Outlook 연결됨 - 확인하는 받은 편지함: me@example.com\받은 편지함 (0개), other@example.com\Inbox (0개)", line, "기록");
                o.Answers.Enqueue(new AskAnswer());
                o.Receive(Subject, Text(Rows), Html(Rows), into: other);
                o.Tick();
                Eq(1, o.App.Drafts.Count, "다른 계정으로 온 요청 메일도 변환");
                Request(o);
                o.Tick();
                Eq(2, o.App.Drafts.Count, "기본 받은 편지함도 그대로");
                Eq(2, o.Asked.Count, "같은 메일을 두 번 묻지 않음");
            });

            Case("계정 목록을 읽지 못해도 기본 받은 편지함은 확인", () =>
            {
                var o = new FakeOutlook(Settings());
                o.App.Session.AccountsFail = new InvalidOperationException("계정 없음");
                o.Tick();
                Check(o.Logs.Any(l => l.StartsWith("계정 목록을 읽지 못해 기본 받은 편지함만 확인")), "기록");
                Request(o);
                o.Tick();
                Eq(1, o.App.Drafts.Count, "초안 수");
            });

            Case("요청 메일 제목인데 건너뛰면 이유를 기록, 다른 메일은 기록하지 않음", () =>
            {
                var o = Started();
                Request(o, "RE: " + Subject);
                o.Receive(Subject, "부품 칸 없이 제목만 같은 메일");
                Request(o, edit: m => m.Categories = "DN 변환");
                o.Receive("점심 메뉴", "오늘 점심은?");
                o.Tick();
                Check(o.Logs.Contains("건너뜀 (회신·전달 메일): RE: " + Subject), "회신\n" + string.Join("\n", o.Logs));
                Check(o.Logs.Contains("건너뜀 (본문에 DN 12NC / Order - Qty 칸이 없음): " + Subject), "본문");
                Check(o.Logs.Contains("건너뜀 (이미 변환한 메일 (분류: DN 변환)): " + Subject), "분류");
                Check(!o.Logs.Any(l => l.Contains("점심")), "요청 메일이 아니면 기록하지 않음");
                Request(o);
                o.Tick();
                Check(o.Logs.Contains("요청 메일 받음: " + Subject), "변환하는 메일 기록");
            });

            Case("본문을 읽지 못한 메일은 다음 확인 때 다시 (3번까지)", () =>
            {
                var o = Started();
                var late = Request(o, edit: m => m.BodyFailures = 1);
                o.Tick();
                Eq(0, o.App.Drafts.Count, "첫 번째: 실패");
                Check(o.Logs.Any(l => l.StartsWith("메일 확인 실패, 다시 시도 (1)")), "기록");
                o.Tick();
                Eq(1, o.App.Drafts.Count, "다음 확인 때 변환");
                Eq("DN 변환", late.Categories, "표시");

                Request(o, edit: m => m.BodyFailures = 99);
                for (int i = 0; i < 6; i++) o.Tick();
                Eq(1, o.App.Drafts.Count, "계속 실패하면 건너뜀");
                Eq(2, o.Logs.Count(l => l.StartsWith("메일 확인 실패, 다시 시도")) - 1, "두 번 더 시도");
                Eq(1, o.Logs.Count(l => l.StartsWith("메일 확인 실패, 건너뜀")), "세 번째에 포기");
            });

            Case("요청 메일이 아니거나 이미 처리한 메일은 건너뜀", () =>
            {
                var o = Started();
                Request(o, "RE: " + Subject);
                Request(o, "FW: " + Subject);
                Request(o, "회신: " + Subject);
                o.Receive("점심 메뉴", "오늘 점심은?");
                o.Receive(Subject, "부품 없이 제목만 같은 메일");
                Request(o, edit: m => m.Categories = "중요, DN 변환");
                Request(o, edit: m => m.Class = 53); // 모임 요청 등 메일이 아닌 항목
                Request(o, edit: m => m.ReceivedTime = o.Now.AddHours(-30)); // 늦게 동기화된 오래된 메일
                o.Tick();
                Eq(0, o.App.Drafts.Count, "초안 없음");
                Eq(0, o.Asked.Count, "입력 창 없음");
            });

            Case("켠 뒤에 받았지만 늦게 동기화된 메일은 변환, 켜기 전에 받은 메일은 늦게 보여도 건너뜀", () =>
            {
                var o = Started();
                o.Now = o.Now.AddMinutes(30);
                Request(o, minutesAgo: 10); // 켠 뒤 20분에 받음, 지금 보임
                Request(o, minutesAgo: 45); // 켜기 15분 전에 받음 (출근 전 메일이 Outlook 시작 후 동기화)
                o.Tick();
                Eq(1, o.App.Drafts.Count, "초안 수");
            });

            Case("RE: 건너뛰기를 끄면 회신 메일도 변환", () =>
            {
                var o = Started(Settings(s => s.SkipReplies = false));
                Request(o, "RE: " + Subject);
                o.Tick();
                Eq(1, o.App.Drafts.Count, "초안 수");
            });

            Case("입력 창에서 건너뛰기 → 초안 없음, 표시도 하지 않음", () =>
            {
                var o = Started();
                o.Answers.Enqueue(null);
                var mail = Request(o);
                o.Tick();
                Eq(0, o.App.Drafts.Count, "초안 수");
                Eq("", mail.Categories, "분류");
                o.Tick(1);
                Eq(0, o.App.Drafts.Count, "건너뛴 메일을 다시 묻지 않음");
                Eq(1, o.Asked.Count, "입력 창 수");
            });

            Case("비워 두면: Work order 는 WO- 만, MR 번호·연락처는 비우고 MR 첫 줄·노란 표시 없음. Work order 는 원본에서 찾아 미리 채움", () =>
            {
                var o = Started();
                Request(o, "MR / CM / 한빛대병원 / DN 1개 / Part Order 1개 (WO-87654321)");
                o.Tick();
                Eq("WO-87654321", o.Asked[0].Wo, "입력 창의 Work order");
                var d = o.App.Drafts[0];
                Eq("MR / CM / 한빛대병원 / DN 1개 / Part Order 1개 (WO-87654321)", d.Subject, "제목 = 받은 메일 제목 (입력 창을 모두 비움)");

                o.Answers.Enqueue(new AskAnswer());
                Request(o, rows: WithEngineer("김철수"));
                o.Tick();
                d = o.App.Drafts[1];
                Eq(Subject, d.Subject, "제목 (모두 비움)");
                Check(!d.HTMLBody.Contains("FFFF00") && !d.HTMLBody.Contains("__"), "노란 표시·밑줄 없음\n" + d.HTMLBody);
                Check(d.HTMLBody.Contains("감사합니다.<o:p></o:p></span></p><table"), "본문 글 다음 MR 줄 없이 표");
                Eq(2, d.HTMLBody.Split(new[] { ">WO-<o:p></o:p>" }, StringSplitOptions.None).Length - 1, "Work order 칸 2개: WO- 만");
                Check(d.HTMLBody.IndexOf("<table", StringComparison.Ordinal) < d.HTMLBody.IndexOf("-- 서명 --", StringComparison.Ordinal), "표는 서명 위");
            });

            Case("입력 창을 쓰지 않는 설정: 원본의 Work order 만 넣고 나머지는 빈칸", () =>
            {
                var o = Started(Settings(s => s.AskNumbers = false));
                Request(o, "MR / CM / 한빛대병원 / DN 1개 / Part Order 1개 WO-87654321");
                o.Tick();
                Eq(0, o.Asked.Count, "입력 창 없음");
                Eq("MR / CM / 한빛대병원 / DN 1개 / Part Order 1개 WO-87654321", o.App.Drafts[0].Subject, "제목");
                Check(o.App.Drafts[0].HTMLBody.Contains(">WO-87654321<o:p>"), "표의 Work order");
            });

            Case("목록에 없는 엔지니어: 휴대폰을 한 번 묻고 저장, 다음부터는 묻지 않음", () =>
            {
                var o = Started();
                o.Answers.Enqueue(new AskAnswer { Wo = "WO-1", Phone = "01012345678" });
                Request(o, rows: WithEngineer("김철수"), edit: m => m.Sender = new FakeAddressEntry { Smtp = "cheolsu.kim@example.com" });
                o.Tick();
                Check(o.Asked[0].AskPhone, "휴대폰을 물음");
                Seq(new[] { "김철수=010-1234-5678" }, o.SavedPhones, "저장한 번호");
                var d = o.App.Drafts[0];
                Check(d.HTMLBody.Contains("010-1234-5678"), "초안의 연락처");
                Seq(new[] { "cheolsu.kim@example.com", "scm-dl@example.com" }, d.Cc, "참조: 목록에 메일이 없으면 보낸 사람 주소");

                Request(o, rows: WithEngineer("김철수"));
                o.Tick();
                Eq(2, o.Asked.Count, "두 번째 메일");
                Check(!o.Asked[1].AskPhone, "두 번째부터는 묻지 않음");
                Eq(1, o.SavedPhones.Count, "다시 저장하지 않음");
            });

            Case("Exchange 가 아닌 보낸 사람: SenderEmailAddress, 그것도 없으면 이름", () =>
            {
                var o = Started();
                Request(o, rows: WithEngineer("김철수"), edit: m => { m.Sender = null; m.SenderEmailAddress = "cheolsu@example.org"; });
                Request(o, rows: WithEngineer("이영희"), minutesAgo: -0.1, edit: m => { m.Sender = new FakeAddressEntry(); m.SenderEmailAddress = "/O=EXCHANGE/CN=X"; m.SenderName = "Lee, Younghee"; });
                o.Tick();
                o.Tick();
                Eq(2, o.App.Drafts.Count, "초안 수");
                Eq("cheolsu@example.org", o.App.Drafts[0].Cc[0], "메일 주소 (먼저 받은 메일부터 처리)");
                Eq("Lee, Younghee", o.App.Drafts[1].Cc[0], "이름");
            });

            Case("일시 중지 중에 받은 메일은 다시 시작해도 변환하지 않음", () =>
            {
                var o = Started();
                o.Watcher.Pause();
                Request(o);
                o.Tick();
                Eq(WatchState.Paused, o.Watcher.State, "상태");
                Eq(0, o.App.Drafts.Count, "중지 중");
                o.Tick(5);
                o.Watcher.Resume();
                o.Tick();
                Eq(0, o.App.Drafts.Count, "다시 시작한 뒤에도 중지 중에 받은 메일은 건너뜀");
                Request(o);
                o.Tick();
                Eq(1, o.App.Drafts.Count, "다시 시작한 뒤 받은 메일");
            });

            Case("Outlook 이 꺼져 있으면 기다렸다가, 켜지면 그동안 받은 메일도 변환", () =>
            {
                var o = new FakeOutlook(Settings());
                o.Running = false;
                o.Tick();
                Eq(WatchState.NoOutlook, o.Watcher.State, "Outlook 없음");
                Request(o, minutesAgo: 60); // 프로그램을 켜기 전
                Request(o);                 // 프로그램을 켠 뒤, Outlook 을 켜기 전
                o.Running = true;
                o.Tick();
                Eq(WatchState.Running, o.Watcher.State, "연결됨");
                Eq(1, o.App.Drafts.Count, "초안 수");
            });

            Case("Outlook 오류 → 다음 확인 때 다시 연결", () =>
            {
                var o = Started();
                o.Inbox.Fail = new InvalidOperationException("RPC 서버를 사용할 수 없습니다");
                o.Tick();
                Eq(WatchState.Error, o.Watcher.State, "오류 상태");
                Check(o.Watcher.LastError.Contains("RPC"), "오류 내용");
                o.Tick();
                Eq(1, o.Logs.Count(l => l.Contains("RPC")), "같은 오류는 한 번만 기록");
                o.Inbox.Fail = null;
                Request(o);
                o.Tick();
                Eq(WatchState.Running, o.Watcher.State, "복구");
                Eq("", o.Watcher.LastError, "오류 지움");
                Eq(1, o.App.Drafts.Count, "복구 뒤 변환");
            });

            Case("메일 하나에서 오류가 나도 다른 메일은 처리", () =>
            {
                var o = Started();
                o.Answers.Enqueue(new AskAnswer());
                Request(o, edit: m => m.Body = null);
                Request(o, minutesAgo: -0.1, rows: Rows.Take(1).Concat(new[] { new[] { "DN 12NC - Qty", "" } }).ToArray());
                Request(o, minutesAgo: -0.2);
                o.Tick();
                Eq(1, o.App.Drafts.Count, "초안 수");
                Check(o.Logs.Any(l => l.StartsWith("부품 정보 없음")), "부품 없는 메일은 기록만");
            });

            Case("요청 메일이 연달아 오면 받은 순서대로 하나씩: 앞 초안을 보내거나 닫으면 다음 입력 창", () =>
            {
                var o = Started();
                o.UserSendsDrafts = false;
                o.Now = o.Now.AddMinutes(5);
                var a = Request(o, "MR / CM / 가람병원 / DN 1개", minutesAgo: 3);
                var b = Request(o, "MR / CM / 나래병원 / DN 1개", minutesAgo: 2);
                var c = Request(o, "MR / CM / 다솜병원 / DN 1개", minutesAgo: 1);
                o.Tick();
                Eq(1, o.Asked.Count, "입력 창은 하나만");
                Eq("가람병원", o.Asked[0].Hospital, "먼저 받은 메일부터");
                Eq(2, o.Asked[0].Waiting, "입력 창에 기다리는 메일 수");
                Check(o.Asked[0].CheckWaiting != null, "입력 창에서 새 메일 확인");
                Eq(1, o.App.Drafts.Count, "초안 하나");
                Eq(2, o.Watcher.Waiting, "기다리는 메일");
                Check(o.Watcher.WaitingForDraft, "초안 창이 열려 있어 기다림");
                Check(o.Logs.Any(l => l.Contains("요청 메일 받음 (대기 3번째)") && l.Contains("다솜병원")), "대기 순서 기록\n" + string.Join("\n", o.Logs));

                o.Tick(1);
                o.Tick(1);
                Eq(1, o.Asked.Count, "초안 창이 열려 있는 동안은 다음 입력 창을 띄우지 않음");

                o.App.Drafts[0].Closed = true; // 보냄
                o.Tick();
                Eq(2, o.Asked.Count, "초안을 보내면 다음 메일");
                Eq("나래병원", o.Asked[1].Hospital, "두 번째로 받은 메일");
                Eq(1, o.Asked[1].Waiting, "남은 메일");
                o.App.Drafts[1].Closed = true; // 닫음
                o.Tick();
                Eq("다솜병원", o.Asked[2].Hospital, "세 번째");
                Eq(0, o.Asked[2].Waiting, "남은 메일 없음");
                Eq(0, o.Watcher.Waiting, "대기열 비움");
                Check(a.Categories == "DN 변환" && b.Categories == "DN 변환" && c.Categories == "DN 변환", "모두 변환 표시");
                Eq(3, o.App.Drafts.Count, "초안 셋");
                Eq(0, o.Notices.Count, "한꺼번에 받은 메일은 따로 알리지 않음");
            });

            Case("입력 창이 떠 있는 동안 온 요청 메일도 대기열에 넣고 알림, 입력 창의 대기 수가 늘어남", () =>
            {
                var o = Started();
                o.UserSendsDrafts = false;
                int seenWaiting = -1;
                o.DuringAsk = req =>
                {
                    if (o.Asked.Count != 1) return;
                    o.Now = o.Now.AddMinutes(1);
                    Request(o, "MR / CM / 두리병원 / DN 1개");
                    seenWaiting = req.CheckWaiting();
                };
                Request(o);
                o.Tick();
                Eq(1, seenWaiting, "입력 창에서 확인한 대기 수");
                Eq(1, o.Asked.Count, "입력 창은 하나만");
                Eq(1, o.App.Drafts.Count, "초안 하나");
                Eq(1, o.Notices.Count, "알림");
                Check(o.Notices[0].Contains("1개") && o.Notices[0].Contains("받은 순서대로"), "알림 내용\n" + o.Notices[0]);
                Eq(1, o.Watcher.Waiting, "기다리는 메일");
                o.SendOpenDrafts();
                o.Tick();
                Eq(2, o.Asked.Count, "앞 초안을 보낸 뒤 다음 메일");
                Eq("두리병원", o.Asked[1].Hospital, "입력 창이 떠 있는 동안 받은 메일");
                Eq(1, o.Notices.Count, "알림은 한 번");
            });

            Case("앞 초안 창이 열려 있을 때 새 요청 메일이 오면 알림, 기다리는 동안 상태 표시", () =>
            {
                var o = Started();
                o.UserSendsDrafts = false;
                Request(o);
                o.Tick();
                Request(o, "MR / CM / 두리병원 / DN 1개");
                o.Tick();
                Eq(1, o.Asked.Count, "기다림");
                Eq(1, o.Notices.Count, "알림");
                Check(o.Watcher.WaitingForDraft && o.Watcher.Waiting == 1, "상태");
                Check(o.Logs.Count(l => l.StartsWith("초안 창이 열려 있어")) == 1, "기다림 기록은 한 번");
            });

            Case("건너뛰기 하면 초안이 없으니 다음 메일이 바로 뜸", () =>
            {
                var o = Started();
                o.UserSendsDrafts = false;
                o.Now = o.Now.AddMinutes(5);
                Request(o, "MR / CM / 가람병원 / DN 1개", minutesAgo: 2);
                Request(o, "MR / CM / 나래병원 / DN 1개", minutesAgo: 1);
                o.Answers.Enqueue(null);
                o.Answers.Enqueue(new AskAnswer { Wo = "WO-1" });
                o.Tick();
                Eq(2, o.Asked.Count, "두 입력 창");
                Eq(1, o.App.Drafts.Count, "두 번째 메일만 초안");
                Eq("MR / CM / 나래병원 / DN 1개", o.App.Drafts[0].Subject, "초안");
            });

            Case("기다리는 동안 직접 변환했거나 지운 메일은 건너뜀", () =>
            {
                var o = Started();
                o.UserSendsDrafts = false;
                o.Now = o.Now.AddMinutes(5);
                Request(o, "MR / CM / 가람병원 / DN 1개", minutesAgo: 3);
                var b = Request(o, "MR / CM / 나래병원 / DN 1개", minutesAgo: 2);
                Request(o, "MR / CM / 다솜병원 / DN 1개", minutesAgo: 1, edit: m => m.BodyFailures = 0);
                o.Tick();
                b.Categories = "DN 변환";                 // 기다리는 동안 직접 변환
                o.Inbox.All.Last().Class = 0;             // 지웠거나 다른 항목이 됨
                o.SendOpenDrafts();
                o.Tick();
                Eq(1, o.Asked.Count, "다시 묻지 않음");
                Check(o.Logs.Any(l => l.Contains("이미 변환한 메일") && l.Contains("나래병원")), "건너뛴 이유\n" + string.Join("\n", o.Logs));
                Eq(0, o.Watcher.Waiting, "대기열 비움");
            });

            Case("다음 요청 메일 지금 열기: 초안 창을 닫지 않아도 바로, WaitForDraft = false 면 기다리지 않음", () =>
            {
                var o = Started();
                o.UserSendsDrafts = false;
                o.Now = o.Now.AddMinutes(5);
                Request(o, "MR / CM / 가람병원 / DN 1개", minutesAgo: 2);
                Request(o, "MR / CM / 나래병원 / DN 1개", minutesAgo: 1);
                o.Tick();
                Eq(1, o.Asked.Count, "기다림");
                Check(o.Watcher.OpenNextNow(), "지금 열기");
                Eq(2, o.Asked.Count, "다음 메일");
                Eq("나래병원", o.Asked[1].Hospital, "다음 메일");
                Check(!o.Watcher.OpenNextNow(), "기다리는 메일이 없으면 아무것도 안 함");

                var p = new FakeOutlook(Settings(s => s.WaitForDraft = false));
                p.Tick();
                p.UserSendsDrafts = false;
                p.Now = p.Now.AddMinutes(5);
                Request(p, "MR / CM / 가람병원 / DN 1개", minutesAgo: 2);
                Request(p, "MR / CM / 나래병원 / DN 1개", minutesAgo: 1);
                p.Tick();
                Eq(2, p.App.Drafts.Count, "기다리지 않고 받은 순서대로");
                Eq("MR / CM / 가람병원 / DN 1개", p.App.Drafts[0].Subject, "먼저 받은 메일부터");
            });

            Case("초안 창 찾기: 같은 개체가 아니어도 보내지 않은 같은 제목의 창이면 열린 것, 원본 메일 창은 무시", () =>
            {
                var o = Started();
                o.UserSendsDrafts = false;
                o.App.InspectorReturnsCopy = true;
                o.Now = o.Now.AddMinutes(5);
                var a = Request(o, "MR / CM / 가람병원 / DN 1개", minutesAgo: 2);
                Request(o, "MR / CM / 나래병원 / DN 1개", minutesAgo: 1);
                o.Tick();
                o.App.OtherWindows.Add(a);               // 사용자가 원본 메일(받은 메일, 같은 제목)을 열어 둠
                o.Tick();
                Eq(1, o.Asked.Count, "초안 창이 열려 있으면 기다림");
                o.SendOpenDrafts();
                o.Tick();
                Eq(2, o.Asked.Count, "초안을 보내면 다음 메일 (원본 메일 창이 열려 있어도)");
            });

            Case("기록 파일: 숨김 폴더(%LOCALAPPDATA%\\DNRequestAuto)에 두고, 실행 파일 옆에 남은 예전 기록은 옮김", () =>
            {
                string root = Path.Combine(Path.GetTempPath(), "dnreq-log-" + Guid.NewGuid().ToString("N"));
                try
                {
                    string desktop = Path.Combine(root, "Desktop", "DNRequestAuto");
                    string local = Path.Combine(root, "AppData", "Local");
                    Directory.CreateDirectory(desktop);
                    string dir = LogFiles.Folder(local, desktop);
                    Eq(Path.Combine(local, "DNRequestAuto"), dir, "기록 폴더");
                    Check(Directory.Exists(dir), "폴더를 만듦");
                    Eq(desktop, LogFiles.Folder("", desktop), "LOCALAPPDATA 를 모르면 실행 파일 옆");

                    File.WriteAllText(Path.Combine(desktop, "DNRequest.log"), "예전 기록\r\n", new UTF8Encoding(true));
                    File.WriteAllText(Path.Combine(desktop, "DNRequest.log.old"), "더 예전 기록\r\n", new UTF8Encoding(true));
                    File.WriteAllText(Path.Combine(desktop, "DNRequest.ini"), "[Mail]\r\n");
                    Eq(2, LogFiles.MoveOld(desktop, dir), "두 파일을 옮김");
                    Check(!File.Exists(Path.Combine(desktop, "DNRequest.log")) && !File.Exists(Path.Combine(desktop, "DNRequest.log.old")), "실행 파일 옆에는 기록이 남지 않음");
                    Check(File.Exists(Path.Combine(desktop, "DNRequest.ini")), "설정 파일은 그대로");
                    Eq("예전 기록\r\n", File.ReadAllText(Path.Combine(dir, "DNRequest.log")), "옮긴 기록");
                    Eq(0, LogFiles.MoveOld(desktop, dir), "다시 옮길 것 없음");

                    File.WriteAllText(Path.Combine(desktop, "DNRequest.log"), "또 남은 기록\r\n", new UTF8Encoding(true));
                    Eq(1, LogFiles.MoveOld(desktop, dir), "새 위치에 기록이 있어도 옮김");
                    Eq("또 남은 기록\r\n예전 기록\r\n", File.ReadAllText(Path.Combine(dir, "DNRequest.log")), "예전 기록을 앞에 붙임");
                    Eq(0, LogFiles.MoveOld(dir, dir), "같은 폴더면 아무것도 안 함");
                }
                finally
                {
                    try { Directory.Delete(root, true); } catch (Exception) { }
                }
            });

            Case("설정 파일: WaitForDraft", () =>
            {
                Check(AppSettings.Parse(AppSettings.DefaultText).WaitForDraft, "기본값 true");
                Check(AppSettings.DefaultText.Contains("WaitForDraft = true"), "설정 파일 기본 글");
                var s = AppSettings.Parse("[Program]\r\nWaitForDraft = false\r\n");
                Check(!s.WaitForDraft && s.Warnings.Count == 0, "false 읽기");
            });

            Case("선택한 메일 변환: 회신·이미 변환한 메일도 변환", () =>
            {
                var o = Started();
                var old = Request(o, "RE: " + Subject, minutesAgo: 60 * 30, edit: m => m.Categories = "DN 변환");
                var explorer = new FakeExplorer();
                explorer.Selection.List.Add(old);
                explorer.Selection.List.Add(new FakeMail { Class = 53 });
                o.App.Window = explorer;
                Eq(1, o.Watcher.ConvertSelected(), "변환 수");
                Check(o.Asked[0].Manual, "직접 실행 표시");
                Eq("DN 변환", old.Categories, "분류는 한 번만");

                o.App.Window = new FakeInspectorWindow { CurrentItem = Request(o, minutesAgo: 60 * 30) };
                Eq(1, o.Watcher.ConvertSelected(), "열어 둔 메일");
                Eq(2, o.App.Drafts.Count, "초안 수");

                o.App.Window = new FakeExplorer();
                Eq(0, o.Watcher.ConvertSelected(), "선택 없음");
                Check(o.Infos.Last().Contains("선택하세요"), "안내\n" + o.Infos.LastOrDefault());

                explorer = new FakeExplorer();
                explorer.Selection.List.Add(o.Receive("점심", "메뉴"));
                o.App.Window = explorer;
                Eq(0, o.Watcher.ConvertSelected(), "요청 메일이 아님");
                Check(o.Infos.Last().Contains("찾지 못했습니다"), "안내\n" + o.Infos.LastOrDefault());

                o.Running = false;
                o.Inbox.Fail = new InvalidOperationException("끊김");
                o.Tick();
                Eq(0, o.Watcher.ConvertSelected(), "Outlook 없음");
                Check(o.Infos.Last().Contains("Outlook 이 실행 중이 아닙니다"), "안내\n" + o.Infos.LastOrDefault());
            });

            Case("예시로 시험해 보기: 받는 사람 없이 [테스트] 초안, 실제 받는 사람은 안내", () =>
            {
                var o = Started();
                Check(o.Watcher.SelfTest(), "결과");
                var d = o.App.Drafts.Single();
                Eq(0, d.Recipients.Count, "받는 사람 없음");
                Eq("[테스트] " + Subject, d.Subject, "제목");
                Check(o.Infos.Last().Contains("ups-team@example.com; Lastname, Firstname") && o.Infos.Last().Contains("Hong, Gildong; scm-dl@example.com"), "안내\n" + o.Infos.Last());
                Eq(0, o.Asked.Count, "입력 창 없음");
            });

            Case("InsertBody: 서명 위에, body 가 없으면 앞에", () =>
            {
                Eq("<html><body lang=KO><p>X</p><br><p>서명</p></body></html>", MailWatcher.InsertBody("<html><body lang=KO><p>서명</p></body></html>", "<p>X</p>"), "서명 있음");
                Eq("<p>X</p>", MailWatcher.InsertBody("", "<p>X</p>"), "빈 본문");
                Eq("<p>X</p><BODY", MailWatcher.InsertBody("<BODY", "<p>X</p>"), "> 없음");
            });

            Case("설정 파일: 기본값 = 변환기 기본값", () =>
            {
                var s = AppSettings.Parse(AppSettings.DefaultText);
                var d = new ConverterSettings();
                Eq(0, s.Warnings.Count, "경고: " + string.Join(", ", s.Warnings));
                Eq(d.To, s.Conversion.To, "To");
                Eq(d.Cc, s.Conversion.Cc, "Cc");
                Eq(d.SubjectTemplate, s.Conversion.SubjectTemplate, "Subject");
                Eq(d.HeadingTemplate, s.Conversion.HeadingTemplate, "Heading");
                Eq(d.Intro, s.Conversion.Intro, "Intro");
                Eq(d.DefaultModality, s.Conversion.DefaultModality, "DefaultModality");
                Eq(d.OrderDnLevel, s.Conversion.OrderDnLevel, "OrderDnLevel");
                Eq(d.OrderLocationSuffix, s.Conversion.OrderLocationSuffix, "OrderLocationSuffix (앞 공백)");
                Eq(d.NormalizeLocation, s.Conversion.NormalizeLocation, "NormalizeLocation");
                Eq(d.SplitTables, s.Conversion.SplitTables, "SplitTables");
                Seq(d.DnLevelMap.Select(kv => kv.Key + "=" + kv.Value), s.Conversion.DnLevelMap.Select(kv => kv.Key + "=" + kv.Value), "DnLevel");
                Eq(0, s.Conversion.Engineers.Count, "엔지니어 없음 (예시 줄은 주석)");
                Eq(10, s.PollSeconds, "PollSeconds");
                Check(s.AskNumbers && s.SkipReplies, "AskNumbers / SkipReplies");
                Eq(24, s.MaxAgeHours, "MaxAgeHours");
                Eq("DN 변환", s.MarkCategory, "MarkCategory");
                Check(s.StopAt == null, "StopAt 없음");
            });

            Case("기본 양식: 제목 = 받은 메일 제목, 참조 = 보낸 사람, 본문 글 4줄, \"이름 <주소>\" 는 주소로 넣음", () =>
            {
                var s = Settings(x =>
                {
                    x.Conversion.To = "SCM Team <scm-team@example.com>";
                    x.Conversion.Cc = "{senderEmail}; Svc.Desk (Team) <svc@example.com>";
                });
                var o = Started(s);
                o.Answers.Enqueue(new AskAnswer { Wo = "1" });
                Request(o, "RE: 회신 아님 / 그냥 제목", edit: m => m.Sender = new FakeAddressEntry { Smtp = "x@example.com" });
                Request(o, "FW: " + Subject, edit: m => m.Sender = new FakeAddressEntry { Smtp = "x@example.com" });
                o.Tick();
                Eq(0, o.App.Drafts.Count, "회신·전달은 자동 변환 안 함");
                o.Answers.Enqueue(new AskAnswer { Wo = "1" });
                Request(o, edit: m => m.Sender = new FakeAddressEntry { Smtp = "gildong.hong@example.com" });
                o.Tick();
                var a = o.Asked.Last();
                Eq("SCM Team <scm-team@example.com>", a.To, "입력 창의 받는 사람");
                Eq("gildong.hong@example.com; Svc.Desk (Team) <svc@example.com>", a.Cc, "입력 창의 참조: 보낸 사람 (엔지니어 목록의 이름이 아님)");
                var d = o.App.Drafts.Single();
                Eq(Subject, d.Subject, "제목");
                Seq(new[] { "scm-team@example.com" }, d.To, "받는 사람은 주소로");
                Seq(new[] { "gildong.hong@example.com", "svc@example.com" }, d.Cc, "참조");
                int body = d.HTMLBody.IndexOf("안녕하세요.", StringComparison.Ordinal);
                Check(body > 0 && body < d.HTMLBody.IndexOf("업무에 노고 많으십니다.", StringComparison.Ordinal)
                      && d.HTMLBody.IndexOf("해당 파트 요청 드립니다.", StringComparison.Ordinal) < d.HTMLBody.IndexOf("감사합니다.<o:p></o:p></span></p><table", StringComparison.Ordinal),
                    "본문 글 4줄 다음 표\n" + d.HTMLBody);
                Eq("scm-team@example.com", Converter.RecipientAddress("  SCM Team<scm-team@example.com>  "), "주소만");
                Eq("Lastname, Firstname", Converter.RecipientAddress(" Lastname, Firstname "), "이름은 그대로");
            });

            Case("기본으로 저장: 보낸 사람 주소는 {senderEmail} 로 되돌림", () =>
            {
                var o = Started(Settings(x => x.Conversion.Cc = "{senderEmail}; svc@example.com"));
                o.Answers.Enqueue(new AskAnswer { Wo = "1", To = "scm@example.com", Cc = "hong@example.com; svc@example.com; new@example.com", SaveAsDefault = true });
                Request(o, edit: m => m.Sender = new FakeAddressEntry { Smtp = "Hong@example.com" });
                o.Tick();
                Seq(new[] { "scm@example.com / {senderEmail}; svc@example.com; new@example.com" }, o.SavedDefaults, "저장한 기본값");
            });

            Case("설정 창 저장: 받는 사람·참조·제목·여러 줄 본문 글을 설정 파일에 적고 다시 읽음", () =>
            {
                string text = AppSettings.SetMail(AppSettings.DefaultText + "\r\n[Engineers]\r\n홍길동 = 010-0000-0000\r\n",
                    "SCM Team <scm-team@example.com>\r\n; ; other@example.com ", " {senderEmail};Svc.Desk (Team) <svc@example.com>",
                    " {subject}\n", "안녕하세요.\r\n\r\n해당 파트 요청 드립니다.\r\n{표}\r\n감사합니다.\r\n\r\n");
                var s = AppSettings.Parse(text);
                Eq(0, s.Warnings.Count, "경고: " + string.Join(", ", s.Warnings));
                Eq("SCM Team <scm-team@example.com>; other@example.com", s.Conversion.To, "To");
                Eq("{senderEmail}; Svc.Desk (Team) <svc@example.com>", s.Conversion.Cc, "Cc");
                Eq("{subject}", s.Conversion.SubjectTemplate, "Subject");
                Eq("안녕하세요.\n\n해당 파트 요청 드립니다.\n{표}\n감사합니다.", s.Conversion.Intro, "Intro (여러 줄)");
                Check(text.Contains("\r\nIntro = 안녕하세요.\\n\\n해당 파트 요청 드립니다.\\n{표}\\n감사합니다.\r\n"), "파일에는 한 줄로\n" + text);
                Eq(1, s.Conversion.Engineers.Count, "다른 설정은 그대로");
                Check(text.Contains("; 받는 사람 / 참조"), "설명 줄은 그대로");
                Eq(1, text.Split(new[] { "\r\nSubject =" }, StringSplitOptions.None).Length - 1, "같은 줄을 바꿈 (추가하지 않음)");
                var empty = AppSettings.Parse(AppSettings.SetMail(AppSettings.DefaultText, "", "", "", ""));
                Eq("", empty.Conversion.Intro, "본문 글을 비우면 없음");
                Eq("", empty.Conversion.SubjectTemplate, "제목 양식 비움");
            });

            Case("설정 파일: 값 읽기와 잘못된 줄 안내", () =>
            {
                var s = AppSettings.Parse(string.Join("\n", new[]
                {
                    "﻿[mail]",
                    "TO = a@example.com; B, C",
                    "Intro = \"  안녕하세요  \"",
                    "[Engineers]",
                    "홍 길동 = 010-1 | Hong, Gildong | x",
                    "홍길동 = 010-2",
                    "김철수=01033334444",
                    "[DnLevel]",
                    "2H = 2시간",
                    "[PartCatalog]",
                    "4535 3033 5876 = 코일",
                    "[Program]",
                    "PollSeconds = 1",
                    "AskNumbers = 아니요",
                    "MaxAgeHours = abc",
                    "StopAt = 18:30",
                    "Unknown = 1",
                    "이상한 줄",
                    "[Rules]",
                    "NormalizeLocation = maybe",
                    "  ; 주석",
                    "# 주석",
                }));
                Eq("a@example.com; B, C", s.Conversion.To, "To (키 대소문자 무시)");
                Eq("  안녕하세요  ", s.Conversion.Intro, "따옴표 안의 공백 유지");
                Seq(new[] { "홍길동|010-2|", "김철수|01033334444|" }, s.Conversion.Engineers.Select(e => e.Name + "|" + e.Phone + "|" + e.Email), "엔지니어 (같은 이름은 나중 줄)");
                Seq(new[] { "2H=2시간" }, s.Conversion.DnLevelMap.Select(kv => kv.Key + "=" + kv.Value), "[DnLevel] 이 있으면 그 목록만");
                Eq("코일", s.Conversion.PartCatalog["453530335876"], "12NC 띄어쓰기 무시");
                Eq(3, s.PollSeconds, "PollSeconds 최소 3초");
                Check(!s.AskNumbers, "한국어 아니요");
                Eq(24, s.MaxAgeHours, "잘못된 숫자는 기본값");
                Eq(new TimeSpan(18, 30, 0), s.StopAt.Value, "StopAt");
                Check(s.Conversion.NormalizeLocation, "잘못된 true/false 는 기본값");
                Eq(4, s.Warnings.Count, "경고 수: " + string.Join(" / ", s.Warnings));
                Check(s.Warnings.Any(w => w.StartsWith("15번째 줄") && w.Contains("숫자")), "숫자 경고에 줄 번호");
                Check(s.Warnings.Any(w => w.Contains("Unknown")), "알 수 없는 이름");
                Check(s.Warnings.Any(w => w.Contains("이상한 줄")), "= 없는 줄");
                Check(AppSettings.Parse("[Program]\nStopAt = 25:00").Warnings.Count == 1, "잘못된 시각");
                Check(AppSettings.Parse("[Program]\nStopAt = 9:05").StopAt == new TimeSpan(9, 5, 0), "9:05");
            });

            Case("설정 파일: 엔지니어 한 줄 추가는 나머지를 그대로 둠", () =>
            {
                string text = AppSettings.DefaultText;
                string added = AppSettings.AddEngineerLine(text, "김=철수", "010-1234-5678", "");
                var lines = added.Split(new[] { "\r\n" }, StringSplitOptions.None).ToList();
                int i = lines.IndexOf("김 철수 = 010-1234-5678");
                Check(i > 0 && lines[i - 1].StartsWith("; 홍길동") && lines[i + 1] == "" && lines[i + 2] == "[DnLevel]", "[Engineers] 끝에 추가\n" + added);
                Eq(text.Split(new[] { "\r\n" }, StringSplitOptions.None).Length + 1, lines.Count, "한 줄만 늘어남");
                var s = AppSettings.Parse(added);
                Eq("010-1234-5678", s.Conversion.Engineers.Single().Phone, "다시 읽기");

                string withMail = AppSettings.AddEngineerLine("[Mail]\nTo = x\n", "홍길동", "010-0000-0000", "Hong, Gildong");
                Eq("[Mail]\r\nTo = x\r\n\r\n[Engineers]\r\n홍길동 = 010-0000-0000 | Hong, Gildong\r\n", withMail, "[Engineers] 가 없으면 끝에 만듦");
                string last = AppSettings.AddEngineerLine("[Engineers]\r\n홍길동 = 1", "김철수", "2", "");
                Eq("[Engineers]\r\n홍길동 = 1\r\n김철수 = 2", last, "마지막 구역");
            });

            Case("설정 파일: UTF-8 / BOM / 예전 메모장(CP949) 모두 읽음", () =>
            {
                string dir = Path.Combine(Path.GetTempPath(), "dnrequest-test-" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(dir);
                try
                {
                    string p = Path.Combine(dir, AppSettings.FileName);
                    AppSettings.WriteText(p, "[Mail]\r\nTo = 한글\r\n");
                    var bytes = File.ReadAllBytes(p);
                    Check(bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF, "BOM 을 붙여 저장 (메모장 호환)");
                    Eq("[Mail]\r\nTo = 한글\r\n", AppSettings.ReadText(p), "BOM");
                    File.WriteAllBytes(p, Encoding.UTF8.GetBytes("To = 한글"));
                    Eq("To = 한글", AppSettings.ReadText(p), "BOM 없는 UTF-8");
                    File.WriteAllBytes(p, Encoding.Unicode.GetPreamble().Concat(Encoding.Unicode.GetBytes("To = 한글")).ToArray());
                    Eq("To = 한글", AppSettings.ReadText(p), "UTF-16");
                    File.WriteAllBytes(p, new byte[] { 0x54, 0x6F, 0x20, 0x3D, 0x20, 0xC7, 0xD1, 0xB1, 0xDB }); // "To = 한글" (CP949)
                    string cp = AppSettings.ReadText(p);
                    Check(cp.StartsWith("To = ") && !cp.Contains("���"), "CP949 는 오류 없이 읽음 (Linux 에는 949 가 없어 대체 문자) " + cp);
                }
                finally
                {
                    Directory.Delete(dir, true);
                }
            });

            Case("받는 사람·참조: 기본값을 넣어 묻고, 고친 주소로 초안을 띄우고 주소록에 기록", () =>
            {
                var o = Started();
                o.Answers.Enqueue(new AskAnswer { Wo = "WO-1", To = "ups-team@example.com; new-ups@example.com;", Cc = "Hong, Gildong; scm-dl@example.com; Park, Younghee" });
                Request(o);
                o.Tick();
                var a = o.Asked[0];
                Eq("ups-team@example.com; Lastname, Firstname", a.To, "처음에 넣어 둔 받는 사람 (설정 기본값)");
                Eq("Hong, Gildong; scm-dl@example.com", a.Cc, "처음에 넣어 둔 참조 ({engineerEmail} 은 실제 엔지니어로)");
                Eq(0, a.ToSuggestions.Count, "주소록이 비어 있음");
                var d = o.App.Drafts[0];
                Seq(new[] { "ups-team@example.com", "new-ups@example.com" }, d.To, "고친 받는 사람");
                Seq(new[] { "Hong, Gildong", "scm-dl@example.com", "Park, Younghee" }, d.Cc, "고친 참조");
                Eq(1, o.Recorded, "주소록 기록");
                Eq(0, o.SavedDefaults.Count, "기본값은 그대로");

                o.Answers.Enqueue(new AskAnswer());
                Request(o);
                o.Tick();
                var b = o.Asked[1];
                Eq("ups-team@example.com; Lastname, Firstname", b.To, "다음 메일도 기본값으로 시작");
                Seq(new[] { "new-ups@example.com", "ups-team@example.com", "Hong, Gildong" }, b.ToSuggestions.Take(3), "받는 사람으로 쓴 주소 먼저 (같은 횟수면 가나다순), 그다음 참조로만 쓴 주소");
                Check(!b.ToSuggestions.Contains("Lastname, Firstname"), "지운 기본 주소는 아직 주소록에 없음");
                Eq("Hong, Gildong", b.CcSuggestions[0], "참조로 많이 쓴 순서");
                Check(b.ToSuggestions.Contains("Park, Younghee"), "참조로만 쓴 주소도 뒤쪽에 나옴");
                Seq(new[] { "ups-team@example.com", "Lastname, Firstname" }, o.App.Drafts[1].To, "답에 주소가 없으면 기본값");
                Eq("ups-team@example.com", AddressBook.Suggest(o.Settings.AddressBook, "to", null)[0], "두 번 쓴 주소가 맨 앞");
                var ups = o.Settings.AddressBook.Single(e => e.Addr == "ups-team@example.com");
                Eq(2, ups.To, "횟수");
                Eq("2026-12-14", ups.Last, "마지막으로 쓴 날");
            });

            Case("받는 사람·참조를 기본으로 저장: 엔지니어 주소는 {engineerEmail} 로 되돌려 저장", () =>
            {
                var o = Started();
                o.Answers.Enqueue(new AskAnswer { To = "ups-team@example.com", Cc = "Hong, Gildong; scm-dl@example.com; Park, Younghee", SaveAsDefault = true });
                Request(o);
                o.Tick();
                Seq(new[] { "ups-team@example.com / {engineerEmail}; scm-dl@example.com; Park, Younghee" }, o.SavedDefaults, "저장한 기본값");
                Seq(new[] { "ups-team@example.com" }, o.App.Drafts[0].To, "이번 초안");

                o.Answers.Enqueue(new AskAnswer { Phone = "010-1111-2222" });
                Request(o, rows: WithEngineer("김철수"), edit: m => m.Sender = new FakeAddressEntry { Smtp = "cheolsu.kim@example.com" });
                o.Tick();
                Eq("ups-team@example.com", o.Asked[1].To, "다음 메일은 새 기본값으로 시작");
                Eq("cheolsu.kim@example.com; scm-dl@example.com; Park, Younghee", o.Asked[1].Cc, "{engineerEmail} 자리에 이번 엔지니어");
            });

            Case("입력 창을 쓰지 않는 설정에서도 기본 받는 사람으로 초안을 띄우고 주소록에 기록", () =>
            {
                var o = Started(Settings(s => s.AskNumbers = false));
                Request(o);
                o.Tick();
                Seq(new[] { "ups-team@example.com", "Lastname, Firstname" }, o.App.Drafts[0].To, "받는 사람");
                Eq(1, o.Recorded, "주소록 기록");
                Eq(4, o.Settings.AddressBook.Count, "받는 사람 2 + 참조 2");
            });

            Case("설정 파일: 주소록 읽기·쓰기, 값 하나만 바꾸기 (나머지·설명은 그대로)", () =>
            {
                string text = AppSettings.DefaultText;
                var book = new List<AddressEntry>();
                AddressBook.Record(book, new[] { "ups-team@example.com", "Lastname, Firstname" }, new[] { "scm-dl@example.com" }, "2026-12-01");
                AddressBook.Record(book, new[] { "ups-team@example.com" }, new string[0], "2026-12-02");
                string withBook = AppSettings.SetSection(text, "AddressBook", AppSettings.AddressBookLines(book));
                var s = AppSettings.Parse(withBook);
                Eq(0, s.Warnings.Count, "경고: " + string.Join(", ", s.Warnings));
                Seq(new[] { "ups-team@example.com|2|0|2026-12-02", "Lastname, Firstname|1|0|2026-12-01", "scm-dl@example.com|0|1|2026-12-01" },
                    s.AddressBook.Select(e => e.Addr + "|" + e.To + "|" + e.Cc + "|" + e.Last), "주소록 (자주 쓴 것부터)");
                Check(withBook.Contains("; 주소 = 받는 사람으로 쓴 횟수"), "설명 줄 유지");
                string again = AppSettings.SetSection(withBook, "AddressBook", new[] { "x@example.com = 1, 0, 2026-12-03" });
                Seq(new[] { "x@example.com" }, AppSettings.Parse(again).AddressBook.Select(e => e.Addr), "구역 내용 바꾸기");
                Eq(withBook.Split('\n').Length - 2, again.Split('\n').Length, "줄 수 (3줄 → 1줄)");

                string to = AppSettings.SetValue(withBook, "Mail", "To", "a@example.com; B, C");
                Eq("a@example.com; B, C", AppSettings.Parse(to).Conversion.To, "To 바꾸기");
                Eq(withBook.Replace("\r\nTo =\r\n", "\r\nTo = a@example.com; B, C\r\n"), to, "To 줄만 바뀜");
                string cc = AppSettings.SetValue(to, "Mail", "Cc", "{engineerEmail}; d@example.com");
                Eq("{engineerEmail}; d@example.com", AppSettings.Parse(cc).Conversion.Cc, "Cc 바꾸기");
                Eq("[Mail]\r\nTo = x\r\nCc = y\r\n", AppSettings.SetValue("[Mail]\r\nTo = x\r\n", "Mail", "Cc", "y"), "없는 키는 구역 끝에 추가");
                Eq("[Rules]\r\nA = 1\r\n\r\n[Mail]\r\nTo = y\r\n", AppSettings.SetValue("[Rules]\r\nA = 1\r\n", "Mail", "To", "y"), "없는 구역은 끝에 만듦");
                Eq(" 앞 공백", AppSettings.Parse(AppSettings.SetValue("[Rules]", "Rules", "OrderLocationSuffix", " 앞 공백")).Conversion.OrderLocationSuffix, "앞뒤 공백은 따옴표로");
                Eq("[Mail]\r\n; To = 예시\r\nTo = z", AppSettings.SetValue("[Mail]\r\n; To = 예시\r\nTo = x", "Mail", "To", "z"), "설명 줄은 건드리지 않음");
            });

            Console.WriteLine();
            Console.WriteLine("# pass " + passed);
            Console.WriteLine("# fail " + failedCases);
            return failed == 0 ? 0 : 1;
        }
    }
}
