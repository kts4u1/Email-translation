using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

namespace DnRequest
{
    /// <summary>알림 영역 아이콘과 메뉴. 켜져 있는 동안 MailWatcher 로 받은 편지함을 확인한다</summary>
    internal sealed class TrayApp : ApplicationContext, IUserInterface, IOutlookConnector, ISettingsStore
    {
        public const string Title = "DN Request 자동 변환";
        /// <summary>처리하지 못한 오류를 기록하는 곳 (Program 에서 씀)</summary>
        public static Action<string> LogHook;

        private readonly NotifyIcon tray = new NotifyIcon();
        private readonly ContextMenuStrip menu = new ContextMenuStrip();
        private readonly ToolStripMenuItem statusItem = new ToolStripMenuItem();
        private readonly ToolStripMenuItem pauseItem = new ToolStripMenuItem();
        private readonly ToolStripMenuItem nextItem = new ToolStripMenuItem();
        private readonly Timer timer = new Timer();
        private readonly MailWatcher watcher;
        private readonly string settingsPath;
        private bool settingsOpen;
        private readonly string logPath;
        private readonly DateTime startedAt = DateTime.Now;
        private readonly Icon iconOn, iconOff, iconWarn;
        private AppSettings current = new AppSettings();
        private DateTime settingsTime = DateTime.MinValue;
        private WatchState shownState = (WatchState)(-1);
        private string shownProblem = "";
        private int shownWaiting = -1;
        private bool exiting;

        public TrayApp()
        {
            string dir = PickFolder();
            settingsPath = Path.Combine(dir, AppSettings.FileName);
            // 기록은 실행 파일 옆(바탕화면 등)이 아니라 숨김 폴더 %LOCALAPPDATA%\DNRequestAuto 에 남김
            string logDir = LogFiles.Folder(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), dir);
            logPath = Path.Combine(logDir, LogFiles.Name);
            int movedLogs = 0;
            string moveProblem = "";
            try
            {
                movedLogs = LogFiles.MoveOld(dir, logDir);
            }
            catch (Exception e)
            {
                moveProblem = e.Message;
            }
            bool created = false;
            if (!File.Exists(settingsPath))
            {
                AppSettings.WriteText(settingsPath, AppSettings.DefaultText);
                created = true;
            }
            LogHook = Log;
            if (movedLogs > 0) Log("예전 기록 파일을 " + dir + " 에서 이곳으로 옮김");
            if (moveProblem.Length > 0) Log("예전 기록 파일을 옮기지 못함 (" + dir + "): " + moveProblem);
            ReloadSettings(true);

            iconOn = MakeIcon(Color.FromArgb(0x20, 0x38, 0x64));
            iconOff = MakeIcon(Color.FromArgb(0x80, 0x80, 0x80));
            iconWarn = MakeIcon(Color.FromArgb(0xC5, 0x5A, 0x11));

            statusItem.Enabled = false;
            pauseItem.Click += (s, e) => TogglePause();
            nextItem.Click += (s, e) => OpenNext();
            nextItem.Visible = false;
            menu.Items.Add(statusItem);
            menu.Items.Add(nextItem);
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(pauseItem);
            menu.Items.Add("선택한 메일 변환", null, (s, e) => RunManual(() => watcher.ConvertSelected()));
            menu.Items.Add("예시로 시험해 보기", null, (s, e) => RunManual(() => watcher.SelfTest()));
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("설정 (받는 사람·제목·본문 글)...", null, (s, e) => ShowSettings());
            menu.Items.Add("설정 파일 열기", null, (s, e) => OpenFile(settingsPath));
            menu.Items.Add("기록 보기", null, (s, e) => OpenFile(logPath));
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("종료 (자동 변환 끄기)", null, (s, e) => Exit("종료"));
            menu.Font = new Font("맑은 고딕", 9F);

            tray.ContextMenuStrip = menu;
            tray.Icon = iconWarn;
            tray.Text = Title;
            tray.Visible = true;
            tray.DoubleClick += (s, e) => ShowStatusBalloon();

            watcher = new MailWatcher(() => current, this, this, Log, () => DateTime.Now, this);
            UpdateStatus(true);

            timer.Tick += (s, e) => Tick();
            timer.Interval = 1500; // 첫 확인은 바로
            timer.Start();

            Log("시작 (설정 파일: " + settingsPath + ", 기록 파일: " + logPath + ")");
            if (created)
            {
                tray.ShowBalloonTip(10000, Title, "설정 파일(DNRequest.ini)을 만들었습니다.\n받는 사람(To)과 엔지니어 목록을 입력하고 저장하세요.", ToolTipIcon.Info);
                OpenFile(settingsPath);
            }
            else
            {
                tray.ShowBalloonTip(5000, Title, "자동 변환을 켰습니다. 지금부터 받는 요청 메일을 변환합니다.\n끄려면 이 아이콘을 오른쪽 클릭 → 종료.", ToolTipIcon.Info);
            }
        }

        // ---------------------------------------------------------------------
        // 주기적 확인
        // ---------------------------------------------------------------------
        private void Tick()
        {
            if (exiting) return;
            // 입력 창이 떠 있는 동안 타이머가 다시 들어오지 않게 멈춰 둠
            timer.Stop();
            try
            {
                ReloadSettings(false);
                if (StopTimeReached())
                {
                    Exit("설정한 종료 시각 " + current.StopAt.Value.ToString(@"hh\:mm"));
                    return;
                }
                watcher.Poll();
                UpdateStatus(false);
            }
            finally
            {
                if (!exiting)
                {
                    timer.Interval = Math.Max(3, current.PollSeconds) * 1000;
                    timer.Start();
                }
            }
        }

        private bool StopTimeReached()
        {
            if (current.StopAt == null) return false;
            DateTime stop = startedAt.Date + current.StopAt.Value;
            if (stop <= startedAt) stop = stop.AddDays(1); // 종료 시각 이후에 켰으면 다음 날 그 시각
            return DateTime.Now >= stop;
        }

        private void TogglePause()
        {
            if (watcher.Paused)
            {
                watcher.Resume();
                tray.ShowBalloonTip(3000, Title, "자동 변환을 다시 켰습니다. 일시 중지 중에 온 메일은 변환하지 않습니다.\n(필요하면 메일을 선택하고 \"선택한 메일 변환\")", ToolTipIcon.Info);
            }
            else
            {
                watcher.Pause();
                Log("자동 변환 일시 중지");
            }
            UpdateStatus(true);
            if (!watcher.Paused) Tick();
        }

        private void RunManual(Action action)
        {
            if (exiting) return;
            if (watcher.Busy)
            {
                tray.ShowBalloonTip(4000, Title, "지금 열려 있는 입력 창을 먼저 끝내 주세요.", ToolTipIcon.Info);
                return;
            }
            timer.Stop();
            try
            {
                ReloadSettings(false);
                action();
                UpdateStatus(true);
            }
            finally
            {
                if (!exiting) timer.Start();
            }
        }

        // 앞 메일의 초안 창을 닫지 않고 다음 요청 메일을 바로 띄움
        private void OpenNext()
        {
            if (watcher.Waiting == 0) return;
            RunManual(() => watcher.OpenNextNow());
        }

        private void UpdateStatus(bool force)
        {
            var state = watcher.Paused ? WatchState.Paused : watcher.State;
            int waiting = watcher.Waiting;
            if (!force && state == shownState && connectProblem == shownProblem && waiting == shownWaiting) return;
            shownState = state;
            shownProblem = connectProblem;
            shownWaiting = waiting;
            nextItem.Visible = waiting > 0;
            nextItem.Text = "다음 요청 메일 지금 열기 (기다리는 메일 " + waiting + "개)";
            string text;
            switch (state)
            {
                case WatchState.Running:
                    text = "켜짐 - 받은 편지함 확인 중";
                    tray.Icon = iconOn;
                    break;
                case WatchState.Paused:
                    text = "일시 중지됨";
                    tray.Icon = iconOff;
                    break;
                case WatchState.NoOutlook:
                    text = connectProblem.Length > 0 ? "Outlook 에 연결하지 못함 (기록 보기)" : "Outlook 실행을 기다리는 중";
                    tray.Icon = iconWarn;
                    break;
                default:
                    text = "Outlook 에 연결하지 못함 (다시 시도 중)";
                    tray.Icon = iconWarn;
                    break;
            }
            if (waiting > 0) text += " · 기다리는 요청 메일 " + waiting + "개";
            statusItem.Text = "상태: " + text;
            pauseItem.Text = watcher.Paused ? "자동 변환 다시 시작" : "자동 변환 일시 중지";
            string tip = "DN Request: " + text;
            tray.Text = tip.Length > 63 ? tip.Substring(0, 63) : tip;
        }

        private void ShowStatusBalloon()
        {
            string msg = statusItem.Text + "\n이번 실행에서 띄운 초안: " + watcher.Converted + "건";
            if (watcher.WaitingForDraft) msg += "\n열린 초안을 보내거나 닫으면 다음 요청 메일이 뜹니다.";
            if (watcher.LastChecked != null)
                msg += "\n마지막 확인: " + watcher.LastChecked.Value.ToString("HH:mm:ss") + " (" + watcher.LastSummary + ")";
            if (current.StopAt != null) msg += "\n종료 예정: " + current.StopAt.Value.ToString(@"hh\:mm");
            tray.ShowBalloonTip(5000, Title, msg, ToolTipIcon.Info);
        }

        private void Exit(string reason)
        {
            if (exiting) return;
            exiting = true;
            timer.Stop();
            Log("종료 (" + reason + ", 띄운 초안 " + watcher.Converted + "건)");
            tray.Visible = false;
            tray.Dispose();
            ExitThread();
        }

        // ---------------------------------------------------------------------
        // 설정 파일
        // ---------------------------------------------------------------------
        private static string PickFolder()
        {
            // 실행 파일 옆에 설정을 둔다. 쓸 수 없는 곳이면 %APPDATA%\DNRequestAuto
            string exeDir = AppDomain.CurrentDomain.BaseDirectory;
            if (File.Exists(Path.Combine(exeDir, AppSettings.FileName))) return exeDir;
            try
            {
                string probe = Path.Combine(exeDir, ".write-test");
                File.WriteAllText(probe, "");
                File.Delete(probe);
                return exeDir;
            }
            catch (Exception)
            {
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "DNRequestAuto");
                Directory.CreateDirectory(dir);
                return dir;
            }
        }

        private void ReloadSettings(bool force)
        {
            try
            {
                var time = File.GetLastWriteTimeUtc(settingsPath);
                if (!force && time == settingsTime) return;
                settingsTime = time;
                current = AppSettings.Parse(AppSettings.ReadText(settingsPath));
                Log("설정을 읽음" + (current.Warnings.Count > 0 ? " - 확인 필요: " + string.Join(" / ", current.Warnings) : ""));
                if (current.Warnings.Count > 0 && tray.Visible)
                    tray.ShowBalloonTip(8000, Title, "설정 파일에 확인할 곳이 있습니다.\n" + current.Warnings[0], ToolTipIcon.Warning);
            }
            catch (Exception e)
            {
                Log("설정 파일을 읽지 못함: " + e.Message);
            }
        }

        // ---------------------------------------------------------------------
        // ISettingsStore: 입력 창에서 받은 값을 설정 파일(DNRequest.ini)에 적는다
        // ---------------------------------------------------------------------

        public void SavePhone(string name, string phone)
        {
            string text = AppSettings.ReadText(settingsPath);
            AppSettings.WriteText(settingsPath, AppSettings.AddEngineerLine(text, name, phone, ""));
            ReloadSettings(true);
            Log("엔지니어 휴대폰 저장: " + name);
        }

        public void RecordRecipients(IList<string> to, IList<string> cc)
        {
            string text = AppSettings.ReadText(settingsPath);
            var book = AppSettings.Parse(text).AddressBook;
            AddressBook.Record(book, to, cc, DateTime.Now.ToString("yyyy-MM-dd"));
            AppSettings.WriteText(settingsPath, AppSettings.SetSection(text, "AddressBook", AppSettings.AddressBookLines(book)));
            ReloadSettings(true);
        }

        public void SaveDefaultRecipients(string to, string cc)
        {
            string text = AppSettings.ReadText(settingsPath);
            text = AppSettings.SetValue(text, "Mail", "To", to);
            text = AppSettings.SetValue(text, "Mail", "Cc", cc);
            AppSettings.WriteText(settingsPath, text);
            ReloadSettings(true);
        }

        // 설정 창: 메일 양식을 고쳐 설정 파일에 저장
        private void ShowSettings()
        {
            if (exiting || settingsOpen) return;
            settingsOpen = true;
            timer.Stop();   // 설정 창을 띄운 동안에는 새 메일 입력 창을 띄우지 않음
            try
            {
                ReloadSettings(false);
                using (var form = new SettingsForm(current.Conversion))
                {
                    if (form.ShowDialog() != DialogResult.OK) return;
                    string text = AppSettings.ReadText(settingsPath);
                    AppSettings.WriteText(settingsPath, AppSettings.SetMail(text, form.To, form.Cc, form.Subject, form.Intro));
                    ReloadSettings(true);
                    Log("설정 창에서 메일 양식 저장: 받는 사람 " + current.Conversion.To + " / 참조 " + current.Conversion.Cc + " / 제목 " + current.Conversion.SubjectTemplate);
                }
            }
            catch (Exception e)
            {
                Log("설정 저장 실패: " + e.Message);
                Info("설정을 저장하지 못했습니다.\n" + e.Message);
            }
            finally
            {
                settingsOpen = false;
                if (!exiting) timer.Start();
            }
        }

        private void OpenFile(string path)
        {
            try
            {
                if (!File.Exists(path)) File.WriteAllText(path, "", new UTF8Encoding(true));
                Process.Start("notepad.exe", "\"" + path + "\"");
            }
            catch (Exception e)
            {
                Info("파일을 열지 못했습니다: " + path + "\n\n" + e.Message);
            }
        }

        private void Log(string message)
        {
            try
            {
                var info = new FileInfo(logPath);
                if (info.Exists && info.Length > 512 * 1024)
                {
                    string old = logPath + ".old";
                    if (File.Exists(old)) File.Delete(old);
                    File.Move(logPath, old);
                }
                File.AppendAllText(logPath, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "  " + message + "\r\n", new UTF8Encoding(true));
            }
            catch (Exception)
            {
                // 기록 실패는 무시
            }
        }

        // ---------------------------------------------------------------------
        // IOutlookConnector / IUserInterface
        // ---------------------------------------------------------------------
        /// <summary>Outlook 에 연결하지 못한 이유 (상태 표시·기록용, 연결되면 빈 값)</summary>
        private string connectProblem = "";

        public object GetApplication()
        {
            // 프로그램이 Outlook 을 직접 켜지는 않는다: 이 사용자 세션에서 Outlook 이 실행 중일 때만 연결
            if (!OutlookRunning())
            {
                NoteConnect("");
                return null;
            }
            string first;
            try
            {
                object app = Marshal.GetActiveObject("Outlook.Application");
                NoteConnect("");
                return app;
            }
            catch (Exception e)
            {
                first = Describe(e);
            }
            try
            {
                // 실행 중인 Outlook 을 찾지 못하는 경우가 있어, 실행 중이면 같은 Outlook 에 다시 붙어 본다
                // (Outlook 은 한 번에 하나만 실행되므로 새로 켜지지 않음)
                object app = Activator.CreateInstance(Type.GetTypeFromProgID("Outlook.Application", true));
                NoteConnect("");
                return app;
            }
            catch (Exception e)
            {
                string why = Describe(e);
                if (why.Contains("80080005") || first.Contains("80080005"))
                    why += " - Outlook 과 이 프로그램 중 하나만 관리자 권한으로 실행된 것 같습니다. 둘 다 같은 방법으로 실행하세요.";
                NoteConnect("Outlook 이 실행 중인데 연결하지 못함: " + first + " / " + why);
                return null;
            }
        }

        private static bool OutlookRunning()
        {
            int session = Process.GetCurrentProcess().SessionId;
            foreach (var p in Process.GetProcessesByName("OUTLOOK"))
            {
                using (p)
                {
                    try
                    {
                        if (p.SessionId == session) return true;
                    }
                    catch (Exception)
                    {
                        return true; // 확인할 수 없으면 연결을 시도해 본다
                    }
                }
            }
            return false;
        }

        private static string Describe(Exception e)
        {
            return e.Message.Trim() + (e is COMException c ? " (0x" + c.ErrorCode.ToString("X8") + ")" : "");
        }

        // 같은 이유는 한 번만 기록 (10초마다 다시 시도하므로)
        private void NoteConnect(string problem)
        {
            if (problem == connectProblem) return;
            connectProblem = problem;
            if (problem.Length > 0)
            {
                Log(problem);
                tray.ShowBalloonTip(8000, Title, "Outlook 에 연결하지 못했습니다.\n아이콘 오른쪽 클릭 → 기록 보기에서 이유를 확인하세요.", ToolTipIcon.Warning);
            }
        }

        public bool Confirm(string message)
        {
            using (var owner = new Form { TopMost = true, ShowInTaskbar = false, StartPosition = FormStartPosition.Manual, Location = new Point(-2000, -2000), Size = new Size(1, 1) })
            {
                owner.Show();
                return MessageBox.Show(owner, message, Title, MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes;
            }
        }

        public AskAnswer Ask(AskRequest request)
        {
            using (var form = new AskForm(request))
            {
                return form.ShowDialog() == DialogResult.OK ? form.Answer : null;
            }
        }

        public void Notify(string message)
        {
            if (exiting) return;
            tray.ShowBalloonTip(6000, Title, message, ToolTipIcon.Info);
            UpdateStatus(true);
        }

        public void Info(string message)
        {
            using (var owner = new Form { TopMost = true, ShowInTaskbar = false, StartPosition = FormStartPosition.Manual, Location = new Point(-2000, -2000), Size = new Size(1, 1) })
            {
                owner.Show();
                MessageBox.Show(owner, message, Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        // ---------------------------------------------------------------------
        // 아이콘: 색 사각형에 "DN"
        // ---------------------------------------------------------------------
        [DllImport("user32.dll")]
        private static extern bool DestroyIcon(IntPtr handle);

        private static Icon MakeIcon(Color color)
        {
            int size = Math.Max(16, SystemInformation.SmallIconSize.Width);
            using (var bmp = new Bitmap(size, size))
            {
                using (var g = Graphics.FromImage(bmp))
                using (var brush = new SolidBrush(color))
                using (var font = new Font("Arial", size * 0.42f, FontStyle.Bold, GraphicsUnit.Pixel))
                using (var path = new GraphicsPath())
                {
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
                    int r = size / 4;
                    path.AddArc(0, 0, r * 2, r * 2, 180, 90);
                    path.AddArc(size - r * 2 - 1, 0, r * 2, r * 2, 270, 90);
                    path.AddArc(size - r * 2 - 1, size - r * 2 - 1, r * 2, r * 2, 0, 90);
                    path.AddArc(0, size - r * 2 - 1, r * 2, r * 2, 90, 90);
                    path.CloseFigure();
                    g.FillPath(brush, path);
                    var fmt = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };
                    g.DrawString("DN", font, Brushes.White, new RectangleF(0, 0, size, size + 1), fmt);
                }
                IntPtr handle = bmp.GetHicon();
                var icon = (Icon)Icon.FromHandle(handle).Clone();
                DestroyIcon(handle);
                return icon;
            }
        }
    }
}
