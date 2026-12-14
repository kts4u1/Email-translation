using System;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace DnRequest
{
    /// <summary>
    /// DN Request 자동 변환 (Windows 알림 영역 프로그램)
    ///   실행하면 알림 영역(시계 옆)에 아이콘이 생기고, 켜져 있는 동안 받은 요청 메일을
    ///   [DN Request] 새 메일 창으로 띄운다. 아이콘 오른쪽 클릭 → 종료 로 끈다.
    /// </summary>
    internal static class Program
    {
        [DllImport("user32.dll")]
        private static extern bool SetProcessDPIAware();

        [STAThread]
        private static void Main()
        {
            using (var mutex = new Mutex(true, @"Local\DNRequestAuto", out bool first))
            {
                if (!first)
                {
                    MessageBox.Show("DN Request 자동 변환이 이미 실행 중입니다.\n\n알림 영역(화면 오른쪽 아래 시계 옆, ^ 안쪽)의 아이콘을 확인하세요.",
                        TrayApp.Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                try
                {
                    SetProcessDPIAware();
                }
                catch (Exception)
                {
                    // 오래된 Windows
                }
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                // 예상하지 못한 오류로 프로그램이 멈추지 않게 기록만 하고 계속 실행
                Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
                Application.ThreadException += (s, e) => TrayApp.LogHook?.Invoke("처리하지 못한 오류: " + e.Exception);
                Application.Run(new TrayApp());
                GC.KeepAlive(mutex);
            }
        }
    }
}
