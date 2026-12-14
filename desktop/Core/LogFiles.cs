using System;
using System.IO;
using System.Text;

namespace DnRequest
{
    /// <summary>
    /// 기록 파일(DNRequest.log) 위치: 사용자 폴더의 숨김 폴더 %LOCALAPPDATA%\DNRequestAuto
    /// (예: C:\Users\사용자\AppData\Local\DNRequestAuto). 실행 파일 옆(바탕화면 등)에는 남기지 않는다.
    /// </summary>
    public static class LogFiles
    {
        public const string Name = "DNRequest.log";
        public const string FolderName = "DNRequestAuto";

        /// <summary>기록을 둘 폴더. localAppData 아래에 만들 수 없으면 fallback</summary>
        public static string Folder(string localAppData, string fallback)
        {
            if (string.IsNullOrEmpty(localAppData)) return fallback;
            try
            {
                string dir = Path.Combine(localAppData, FolderName);
                Directory.CreateDirectory(dir);
                return dir;
            }
            catch (Exception)
            {
                return fallback;
            }
        }

        /// <summary>
        /// 예전 버전이 oldDir(실행 파일 옆)에 남긴 기록을 newDir 로 옮긴다. 옮긴 파일 수.
        /// 새 위치에 이미 기록이 있으면 예전 기록을 앞에 붙인다.
        /// </summary>
        public static int MoveOld(string oldDir, string newDir)
        {
            if (string.IsNullOrEmpty(oldDir) || string.IsNullOrEmpty(newDir)) return 0;
            if (string.Equals(Path.GetFullPath(oldDir).TrimEnd('\\', '/'), Path.GetFullPath(newDir).TrimEnd('\\', '/'), StringComparison.OrdinalIgnoreCase)) return 0;
            int moved = 0;
            foreach (string name in new[] { Name, Name + ".old" })
            {
                string src = Path.Combine(oldDir, name);
                if (!File.Exists(src)) continue;
                string dst = Path.Combine(newDir, name);
                if (File.Exists(dst))
                {
                    var utf8 = new UTF8Encoding(true);
                    string merged = File.ReadAllText(src, Encoding.UTF8) + File.ReadAllText(dst, Encoding.UTF8);
                    File.WriteAllText(dst, merged, utf8);
                    File.Delete(src);
                }
                else
                {
                    File.Move(src, dst);
                }
                moved++;
            }
            return moved;
        }
    }
}
