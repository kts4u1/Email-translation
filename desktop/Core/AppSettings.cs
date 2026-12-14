using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;

namespace DnRequest
{
    /// <summary>
    /// 프로그램 설정. 실행 파일 옆의 DNRequest.ini (메모장으로 고침)에 저장한다.
    /// 파일을 고치면 다음 확인 때 다시 읽는다.
    /// </summary>
    public sealed class AppSettings
    {
        public ConverterSettings Conversion = new ConverterSettings();
        public int PollSeconds = 10;
        public bool AskNumbers = true;
        public bool SkipReplies = true;
        public int MaxAgeHours = 24;
        /// <summary>켤 때, 켜기 전에 받은 요청 메일(MaxAgeHours 안)을 지금 변환할지 묻기</summary>
        public bool AskEarlierMails = true;
        /// <summary>요청 메일이 연달아 오면, 앞 메일의 초안 창을 보내거나 닫은 뒤에 다음 입력 창을 띄움</summary>
        public bool WaitForDraft = true;
        public string MarkCategory = "DN 변환";
        /// <summary>이 시각이 되면 프로그램을 끝냄 (null: 직접 끌 때까지)</summary>
        public TimeSpan? StopAt;
        /// <summary>보낸 적 있는 받는 사람·참조 ([AddressBook], 프로그램이 자동으로 적음)</summary>
        public List<AddressEntry> AddressBook = new List<AddressEntry>();
        /// <summary>설정 파일을 읽다 생긴 문제 (잘못된 줄 등)</summary>
        public List<string> Warnings = new List<string>();

        public const string FileName = "DNRequest.ini";

        public static readonly string DefaultText = string.Join("\r\n", new[]
        {
            "; ============================================================",
            ";  DN Request 자동 변환 - 설정",
            ";  메모장으로 고치고 저장하면 다음 메일부터 바로 적용됩니다.",
            ";  ; 로 시작하는 줄은 설명입니다.",
            "; ============================================================",
            "",
            "[Mail]",
            "; 이 칸들은 아이콘 메뉴의 [설정...] 창에서도 고칠 수 있습니다.",
            "; 받는 사람 / 참조 - 세미콜론(;)으로 구분. 메일 주소, \"표시 이름 <메일 주소>\" 또는 Outlook 주소록의 표시 이름",
            ";   {senderEmail}   = 요청 메일을 보낸 사람",
            ";   {engineerEmail} = 요청한 엔지니어 (아래 엔지니어 목록의 메일, 없으면 요청 메일을 보낸 사람)",
            "To =",
            "Cc = {senderEmail}",
            "; 제목 - {subject} = 받은 요청 메일의 제목 (RE:/FW: 는 뗌)",
            ";   그 밖에 {wo} {caseNo} {hospital} {modality} {engineer} {engineerEmail} {senderEmail}",
            ";   예전 양식: [DN Request] {wo} + {hospital} + {caseNo}",
            "Subject = {subject}",
            "; 표 위 한 줄 - MR 번호({caseNo})가 비어 있으면 넣지 않음",
            "Heading = {modality} {caseNo}",
            "; 본문 글 - \\n 이 줄바꿈. {표} 만 있는 줄을 넣으면 그 아래 줄은 표 밑에 들어감",
            ";   예) 안녕하세요.\\n해당 파트 요청 드립니다.\\n{표}\\n감사합니다.",
            "Intro = 안녕하세요.\\n업무에 노고 많으십니다.\\n해당 파트 요청 드립니다.\\n감사합니다.",
            "",
            "[Engineers]",
            "; 이름 = 휴대폰 | 메일 또는 Outlook 표시 이름",
            "; 목록에 없는 엔지니어는 처음 한 번 휴대폰 번호를 묻고 여기에 자동으로 추가합니다.",
            "; 홍길동 = 010-0000-0000 | Hong, Gildong",
            "",
            "[DnLevel]",
            "; 요청 메일의 DN type = DN Request 의 DN Level 표기",
            "NDAM = 명일 NDAM",
            "NDPM = 명일 NDPM",
            "",
            "[PartCatalog]",
            "; (선택) 12NC = 부품 공식 명칭. 적어 두면 Part Desc. 를 이 이름으로 바꿉니다.",
            "",
            "[Rules]",
            "; 원본 제목에서 모달리티를 못 찾을 때 쓸 값",
            "DefaultModality = MR",
            "; Order 행의 DN Level / 보내는곳 뒤에 붙일 말 (앞 공백을 살리려면 따옴표로 감쌈)",
            "OrderDnLevel = {modality}",
            "OrderLocationSuffix = \" (입고시 요청)\"",
            "; 보내는곳 띄어쓰기 정리 (7 동 1 층 MRI 실 -> 7동 1층 MRI실)",
            "NormalizeLocation = true",
            "; DN 표와 Order 표를 나눠서 표시",
            "SplitTables = false",
            "",
            "[Program]",
            "; 받은 편지함을 확인하는 간격 (초)",
            "PollSeconds = 10",
            "; Work order / 휴대폰 / 받는 사람을 입력 창으로 물어볼지 (false: 묻지 않고 비워 둠, Work order 는 WO- 만)",
            "AskNumbers = true",
            "; RE: / FW: 로 시작하는 회신·전달 메일은 자동 변환하지 않음",
            "SkipReplies = true",
            "; 받은 지 이 시간(시간 단위)이 지난 메일은 자동 변환하지 않음",
            "MaxAgeHours = 24",
            "; 켤 때, 켜기 전에 받은 요청 메일(위 시간 안)이 있으면 지금 변환할지 물어봄",
            "AskEarlierMails = true",
            "; 요청 메일이 연달아 오면 받은 순서대로 하나씩: 앞 메일의 초안 창을 보내거나 닫으면 다음 입력 창이 뜸",
            "; (false: 초안 창이 열려 있어도 다음 입력 창을 바로 띄움)",
            "WaitForDraft = true",
            "; 변환한 원본 메일에 붙일 분류 이름 (비워 두면 붙이지 않음)",
            "MarkCategory = DN 변환",
            "; 이 시각이 되면 프로그램을 자동으로 끝냄 (예: 18:30). 비워 두면 직접 끌 때까지 실행",
            "StopAt =",
            "",
            "[AddressBook]",
            "; 보낸 적 있는 받는 사람·참조 - 프로그램이 자동으로 적습니다. 입력 창에 자주 쓴 순서로 나옵니다.",
            "; 주소 = 받는 사람으로 쓴 횟수, 참조로 쓴 횟수, 마지막으로 쓴 날. 목록에서 빼려면 그 줄을 지우세요.",
            "",
        });

        // ---------------------------------------------------------------------
        // 읽기
        // ---------------------------------------------------------------------
        public static AppSettings Parse(string text)
        {
            var s = new AppSettings();
            var c = s.Conversion;
            var dnLevels = new List<KeyValuePair<string, string>>();
            bool sawDnLevel = false;
            string section = "";
            int lineNo = 0;
            foreach (var raw in (text ?? "").Replace("\r\n", "\n").Replace('\r', '\n').Split('\n'))
            {
                lineNo++;
                string line = raw.Trim().TrimStart('\ufeff');
                if (line.Length == 0 || line.StartsWith(";") || line.StartsWith("#")) continue;
                if (line.StartsWith("[") && line.EndsWith("]"))
                {
                    section = line.Substring(1, line.Length - 2).Trim().ToLowerInvariant();
                    if (section == "dnlevel") sawDnLevel = true;
                    continue;
                }
                int eq = line.IndexOf('=');
                if (eq <= 0)
                {
                    s.Warnings.Add(lineNo + "번째 줄을 이해하지 못했습니다: " + line);
                    continue;
                }
                string key = line.Substring(0, eq).Trim();
                string value = Unquote(line.Substring(eq + 1).Trim());
                string k = key.ToLowerInvariant();
                switch (section)
                {
                    case "mail":
                        if (k == "to") c.To = value;
                        else if (k == "cc") c.Cc = value;
                        else if (k == "subject") c.SubjectTemplate = value;
                        else if (k == "heading") c.HeadingTemplate = value;
                        else if (k == "intro") c.Intro = UnescapeLines(value);
                        else Unknown(s, lineNo, key);
                        break;
                    case "engineers":
                        var parts = value.Split('|');
                        c.Engineers.RemoveAll(e => Converter.KeyOf(e.Name) == Converter.KeyOf(key));
                        c.Engineers.Add(new Engineer
                        {
                            Name = key,
                            Phone = parts[0].Trim(),
                            Email = parts.Length > 1 ? string.Join("|", parts.Skip(1)).Trim() : "",
                        });
                        break;
                    case "dnlevel":
                        dnLevels.RemoveAll(kv => kv.Key.Equals(key, StringComparison.OrdinalIgnoreCase));
                        dnLevels.Add(new KeyValuePair<string, string>(key, value));
                        break;
                    case "partcatalog":
                        c.PartCatalog[key.Replace(" ", "")] = value;
                        break;
                    case "rules":
                        if (k == "defaultmodality") c.DefaultModality = value;
                        else if (k == "orderdnlevel") c.OrderDnLevel = value;
                        else if (k == "orderlocationsuffix") c.OrderLocationSuffix = value;
                        else if (k == "normalizelocation") c.NormalizeLocation = Bool(s, lineNo, value, true);
                        else if (k == "splittables") c.SplitTables = Bool(s, lineNo, value, false);
                        else Unknown(s, lineNo, key);
                        break;
                    case "addressbook":
                        var nums = value.Split(',');
                        int.TryParse(nums[0].Trim(), out int toCount);
                        int ccCount = 0;
                        if (nums.Length > 1) int.TryParse(nums[1].Trim(), out ccCount);
                        s.AddressBook.RemoveAll(e => string.Equals(e.Addr, key, StringComparison.OrdinalIgnoreCase));
                        s.AddressBook.Add(new AddressEntry { Addr = key, To = Math.Max(0, toCount), Cc = Math.Max(0, ccCount), Last = nums.Length > 2 ? nums[2].Trim() : "" });
                        break;
                    case "program":
                        if (k == "pollseconds") s.PollSeconds = Math.Max(3, Math.Min(600, Int(s, lineNo, value, 10)));
                        else if (k == "asknumbers") s.AskNumbers = Bool(s, lineNo, value, true);
                        else if (k == "skipreplies") s.SkipReplies = Bool(s, lineNo, value, true);
                        else if (k == "maxagehours") s.MaxAgeHours = Math.Max(1, Int(s, lineNo, value, 24));
                        else if (k == "askearliermails") s.AskEarlierMails = Bool(s, lineNo, value, true);
                        else if (k == "waitfordraft") s.WaitForDraft = Bool(s, lineNo, value, true);
                        else if (k == "markcategory") s.MarkCategory = value;
                        else if (k == "stopat") s.StopAt = Time(s, lineNo, value);
                        else Unknown(s, lineNo, key);
                        break;
                    default:
                        Unknown(s, lineNo, key);
                        break;
                }
            }
            if (sawDnLevel) c.DnLevelMap = dnLevels;
            return s;
        }

        /// <summary>설정 창의 메일 양식(받는 사람·참조·제목·본문 글)을 설정 파일 내용에 적음. 나머지 내용·설명은 그대로</summary>
        public static string SetMail(string text, string to, string cc, string subject, string intro)
        {
            text = SetValue(text, "Mail", "To", string.Join("; ", Converter.SplitRecipients(to)));
            text = SetValue(text, "Mail", "Cc", string.Join("; ", Converter.SplitRecipients(cc)));
            text = SetValue(text, "Mail", "Subject", Converter.OneLine(subject));
            return SetValue(text, "Mail", "Intro", EscapeLines((intro ?? "").TrimEnd()));
        }

        /// <summary>여러 줄 값 → 한 줄 (줄바꿈은 \n)</summary>
        public static string EscapeLines(string v)
        {
            return (v ?? "").Replace("\r\n", "\n").Replace('\r', '\n').Replace("\n", "\\n");
        }

        /// <summary>한 줄 값의 \n → 줄바꿈</summary>
        public static string UnescapeLines(string v)
        {
            return (v ?? "").Replace("\\n", "\n");
        }

        private static string Unquote(string v)
        {
            return v.Length >= 2 && v[0] == '"' && v[v.Length - 1] == '"' ? v.Substring(1, v.Length - 2) : v;
        }

        private static void Unknown(AppSettings s, int lineNo, string key)
        {
            s.Warnings.Add(lineNo + "번째 줄: 알 수 없는 설정 이름 '" + key + "'");
        }

        private static bool Bool(AppSettings s, int lineNo, string v, bool def)
        {
            switch (v.Trim().ToLowerInvariant())
            {
                case "true": case "yes": case "1": case "예": case "on": return true;
                case "false": case "no": case "0": case "아니요": case "off": return false;
                case "": return def;
                default:
                    s.Warnings.Add(lineNo + "번째 줄: true 또는 false 로 적어 주세요 (" + v + ")");
                    return def;
            }
        }

        private static int Int(AppSettings s, int lineNo, string v, int def)
        {
            if (int.TryParse(v.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var n)) return n;
            if (v.Trim().Length > 0) s.Warnings.Add(lineNo + "번째 줄: 숫자로 적어 주세요 (" + v + ")");
            return def;
        }

        private static TimeSpan? Time(AppSettings s, int lineNo, string v)
        {
            v = v.Trim();
            if (v.Length == 0) return null;
            var parts = v.Split(':');
            if (parts.Length == 2 && int.TryParse(parts[0], out var h) && int.TryParse(parts[1], out var m) && h >= 0 && h < 24 && m >= 0 && m < 60)
                return new TimeSpan(h, m, 0);
            s.Warnings.Add(lineNo + "번째 줄: 시각은 18:30 처럼 적어 주세요 (" + v + ")");
            return null;
        }

        // ---------------------------------------------------------------------
        // 파일
        // ---------------------------------------------------------------------
        public static string ReadText(string path)
        {
            var bytes = File.ReadAllBytes(path);
            if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
                return Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3);
            if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE)
                return Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2);
            try
            {
                return new UTF8Encoding(false, true).GetString(bytes);
            }
            catch (DecoderFallbackException)
            {
                // 예전 메모장의 "ANSI"(한국어 Windows: CP949) 로 저장한 파일
                return Ansi().GetString(bytes);
            }
        }

        private static Encoding Ansi()
        {
            try
            {
                return Encoding.GetEncoding(949);
            }
            catch (Exception)
            {
                return Encoding.Default;
            }
        }

        public static void WriteText(string path, string text)
        {
            File.WriteAllText(path, text, new UTF8Encoding(true));
        }

        /// <summary>[section] 의 key 값을 바꿈 (없으면 추가). 나머지 내용·설명은 그대로 둠</summary>
        public static string SetValue(string text, string section, string key, string value)
        {
            var lines = Lines(text);
            string entry = key + " = " + (value.Length > 0 && (value[0] == ' ' || value[value.Length - 1] == ' ') ? "\"" + value + "\"" : value);
            int header = FindSection(lines, section);
            if (header < 0)
            {
                AppendSection(lines, section, new[] { entry });
                return string.Join("\r\n", lines);
            }
            int end = SectionEnd(lines, header);
            for (int i = header + 1; i < end; i++)
            {
                string t = lines[i].Trim();
                int eq = t.IndexOf('=');
                if (t.StartsWith(";") || t.StartsWith("#") || eq <= 0) continue;
                if (!t.Substring(0, eq).Trim().Equals(key, StringComparison.OrdinalIgnoreCase)) continue;
                lines[i] = entry;
                return string.Join("\r\n", lines);
            }
            lines.Insert(InsertPoint(lines, header, end), entry);
            return string.Join("\r\n", lines);
        }

        /// <summary>[section] 의 값 줄을 모두 entries 로 바꿈 (설명 줄은 그대로 둠)</summary>
        public static string SetSection(string text, string section, IEnumerable<string> entries)
        {
            var lines = Lines(text);
            int header = FindSection(lines, section);
            if (header < 0)
            {
                AppendSection(lines, section, entries);
                return string.Join("\r\n", lines);
            }
            int end = SectionEnd(lines, header);
            for (int i = end - 1; i > header; i--)
            {
                string t = lines[i].Trim();
                if (t.Length > 0 && !t.StartsWith(";") && !t.StartsWith("#")) lines.RemoveAt(i);
            }
            end = SectionEnd(lines, header);
            lines.InsertRange(InsertPoint(lines, header, end), entries);
            return string.Join("\r\n", lines);
        }

        /// <summary>주소록 → [AddressBook] 줄 (자주 쓴 것부터)</summary>
        public static IEnumerable<string> AddressBookLines(IEnumerable<AddressEntry> book)
        {
            return book.OrderByDescending(e => e.To + e.Cc).ThenBy(e => e.Addr.ToLowerInvariant(), StringComparer.Ordinal)
                .Select(e => e.Addr + " = " + e.To + ", " + e.Cc + ", " + e.Last);
        }

        private static List<string> Lines(string text) => (text ?? "").Replace("\r\n", "\n").Split('\n').ToList();

        private static int FindSection(List<string> lines, string section) =>
            lines.FindIndex(l => l.Trim().Equals("[" + section + "]", StringComparison.OrdinalIgnoreCase));

        private static int SectionEnd(List<string> lines, int header)
        {
            int end = header + 1;
            while (end < lines.Count && !lines[end].Trim().StartsWith("[")) end++;
            return end;
        }

        // 구역 끝의 빈 줄 앞
        private static int InsertPoint(List<string> lines, int header, int end)
        {
            int insert = end;
            while (insert > header + 1 && lines[insert - 1].Trim().Length == 0) insert--;
            return insert;
        }

        private static void AppendSection(List<string> lines, string section, IEnumerable<string> entries)
        {
            while (lines.Count > 0 && lines[lines.Count - 1].Trim().Length == 0) lines.RemoveAt(lines.Count - 1);
            lines.Add("");
            lines.Add("[" + section + "]");
            lines.AddRange(entries);
            lines.Add("");
        }

        /// <summary>설정 파일의 [Engineers] 에 한 줄 추가 (나머지 내용·설명은 그대로 둠)</summary>
        public static string AddEngineerLine(string text, string name, string phone, string email)
        {
            string entry = name.Replace("=", " ").Trim() + " = " + phone + (string.IsNullOrEmpty(email) ? "" : " | " + email);
            var lines = (text ?? "").Replace("\r\n", "\n").Split('\n').ToList();
            int header = lines.FindIndex(l => l.Trim().Equals("[Engineers]", StringComparison.OrdinalIgnoreCase));
            if (header < 0)
            {
                while (lines.Count > 0 && lines[lines.Count - 1].Trim().Length == 0) lines.RemoveAt(lines.Count - 1);
                lines.Add("");
                lines.Add("[Engineers]");
                lines.Add(entry);
                lines.Add("");
                return string.Join("\r\n", lines);
            }
            int end = header + 1;
            while (end < lines.Count && !lines[end].Trim().StartsWith("[")) end++;
            int insert = end;
            while (insert > header + 1 && lines[insert - 1].Trim().Length == 0) insert--;
            lines.Insert(insert, entry);
            return string.Join("\r\n", lines);
        }
    }
}
