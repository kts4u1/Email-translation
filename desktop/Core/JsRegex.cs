using System.Collections.Concurrent;
using System.Text;
using System.Text.RegularExpressions;

namespace DnRequest
{
    /// <summary>
    /// converter.js 의 정규식을 그대로 옮겨 쓰기 위한 도우미.
    /// .NET 정규식은 \d \w \b 가 유니코드 기준이고 $ 가 끝의 줄바꿈 앞에서도 맞으므로
    /// JavaScript 와 같은 뜻이 되도록 바꿔서 만든다.
    /// </summary>
    internal static class JsRegex
    {
        private const string Word = "A-Za-z0-9_";
        private const string Space = "\\t\\n\\v\\f\\r \\u00a0\\u1680\\u2000-\\u200a\\u2028\\u2029\\u202f\\u205f\\u3000\\ufeff";
        // 문자 집합 [...] 안에서 쓸 여집합 (\S \W \D). [\s\S] 처럼 집합 안에 넣을 수 있게 범위로 적는다.
        // 집합 밖에서는 [^...] 로 쓴다 (대소문자 무시일 때 넓은 범위가 영문자와 같게 취급되는 것을 피함)
        private const string NotSpace = "\\u0000-\\u0008\\u000e-\\u001f\\u0021-\\u009f\\u00a1-\\u167f\\u1681-\\u1fff\\u200b-\\u2027\\u202a-\\u202e\\u2030-\\u205e\\u2060-\\u2fff\\u3001-\\ufefe\\uff00-\\uffff";
        private const string NotWord = "\\u0000-/:-@\\[-\\^`{-\\uffff";
        private const string NotDigit = "\\u0000-/:-\\uffff";
        // JavaScript 의 . 은 \n \r \u2028 \u2029 를 빼고 모두
        private const string Dot = "[^\\n\\r\\u2028\\u2029]";
        private static readonly ConcurrentDictionary<string, Regex> Cache = new ConcurrentDictionary<string, Regex>();

        /// <param name="flags">"i" (대소문자 무시)</param>
        public static Regex Get(string pattern, string flags = "")
        {
            return Cache.GetOrAdd(flags + "\u0000" + pattern, _ =>
            {
                var options = RegexOptions.CultureInvariant;
                if (flags.Contains("i")) options |= RegexOptions.IgnoreCase;
                return new Regex(Convert(pattern), options);
            });
        }

        public static string Convert(string p)
        {
            var sb = new StringBuilder();
            bool inClass = false;
            for (int i = 0; i < p.Length; i++)
            {
                char c = p[i];
                if (c == '\\' && i + 1 < p.Length)
                {
                    char n = p[++i];
                    switch (n)
                    {
                        case 'd': sb.Append(inClass ? "0-9" : "[0-9]"); break;
                        case 'D': sb.Append(inClass ? NotDigit : "[^0-9]"); break;
                        case 'w': sb.Append(inClass ? Word : "[" + Word + "]"); break;
                        case 'W': sb.Append(inClass ? NotWord : "[^" + Word + "]"); break;
                        case 's': sb.Append(inClass ? Space : "[" + Space + "]"); break;
                        case 'S': sb.Append(inClass ? NotSpace : "[^" + Space + "]"); break;
                        case 'b':
                            sb.Append(inClass ? "\\b" : "(?:(?<=[" + Word + "])(?![" + Word + "])|(?<![" + Word + "])(?=[" + Word + "]))");
                            break;
                        default: sb.Append('\\').Append(n); break;
                    }
                    continue;
                }
                if (c == '[' && !inClass) inClass = true;
                else if (c == ']' && inClass) inClass = false;
                else if (c == '$' && !inClass)
                {
                    sb.Append("\\z");
                    continue;
                }
                else if (c == '.' && !inClass)
                {
                    sb.Append(Dot);
                    continue;
                }
                sb.Append(c);
            }
            return sb.ToString();
        }

        public static bool Test(string pattern, string s, string flags = "") => Get(pattern, flags).IsMatch(s ?? "");
        public static Match Match(string pattern, string s, string flags = "") => Get(pattern, flags).Match(s ?? "");
        /// <param name="global">JavaScript 의 g 플래그 (false 면 첫 번째만 바꿈)</param>
        public static string Replace(string s, string pattern, string replacement, string flags = "", bool global = true)
            => Get(pattern, flags).Replace(s ?? "", replacement, global ? -1 : 1);
    }
}
