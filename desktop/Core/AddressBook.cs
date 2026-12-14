using System;
using System.Collections.Generic;
using System.Linq;

namespace DnRequest
{
    /// <summary>주소록 한 줄: 보낸 적 있는 받는 사람·참조</summary>
    public sealed class AddressEntry
    {
        public string Addr = "";
        /// <summary>받는 사람 / 참조로 쓴 횟수</summary>
        public int To, Cc;
        /// <summary>마지막으로 쓴 날 (yyyy-MM-dd)</summary>
        public string Last = "";
    }

    /// <summary>
    /// 보낸 적 있는 주소를 기억해 자주 쓴 순서로 다시 넣을 수 있게 한다.
    /// converter.js 의 recordAddresses / suggestAddresses / recipientsToTemplate 와 같은 규칙.
    /// </summary>
    public static class AddressBook
    {
        public const string EngineerToken = "{engineerEmail}";
        public const string SenderToken = "{senderEmail}";

        private static List<string> List(IEnumerable<string> v) => Converter.SplitRecipients(string.Join(";", v ?? Enumerable.Empty<string>()));

        public static void Record(List<AddressEntry> book, IEnumerable<string> to, IEnumerable<string> cc, string day)
        {
            Add(book, List(to), true, day);
            Add(book, List(cc), false, day);
        }

        private static void Add(List<AddressEntry> book, List<string> list, bool isTo, string day)
        {
            foreach (string addr in list)
            {
                var e = book.FirstOrDefault(x => string.Equals(x.Addr, addr, StringComparison.OrdinalIgnoreCase));
                if (e == null)
                {
                    e = new AddressEntry();
                    book.Add(e);
                }
                e.Addr = addr;
                if (isTo) e.To++;
                else e.Cc++;
                e.Last = day;
            }
        }

        /// <param name="field">"to" 또는 "cc": 그 칸에 많이 쓴 주소부터</param>
        /// <param name="exclude">이미 넣은 주소 (빼고 보여 줌)</param>
        public static List<string> Suggest(IEnumerable<AddressEntry> book, string field, IEnumerable<string> exclude, int limit = 8)
        {
            var skip = new HashSet<string>(List(exclude).Select(a => a.ToLowerInvariant()));
            bool to = field == "to";
            return (book ?? Enumerable.Empty<AddressEntry>())
                .Where(e => e != null && !string.IsNullOrEmpty(e.Addr) && !skip.Contains(e.Addr.ToLowerInvariant()))
                .OrderByDescending(e => to ? e.To : e.Cc)
                .ThenByDescending(e => to ? e.Cc : e.To)
                .ThenByDescending(e => e.Last ?? "", StringComparer.Ordinal)
                .ThenBy(e => e.Addr.ToLowerInvariant(), StringComparer.Ordinal)
                .Take(limit)
                .Select(e => e.Addr)
                .ToList();
        }

        /// <summary>
        /// 지금 받는 사람·참조 → 설정에 저장할 기본값. 보낸 사람·요청 엔지니어 주소는 {senderEmail}·{engineerEmail} 로 되돌린다
        /// (둘이 같은 주소면 이전 기본값에 있던 쪽. 주소를 몰라 빠져 있었으면 이전 기본값의 그 자리를 그대로 둔다)
        /// </summary>
        public static string ToTemplate(IEnumerable<string> list, string engineerEmail, string previous, string senderEmail = "")
        {
            var prev = Converter.SplitRecipients(previous);
            string eng = Converter.OneLine(engineerEmail).ToLowerInvariant();
            string sender = Converter.OneLine(senderEmail).ToLowerInvariant();
            var pairs = new List<KeyValuePair<string, string>>
            {
                new KeyValuePair<string, string>(EngineerToken, eng),
                new KeyValuePair<string, string>(SenderToken, sender.Length > 0 ? sender : eng),
            };
            if (prev.Contains(SenderToken) && !prev.Contains(EngineerToken)) pairs.Reverse();
            var output = List(list).Select(a =>
            {
                foreach (var p in pairs)
                {
                    if (p.Value.Length > 0 && a.ToLowerInvariant() == p.Value) return p.Key;
                }
                return a;
            }).ToList();
            foreach (var p in pairs)
            {
                int at = prev.IndexOf(p.Key);
                if (p.Value.Length == 0 && at >= 0 && !output.Contains(p.Key)) output.Insert(Math.Min(at, output.Count), p.Key);
            }
            return string.Join("; ", List(output));
        }
    }
}
