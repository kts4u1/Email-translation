using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace DnRequest
{
    // =========================================================================
    // 요청 메일 → DN Request 변환 규칙
    // 브라우저 변환기(converter.js)를 그대로 옮긴 것. 결과는 테스트로 converter.js 와 비교한다.
    // =========================================================================

    public sealed class SubjectInfo
    {
        public string Modality = "", CallType = "", Hospital = "";
        public int? DnCount, OrderCount;
        /// <summary>RE: / FW: 따위를 뗀 제목 한 줄</summary>
        public string Raw = "";
    }

    public sealed class Part
    {
        public string PartNo = "", Desc = "";
        public int Qty = 1;
    }

    public sealed class RequestRow
    {
        public string Type = "", PartNo = "", Desc = "", Qty = "", DnLevel = "", Location = "";
    }

    public sealed class RequestModel
    {
        public string Wo = "", CaseNo = "", Modality = "", Hospital = "", Engineer = "", Phone = "", EngineerEmail = "", Note = "";
        /// <summary>받은 요청 메일의 제목 ({subject}) / 요청 메일을 보낸 사람 ({senderEmail})</summary>
        public string Subject = "", SenderEmail = "";
        public List<RequestRow> Rows = new List<RequestRow>();
        public int? ExpectedDn, ExpectedOrder;
    }

    public sealed class ParsedEmail
    {
        public string Source = "none";
        public Dictionary<string, string> Fields = new Dictionary<string, string>();
        public SubjectInfo Subject;
        /// <summary>원본 제목 그대로 (양식에 맞지 않아도)</summary>
        public string SubjectText = "";
    }

    public sealed class Engineer
    {
        public string Name = "", Phone = "", Email = "";
    }

    public sealed class ConverterSettings
    {
        public string To = "";
        public string Cc = "{senderEmail}";
        public string SubjectTemplate = "{subject}";
        public string HeadingTemplate = "{modality} {caseNo}";
        /// <summary>본문 글 (여러 줄). "{표}" 만 있는 줄이 표 자리</summary>
        public string Intro = DefaultIntro;
        public const string DefaultIntro = "안녕하세요.\n업무에 노고 많으십니다.\n해당 파트 요청 드립니다.\n감사합니다.";
        public string DefaultModality = "MR";
        public List<KeyValuePair<string, string>> DnLevelMap = new List<KeyValuePair<string, string>>
        {
            new KeyValuePair<string, string>("NDAM", "명일 NDAM"),
            new KeyValuePair<string, string>("NDPM", "명일 NDPM"),
        };
        public string OrderDnLevel = "{modality}";
        public string OrderLocationSuffix = " (입고시 요청)";
        public bool NormalizeLocation = true;
        public bool SplitTables = false;
        public List<Engineer> Engineers = new List<Engineer>();
        public Dictionary<string, string> PartCatalog = new Dictionary<string, string>();
    }

    public sealed class RenderedRow
    {
        public string Type = "", PartNo = "", Desc = "", Qty = "", Wo = "", DnLevel = "", Location = "", Receiver = "", Phone = "";

        public string Get(string key)
        {
            switch (key)
            {
                case "type": return Type;
                case "partNo": return PartNo;
                case "desc": return Desc;
                case "qty": return Qty;
                case "wo": return Wo;
                case "dnLevel": return DnLevel;
                case "location": return Location;
                case "receiver": return Receiver;
                default: return Phone;
            }
        }
    }

    public sealed class RenderedEmail
    {
        public string Subject = "", Heading = "", Html = "";
        public List<string> To = new List<string>(), Cc = new List<string>();
        public List<RenderedRow> Rows = new List<RenderedRow>();
    }

    public static class Converter
    {
        // 원본에 없어 비워 둔 Work order (placeholders: true 일 때): 초안에서 번호만 이어서 적도록 "WO-" 만 넣는다.
        // MR 번호·연락처는 비워 두고, MR 번호가 없으면 본문 첫 줄("MR 번호")도 넣지 않는다.
        public const string PlaceholderWo = "WO-";

        private sealed class Field
        {
            public readonly string Key, Pattern, Flags;
            public readonly bool Multiline;
            public Field(string key, string pattern, string flags = "i", bool multiline = false)
            {
                Key = key; Pattern = pattern; Flags = flags; Multiline = multiline;
            }
        }

        private static readonly Field[] SourceFields =
        {
            new Field("engineer", @"^engineer\b"),
            new Field("hospital", @"^hospital\b"),
            new Field("equipment", @"^main\s*\/?\s*sn(\s*\/?\s*equip)?\b"),
            new Field("swVersion", @"^(software|s\/?w)\s*ver(sion)?\b"),
            new Field("callType", @"^call\s*type\b(\s*\([^)\t]*\)?)?"),
            new Field("description", @"^description\b"),
            new Field("diagnosis", @"^diagnosis\b"),
            new Field("priority", @"^priority\b(\s*\([^)\t]*\)?)?"),
            new Field("dispatch", @"^dispatch(\s*date)?(\s*\/?\s*time)?\b(\s*\([^)\t]*\)?)?"),
            new Field("customerEmail", @"^customer\s*e-?\s*mail(\s*address)?"),
            new Field("customerContact", @"^customer\s*(\/\s*)?(contact|phone|tel)(\s*(number|no\.?))?"),
            new Field("quote", @"^견적서(\s*요청)?(\s*(or|\/)\s*x\b)?"),
            new Field("dnType", @"^dn\s*type\b(\s*\([^)\t]*\)?)?"),
            new Field("dnLocation", @"^dn\s*location\b"),
            new Field("dnParts", @"^dn\s*12\s*nc\b(\s*[-–—~]?\s*q'?ty\b)?", "i", true),
            new Field("orderParts", @"^(part\s*)?order\s*[-–—~]?\s*q'?ty\b", "i", true),
            new Field("requests", @"^요청\s*사항", "", true),
        };

        public static IEnumerable<string> FieldKeys => SourceFields.Select(f => f.Key);

        // ---------------------------------------------------------------------
        // 텍스트 유틸
        // ---------------------------------------------------------------------
        private static readonly string[] LineBreaks = { "\r\n", "\r", "\n" };

        public static string CleanText(string s)
        {
            s = (s ?? "").Replace('\u00a0', ' ');
            s = JsRegex.Replace(s, "[\u200b\u200c\u200d\ufeff]", "");
            var lines = s.Split(LineBreaks, StringSplitOptions.None)
                .Select(l => JsTrim(JsRegex.Replace(l, @"[ \t]+", " ")))
                .Where(l => l.Length > 0);
            return string.Join("\n", lines);
        }

        public static string OneLine(string s) => CleanText(s).Replace("\n", " ");

        // JavaScript 의 String.prototype.trim 과 같은 공백
        private static readonly char[] JsSpaces = "\t\n\v\f\r \u00a0\u1680\u2000\u2001\u2002\u2003\u2004\u2005\u2006\u2007\u2008\u2009\u200a\u2028\u2029\u202f\u205f\u3000\ufeff".ToCharArray();
        private static string JsTrim(string s) => (s ?? "").Trim(JsSpaces);

        private static readonly Dictionary<string, string> Entities = new Dictionary<string, string>
        {
            { "nbsp", "\u00a0" }, { "amp", "&" }, { "lt", "<" }, { "gt", ">" }, { "quot", "\"" }, { "apos", "'" },
            { "ndash", "–" }, { "mdash", "—" }, { "middot", "·" }, { "hellip", "…" }, { "times", "×" },
        };

        public static string DecodeEntities(string s)
        {
            return JsRegex.Get(@"&(#x[0-9a-f]+|#\d+|[a-z]+);", "i").Replace(s ?? "", m =>
            {
                string e = m.Groups[1].Value;
                if (e[0] == '#')
                {
                    bool hex = e[1] == 'x' || e[1] == 'X';
                    long code;
                    bool ok = hex
                        ? long.TryParse(e.Substring(2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out code)
                        : long.TryParse(e.Substring(1), NumberStyles.None, CultureInfo.InvariantCulture, out code);
                    if (!ok || code < 0 || code > 0x10FFFF) return m.Value;
                    if (code >= 0xD800 && code <= 0xDFFF) return ((char)code).ToString();
                    return char.ConvertFromUtf32((int)code);
                }
                return Entities.TryGetValue(e.ToLowerInvariant(), out var v) ? v : m.Value;
            });
        }

        public static string EscapeHtml(string s)
        {
            return (s ?? "").Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;")
                .Replace("\"", "&quot;").Replace("'", "&#39;");
        }

        // ---------------------------------------------------------------------
        // HTML(Outlook 메일 본문의 표) → 행/칸. 중첩 표(레이아웃용)는 안쪽 표의 행만 사용
        // ---------------------------------------------------------------------
        private static readonly HashSet<string> BlockTags = new HashSet<string>
        {
            "p", "div", "li", "ul", "ol", "h1", "h2", "h3", "h4", "h5", "h6", "blockquote", "pre",
        };

        private static string StripNonContent(string html)
        {
            string s = JsRegex.Replace(html ?? "", @"<!--[\s\S]*?-->", "");
            return JsRegex.Replace(s, @"<(script|style|head|title|xml)\b[\s\S]*?<\/\1\s*>", "", "i");
        }

        private sealed class Cell
        {
            public readonly StringBuilder Text = new StringBuilder();
            public bool HasTable;
        }

        private sealed class OpenTable
        {
            public List<Cell> Row;
            public Cell Cell;
        }

        public static List<string[]> HtmlToRows(string html)
        {
            string src = StripNonContent(html);
            var rows = new List<string[]>();
            var stack = new List<OpenTable>();

            void CloseCell(OpenTable t)
            {
                if (t.Cell == null) return;
                if (t.Row == null) t.Row = new List<Cell>();
                t.Row.Add(t.Cell);
                t.Cell = null;
            }
            void CloseRow(OpenTable t)
            {
                CloseCell(t);
                if (t.Row != null)
                {
                    if (!t.Row.Any(c => c.HasTable)) rows.Add(t.Row.Select(c => CleanText(c.Text.ToString())).ToArray());
                    t.Row = null;
                }
            }

            foreach (Match m in JsRegex.Get(@"<(\/?)([a-zA-Z][\w:-]*)\b[^>]*>|([^<]+)|(<)").Matches(src))
            {
                var t = stack.Count > 0 ? stack[stack.Count - 1] : null;
                if (m.Groups[3].Success || m.Groups[4].Success)
                {
                    string text = m.Groups[3].Success ? m.Groups[3].Value : m.Groups[4].Value;
                    if (t != null && t.Cell != null) t.Cell.Text.Append(DecodeEntities(JsRegex.Replace(text, @"[ \t\r\n\f]+", " ")));
                    continue;
                }
                bool closing = m.Groups[1].Value == "/";
                string tag = m.Groups[2].Value.ToLowerInvariant();
                if (tag == "table")
                {
                    if (!closing)
                    {
                        if (t != null && t.Cell != null) t.Cell.HasTable = true;
                        stack.Add(new OpenTable());
                    }
                    else if (stack.Count > 0)
                    {
                        var top = stack[stack.Count - 1];
                        stack.RemoveAt(stack.Count - 1);
                        CloseRow(top);
                    }
                    continue;
                }
                if (t == null) continue;
                if (tag == "tr")
                {
                    CloseRow(t);
                    if (!closing) t.Row = new List<Cell>();
                }
                else if (tag == "td" || tag == "th")
                {
                    CloseCell(t);
                    if (!closing)
                    {
                        if (t.Row == null) t.Row = new List<Cell>();
                        t.Cell = new Cell();
                    }
                }
                else if (t.Cell != null && (tag == "br" || BlockTags.Contains(tag)))
                {
                    t.Cell.Text.Append('\n');
                }
            }
            while (stack.Count > 0)
            {
                var top = stack[stack.Count - 1];
                stack.RemoveAt(stack.Count - 1);
                CloseRow(top);
            }
            return rows;
        }

        public static string HtmlToText(string html)
        {
            string s = StripNonContent(html);
            s = JsRegex.Replace(s, @"<br\b[^>]*>", "\n", "i");
            s = JsRegex.Replace(s, @"<\/(p|div|li|tr|h[1-6]|table)\s*>", "\n", "i");
            s = JsRegex.Replace(s, @"<(p|div|li|tr|h[1-6]|table)\b[^>]*>", "\n", "i");
            s = JsRegex.Replace(s, @"<\/t[dh]\s*>", "\t", "i");
            s = JsRegex.Replace(s, @"<[^>]+>", "");
            s = JsRegex.Replace(s, "[ \r\f]+", " ");
            var lines = DecodeEntities(s).Split('\n')
                .Select(l => JsRegex.Replace(JsRegex.Replace(l, "[ \u00a0]+", " "), @"^[\t ]+|[\t ]+$", ""))
                .Where(l => JsTrim(l).Length > 0);
            return string.Join("\n", lines);
        }

        public static List<string[]> TextToRows(string text)
        {
            return (text ?? "").Split(LineBreaks, StringSplitOptions.None).Select(l => l.Split('\t')).ToList();
        }

        // ---------------------------------------------------------------------
        // 행 → 항목 인식
        // ---------------------------------------------------------------------
        private static Tuple<Field, string> MatchField(string text)
        {
            string t = JsTrim(text);
            foreach (var f in SourceFields)
            {
                var m = JsRegex.Match(f.Pattern, t, f.Flags);
                if (!m.Success) continue;
                string after = t.Substring(m.Length);
                // 라벨 바로 뒤가 글자·숫자·@ 로 이어지면 라벨이 아님 (예: "customer@example.com")
                if (JsRegex.Test(@"^[A-Za-z0-9@._]", after)) continue;
                return Tuple.Create(f, JsTrim(JsRegex.Replace(after, @"^[\s:：|=]+", "", "", false)));
            }
            return null;
        }

        // Priority 칸의 범례 "(1-Critical need / 2-System Down / ...)"
        private static bool IsLegend(string text)
        {
            int n = JsRegex.Get(@"[1-5]\s*-\s*(critical|system|intermittent|scheduled)", "i").Matches(text ?? "").Count;
            return n >= 2 || (n >= 1 && JsRegex.Test(@"[()\/]", text));
        }

        private const string NcTest = @"(?<!\d)\d{4}[ \-.]?\d{3}[ \-.]?\d{5}(?!\d)";

        public static Dictionary<string, string> ParseRows(IEnumerable<string[]> rows)
        {
            var fields = new Dictionary<string, string>();
            Field current = null;
            bool awaiting = false;

            void Put(Field f, string v)
            {
                if (string.IsNullOrEmpty(v))
                {
                    if (!fields.ContainsKey(f.Key)) fields[f.Key] = "";
                    return;
                }
                fields[f.Key] = fields.TryGetValue(f.Key, out var old) && old.Length > 0 && f.Multiline ? old + "\n" + v : v;
            }
            string Value(string key) => fields.TryGetValue(key, out var v) ? v : "";

            foreach (var raw in rows)
            {
                var cells = raw.Select(CleanText).ToArray();
                if (!cells.Any(c => c.Length > 0)) continue;
                string first = cells[0];
                string rest = string.Join(" ", cells.Skip(1).Where(c => c.Length > 0));
                var hit = first.Length > 0 ? MatchField(first) : null;

                if (hit != null)
                {
                    string v = rest;
                    if (v.Length == 0 && hit.Item2.Length > 0 && !IsLegend(hit.Item2)) v = hit.Item2;
                    Put(hit.Item1, v);
                    current = hit.Item1;
                    awaiting = v.Length == 0 && cells.Length == 1;
                    continue;
                }
                if (cells.Length >= 2)
                {
                    if (first.Length == 0 || IsLegend(first))
                    {
                        // 병합된 칸(rowspan)의 이어지는 값
                        if (current != null && (Value(current.Key).Length == 0 || current.Multiline)) Put(current, rest);
                        awaiting = false;
                    }
                    else
                    {
                        current = null;
                        awaiting = false;
                    }
                    continue;
                }
                // 칸 구분 없는 한 줄
                if (IsLegend(first))
                {
                    // "5-Scheduled Activity) 4-Intermittent Problem" 처럼 범례 끝에 값이 붙은 경우
                    string tail = JsTrim(first.Split(')').Last());
                    if (current != null && current.Key == "priority" && Value("priority").Length == 0 && tail.Length > 0 && !IsLegend(tail)) Put(current, tail);
                    continue;
                }
                if (current != null && awaiting)
                {
                    Put(current, first);
                    awaiting = false;
                    continue;
                }
                if (current != null && (current.Key == "dnParts" || current.Key == "orderParts") && JsRegex.Test(NcTest, first))
                {
                    Put(current, first);
                    continue;
                }
                current = null;
            }
            return fields;
        }

        // 원본 제목: "MR / CM / 한빛대병원 / DN 1개 / Part Order 1개"
        /// <summary>메일 제목 한 줄: "제목:" 과 앞의 RE: / FW: 따위를 뗀다</summary>
        public static string CleanSubject(string line)
        {
            string s = OneLine(line);
            s = JsRegex.Replace(s, @"^(제목|subject)\s*[:：]\s*", "", "i", false);
            return JsRegex.Replace(s, @"^(?:(?:re|fw|fwd|회신|전달)\s*[:：]\s*)+", "", "i", false);
        }

        public static SubjectInfo ParseSubject(string line)
        {
            string s = CleanSubject(line);
            var m = JsRegex.Match(@"^([A-Z]{2,4})\s*\/\s*([A-Za-z]{2,6})\s*\/\s*([^\/\t]+?)\s*\/(.*)$", s);
            if (!m.Success || MatchField(s) != null) return null;
            string tail = m.Groups[4].Value;
            var dn = JsRegex.Match(@"\bDN\s*(\d+)", tail, "i");
            var order = JsRegex.Match(@"order\s*(\d+)", tail, "i");
            return new SubjectInfo
            {
                Raw = s,
                Modality = m.Groups[1].Value.ToUpperInvariant(),
                CallType = m.Groups[2].Value.ToUpperInvariant(),
                Hospital = JsTrim(m.Groups[3].Value),
                DnCount = dn.Success ? ParseInt(dn.Groups[1].Value) : (int?)null,
                OrderCount = order.Success ? ParseInt(order.Groups[1].Value) : (int?)null,
            };
        }

        private static SubjectInfo FindSubject(string text)
        {
            foreach (var line in (text ?? "").Split(LineBreaks, StringSplitOptions.None))
            {
                var s = ParseSubject(line);
                if (s != null) return s;
            }
            return null;
        }

        public static ParsedEmail ParseEmail(string html, string text, string subject)
        {
            html = html ?? "";
            text = text ?? "";
            var best = new ParsedEmail();
            var candidates = new List<ParsedEmail>();
            if (JsRegex.Test(@"<t[dh]\b", html, "i")) candidates.Add(new ParsedEmail { Source = "html", Fields = ParseRows(HtmlToRows(html)) });
            if (JsTrim(text).Length > 0) candidates.Add(new ParsedEmail { Source = "text", Fields = ParseRows(TextToRows(text)) });
            foreach (var c in candidates)
            {
                if (c.Fields.Count > best.Fields.Count) best = c;
            }
            best.Subject = (!string.IsNullOrEmpty(subject) ? ParseSubject(subject) : null)
                ?? FindSubject(text)
                ?? (html.Length > 0 ? FindSubject(HtmlToText(html)) : null);
            string own = CleanSubject(subject);
            best.SubjectText = own.Length > 0 ? own : best.Subject?.Raw ?? "";
            return best;
        }

        // ---------------------------------------------------------------------
        // 값 변환
        // ---------------------------------------------------------------------
        private const string NcRe = @"(?<!\d)(\d{4})[ \-.]?(\d{3})[ \-.]?(\d{5})(?!\d)";
        private const string QtyStartRe = @"^[ \t]*(?:[-–—:,][ \t]*)?[(\[]?[ \t]*(?:q'?ty[ \t]*[:=]?[ \t]*)?(?:[x×*][ \t]*)?(\d{1,3})(?:[ \t]*(?:개|ea|pcs?|sets?|units?)(?![A-Za-z])\.?|(?=[ \t]*(?:$|[)\],;\/])))[ \t]*[)\]]?";
        private const string QtyEndRe = @"(?:^|[ \t,(\[])(?:[x×*][ \t]*(\d{1,3})|(\d{1,3})[ \t]*(?:개|ea|pcs?|sets?|units?)(?![A-Za-z])\.?)[ \t]*[)\]]?[ \t]*$";
        private const string NoneRe = @"^(?:-+|x|n\/?a|none|없음|해당\s*없음|무)$";

        private static int ParseInt(string s) => int.Parse(s, NumberStyles.None, CultureInfo.InvariantCulture);

        private static string CleanDesc(string s)
        {
            s = OneLine(s);
            s = JsRegex.Replace(s, @"^[\s,;\/|•·\-–—]+", "", "", false);
            s = JsRegex.Replace(s, @"^\d{1,2}[.)]\s+", "", "", false);
            s = JsRegex.Replace(s, @"[\s,;:\/|\-–—(\[]+$", "", "", false);
            s = JsRegex.Replace(s, @"^(12\s*nc|p\/?n|part\s*(no\.?|#))(?![a-z])\s*[:=]?\s*", "", "i", false);
            s = JsRegex.Replace(s, @"[(\[]?\s*(12\s*nc|p\/?n|part\s*(no\.?|#))\s*[:=]?\s*$", "", "i", false);
            s = JsRegex.Replace(s, @"[\s,;:\/|\-–—(\[]+$", "", "", false);
            return JsTrim(s);
        }

        /// <summary>"FRU, DS HEAD 32 CH 3.0T – 453530335876 1 개" → 부품 목록</summary>
        public static List<Part> ParseParts(string text)
        {
            string s = CleanText(text);
            var parts = new List<Part>();
            if (s.Length == 0 || JsRegex.Test(NoneRe, s, "i")) return parts;
            string carry = "";
            foreach (var line in s.Split('\n'))
            {
                var found = JsRegex.Get(NcRe).Matches(line).Cast<Match>().ToList();
                if (found.Count == 0)
                {
                    carry = carry.Length > 0 ? carry + " " + line : line;
                    continue;
                }
                if (found.Count == 1)
                {
                    var m = found[0];
                    string before = line.Substring(0, m.Index);
                    string after = line.Substring(m.Index + m.Length);
                    int qty = 0;
                    var q = JsRegex.Match(QtyStartRe, after, "i");
                    if (q.Success)
                    {
                        qty = ParseInt(q.Groups[1].Value);
                        after = after.Substring(q.Length);
                    }
                    else
                    {
                        var e = JsRegex.Match(QtyEndRe, after, "i");
                        if (e.Success)
                        {
                            qty = ParseInt(e.Groups[1].Success ? e.Groups[1].Value : e.Groups[2].Value);
                            after = after.Substring(0, e.Index);
                        }
                    }
                    parts.Add(new Part
                    {
                        PartNo = m.Groups[1].Value + m.Groups[2].Value + m.Groups[3].Value,
                        Desc = CleanDesc(carry + " " + before + " " + after),
                        Qty = qty == 0 ? 1 : qty,
                    });
                }
                else
                {
                    int last = 0;
                    for (int i = 0; i < found.Count; i++)
                    {
                        var m = found[i];
                        string desc = CleanDesc((i == 0 ? carry + " " : "") + line.Substring(last, m.Index - last));
                        int end = m.Index + m.Length;
                        var q = JsRegex.Match(QtyStartRe, line.Substring(end), "i");
                        parts.Add(new Part
                        {
                            PartNo = m.Groups[1].Value + m.Groups[2].Value + m.Groups[3].Value,
                            Desc = desc,
                            Qty = q.Success ? ParseInt(q.Groups[1].Value) : 1,
                        });
                        last = end + (q.Success ? q.Length : 0);
                    }
                }
                carry = "";
            }
            if (parts.Count == 0 && carry.Length > 0)
            {
                var e = JsRegex.Match(QtyEndRe, carry, "i");
                parts.Add(new Part
                {
                    PartNo = "",
                    Desc = CleanDesc(e.Success ? carry.Substring(0, e.Index) : carry),
                    Qty = e.Success ? ParseInt(e.Groups[1].Success ? e.Groups[1].Value : e.Groups[2].Value) : 1,
                });
            }
            return parts;
        }

        /// <summary>"한빛대병원 7 동 1 층 MRI 실" → "한빛대병원 7동 1층 MRI실"</summary>
        public static string NormalizeLocation(string s)
        {
            s = OneLine(s);
            s = JsRegex.Replace(s, @"(\d)\s+(동|층|호|관|병동)(?![가-힣])", "$1$2");
            s = JsRegex.Replace(s, @"([A-Za-z0-9가-힣])\s+실(?=$|[\s(,])", "$1실");
            s = JsRegex.Replace(s, @"\s{2,}", " ");
            return JsTrim(s);
        }

        /// <summary>"한빛대병원 Ingenia 3.0T CX" → "한빛대병원" (장비 모델명 앞까지)</summary>
        public static string ShortHospital(string s)
        {
            string full = OneLine(s);
            var output = new List<string>();
            foreach (var tok in full.Split(' '))
            {
                if (JsRegex.Test(@"^[A-Za-z0-9]", tok)) break;
                output.Add(tok);
            }
            return output.Count > 0 ? string.Join(" ", output) : full;
        }

        /// <summary>"10000001" / "wo10000001" / "WO-10000001" → "WO-10000001"</summary>
        public static string NormalizeWO(string s)
        {
            string v = JsRegex.Replace(OneLine(s).ToUpperInvariant(), @"\s+", "");
            var m = JsRegex.Match(@"^(?:WO)?[-_#]?(\d{4,})$", v);
            return m.Success ? "WO-" + m.Groups[1].Value : v;
        }

        private const string PhoneRe = @"(0\d{1,2})[-.\s]?(\d{3,4})[-.\s]?(\d{4})(?!\d)";

        public static string FormatPhone(string s)
        {
            string v = OneLine(s);
            var m = JsRegex.Match(PhoneRe, v);
            return m.Success ? m.Groups[1].Value + "-" + m.Groups[2].Value + "-" + m.Groups[3].Value : v;
        }

        /// <summary>"홍길동 010-1234-5678" → ("홍길동", "010-1234-5678")</summary>
        public static Tuple<string, string> SplitNamePhone(string s)
        {
            string v = OneLine(s);
            var m = JsRegex.Match(PhoneRe, v);
            if (!m.Success) return Tuple.Create(v, "");
            string name = v.Substring(0, m.Index) + " " + v.Substring(m.Index + m.Length);
            name = JsTrim(JsRegex.Replace(JsRegex.Replace(name, @"[()\[\]\/,|:]", " "), @"\s+", " "));
            return Tuple.Create(name, m.Groups[1].Value + "-" + m.Groups[2].Value + "-" + m.Groups[3].Value);
        }

        public static string KeyOf(string s) => JsRegex.Replace(OneLine(s), @"\s+", "").ToLowerInvariant();

        public static Engineer LookupEngineer(IEnumerable<Engineer> engineers, string name)
        {
            string k = KeyOf(name);
            if (k.Length == 0 || engineers == null) return null;
            foreach (var e in engineers)
            {
                if (KeyOf(e.Name) == k || (!string.IsNullOrEmpty(e.Email) && KeyOf(e.Email) == k)) return e;
            }
            return null;
        }

        public static string MapDnLevel(string dnType, IEnumerable<KeyValuePair<string, string>> map)
        {
            string t = OneLine(dnType);
            if (t.Length == 0) return "";
            string k = JsRegex.Replace(t, @"\s+", "").ToUpperInvariant();
            foreach (var kv in map ?? Enumerable.Empty<KeyValuePair<string, string>>())
            {
                if (JsRegex.Replace(kv.Key, @"\s+", "").ToUpperInvariant() == k) return kv.Value;
            }
            return t;
        }

        public static string FillTemplate(string tpl, IDictionary<string, string> vars)
        {
            string s = JsRegex.Get(@"\{(\w+)\}").Replace(tpl ?? "", m => vars.TryGetValue(m.Groups[1].Value, out var v) && v != null ? v : "");
            return JsTrim(JsRegex.Replace(s, @"[ \t]+", " "));
        }

        // ---------------------------------------------------------------------
        // 인식 결과 → 요청 데이터
        // ---------------------------------------------------------------------
        public static RequestModel CreateRequest(ParsedEmail parsed, ConverterSettings s)
        {
            s = s ?? new ConverterSettings();
            var f = parsed?.Fields ?? new Dictionary<string, string>();
            var subj = parsed?.Subject;
            string F(string key) => f.TryGetValue(key, out var v) ? v : "";

            string modality = (!string.IsNullOrEmpty(subj?.Modality) ? subj.Modality
                : !string.IsNullOrEmpty(s.DefaultModality) ? s.DefaultModality : "MR").ToUpperInvariant();
            string hospital = !string.IsNullOrEmpty(subj?.Hospital) ? subj.Hospital : ShortHospital(F("hospital"));
            var eng = SplitNamePhone(F("engineer"));
            var known = LookupEngineer(s.Engineers, eng.Item1);
            string dnLevel = MapDnLevel(F("dnType"), s.DnLevelMap);
            string location = s.NormalizeLocation ? NormalizeLocation(F("dnLocation")) : OneLine(F("dnLocation"));
            string orderLevel = FillTemplate(s.OrderDnLevel, new Dictionary<string, string> { { "modality", modality } });
            string orderLocation = location.Length > 0 ? location + (s.OrderLocationSuffix ?? "") : "";

            var model = new RequestModel
            {
                Subject = parsed?.SubjectText ?? "",
                Modality = modality,
                Hospital = hospital,
                Engineer = eng.Item1,
                Phone = eng.Item2.Length > 0 ? eng.Item2 : known?.Phone ?? "",
                EngineerEmail = known?.Email ?? "",
                Note = CleanText(F("requests")),
                ExpectedDn = subj?.DnCount,
                ExpectedOrder = subj?.OrderCount,
            };
            foreach (var p in ParseParts(F("dnParts")))
                model.Rows.Add(new RequestRow { Type = "DN", PartNo = p.PartNo, Desc = LookupDesc(s, p), Qty = p.Qty.ToString(CultureInfo.InvariantCulture), DnLevel = dnLevel, Location = location });
            foreach (var p in ParseParts(F("orderParts")))
                model.Rows.Add(new RequestRow { Type = "Order", PartNo = p.PartNo, Desc = LookupDesc(s, p), Qty = p.Qty.ToString(CultureInfo.InvariantCulture), DnLevel = orderLevel, Location = orderLocation });
            return model;
        }

        private static string LookupDesc(ConverterSettings s, Part p)
        {
            return p.PartNo.Length > 0 && s.PartCatalog != null && s.PartCatalog.TryGetValue(p.PartNo, out var d) && !string.IsNullOrEmpty(d) ? d : p.Desc;
        }

        // ---------------------------------------------------------------------
        // 출력 (UPS / SCM 팀 DN Request 양식)
        // ---------------------------------------------------------------------
        private static readonly string[] ColumnKeys = { "type", "partNo", "desc", "qty", "wo", "dnLevel", "location", "receiver", "phone" };
        private static readonly string[] ColumnTitles = { "Order/DN", "Part#", "Part Desc.", "Qty", "Work order", "DN Level", "보내는곳", "받는사람", "연락처" };
        private static readonly bool[] ColumnGreen = { true, false, false, false, true, true, false, false, false };
        // Outlook 메일 편집기(Word)에 넣어도 모양이 바뀌지 않도록 Word 방식으로 적는다 (converter.js 와 같음):
        // 글자는 <p class="MsoNormal"><span> 안에, 글꼴은 한글용(mso-fareast-font-family)까지 지정, 줄 간격 1줄, 머리글은 nowrap 속성,
        // <o:p></o:p> 로 단락 기호에도 같은 글자 크기 (없으면 줄 높이가 메일 기본 크기로 커짐)
        private const string Font = "'맑은 고딕','Malgun Gothic',Arial,sans-serif";
        private const string FontKo = "'맑은 고딕'";
        private const string Run = "font-size:10.0pt;font-family:" + Font + ";mso-ascii-font-family:" + FontKo + ";mso-fareast-font-family:" + FontKo +
            ";mso-hansi-font-family:" + FontKo + ";mso-bidi-font-family:" + FontKo + ";";
        private const string CellStyle = "border:1px solid #000000;padding:4px 10px;vertical-align:middle;";

        /// <summary>단락 하나: margin = 단락 간격, extra = 글자 서식(색·굵게)</summary>
        private static string Para(string content, string margin, bool center, string extra = "")
        {
            return "<p class=\"MsoNormal\"" + (center ? " align=\"center\"" : "") + " style=\"margin:" + margin + ";line-height:normal;" +
                   (center ? "text-align:center;" : "") + "\"><span style=\"" + Run + extra + "\">" + content + "<o:p></o:p></span></p>";
        }

        public static List<string> SplitRecipients(string s)
        {
            var seen = new HashSet<string>();
            var output = new List<string>();
            foreach (var part in JsRegex.Get(@"[;\n]+").Split(s ?? ""))
            {
                string v = JsTrim(part);
                if (v.Length == 0 || !seen.Add(v.ToLowerInvariant())) continue;
                output.Add(v);
            }
            return output;
        }

        private static string RenderTable(List<RenderedRow> rows, Func<string, string> cell)
        {
            var sb = new StringBuilder();
            sb.Append("<table class=\"MsoNormalTable\" border=\"1\" cellspacing=\"0\" cellpadding=\"0\" style=\"border-collapse:collapse;border:1px solid #000000;\">");
            sb.Append("<tr>");
            for (int j = 0; j < ColumnKeys.Length; j++)
            {
                string bg = ColumnGreen[j] ? "#548235" : "#203864";
                sb.Append("<th bgcolor=\"").Append(bg).Append("\" nowrap style=\"").Append(CellStyle).Append("background:").Append(bg)
                  .Append(";white-space:nowrap;\">").Append(Para(EscapeHtml(ColumnTitles[j]), "0", true, "color:#FFFFFF;font-weight:bold;")).Append("</th>");
            }
            sb.Append("</tr>");
            foreach (var r in rows)
            {
                sb.Append("<tr>");
                for (int j = 0; j < ColumnKeys.Length; j++)
                {
                    string bg = ColumnGreen[j] ? "#E2EFDA" : "#DDEBF7";
                    string extra = "color:#000000;" + (ColumnKeys[j] == "location" ? "font-weight:bold;" : "");
                    sb.Append("<td bgcolor=\"").Append(bg).Append("\" style=\"").Append(CellStyle).Append("background:").Append(bg).Append(";\">")
                      .Append(Para(cell(r.Get(ColumnKeys[j])), "0", true, extra)).Append("</td>");
                }
                sb.Append("</tr>");
            }
            sb.Append("</table>");
            return sb.ToString();
        }

        /// <param name="placeholders">
        /// true: 빈 Work order 를 "WO-" 로 넣음 (Outlook 초안용. MR 번호·연락처는 비워 둠).
        /// false: 브라우저 변환기와 같이 비워 둠.
        /// </param>
        public static RenderedEmail RenderEmail(RequestModel m, ConverterSettings s, bool placeholders = false)
        {
            s = s ?? new ConverterSettings();
            string wo = NormalizeWO(m.Wo);
            string caseNo = OneLine(m.CaseNo);
            string phone = FormatPhone(m.Phone);
            if (placeholders)
            {
                if (wo.Length == 0) wo = PlaceholderWo;
            }
            string engineerEmail = OneLine(m.EngineerEmail);
            string senderEmail = OneLine(m.SenderEmail);
            var vars = new Dictionary<string, string>
            {
                { "wo", wo },
                { "caseNo", caseNo },
                { "subject", OneLine(m.Subject) },
                { "hospital", OneLine(m.Hospital) },
                { "modality", OneLine(m.Modality) },
                { "engineer", OneLine(m.Engineer) },
                { "engineerEmail", engineerEmail },
                // 요청 메일을 보낸 사람 (모르면 요청 엔지니어)
                { "senderEmail", senderEmail.Length > 0 ? senderEmail : engineerEmail },
            };
            var outp = new RenderedEmail
            {
                Subject = FillTemplate(s.SubjectTemplate, vars),
                // 표 위 한 줄(예: "MR 800000001")은 MR 번호가 비어 있으면 넣지 않는다
                Heading = caseNo.Length == 0 && (s.HeadingTemplate ?? "").Contains("{caseNo}") ? "" : FillTemplate(s.HeadingTemplate, vars),
                To = SplitRecipients(FillTemplate(s.To, vars)),
                Cc = SplitRecipients(FillTemplate(s.Cc, vars)),
            };
            var body = BodyLines(s.Intro, vars);
            outp.Rows = m.Rows.Select(r => new RenderedRow
            {
                Type = OneLine(r.Type),
                PartNo = JsRegex.Replace(OneLine(r.PartNo), @"\s+", ""),
                Desc = OneLine(r.Desc),
                Qty = OneLine(r.Qty),
                Wo = wo,
                DnLevel = OneLine(r.DnLevel),
                Location = OneLine(r.Location),
                Receiver = vars["engineer"],
                Phone = phone,
            }).ToList();

            var groups = s.SplitTables
                ? new[] { outp.Rows.Where(r => r.Type.ToUpperInvariant() != "ORDER").ToList(), outp.Rows.Where(r => r.Type.ToUpperInvariant() == "ORDER").ToList() }.Where(g => g.Count > 0).ToList()
                : new List<List<RenderedRow>> { outp.Rows };
            string note = CleanText(m.Note);

            Func<string, string> cell = EscapeHtml;
            var html = new StringBuilder("<div style=\"font-family:" + Font + ";font-size:10pt;color:#000000;\">");
            // 빈 줄은 &nbsp; 단락. 표 위 마지막 줄 아래, 표 아래 첫 줄 위에만 간격
            for (int i = 0; i < body.Item1.Count; i++)
                html.Append(LinePara(body.Item1[i], i == body.Item1.Count - 1 ? "0 0 8px 0" : "0"));
            if (outp.Heading.Length > 0) html.Append(Para(cell(outp.Heading), "0 0 8px 0", false));
            html.Append(string.Join("<br>", groups.Select(g => RenderTable(g, cell))));
            if (note.Length > 0)
                html.Append(Para("요청사항: " + EscapeHtml(note).Replace("\n", "<br>"), "10px 0 0 0", false));
            for (int i = 0; i < body.Item2.Count; i++)
                html.Append(LinePara(body.Item2[i], i == 0 ? "10px 0 0 0" : "0"));
            html.Append("</div>");
            outp.Html = html.ToString();
            return outp;
        }

        private static string LinePara(string t, string margin)
        {
            return Para(t.Length > 0 ? EscapeHtml(t) : "&nbsp;", margin, false);
        }

        private const string BodyMarkRe = @"^[ \t]*\{(?:표|table)\}[ \t]*$";

        /// <summary>본문 글(여러 줄) → (표 위 줄, 표 아래 줄). "{표}" 만 있는 줄이 표 자리. 앞뒤 빈 줄은 뺀다</summary>
        public static Tuple<List<string>, List<string>> BodyLines(string tpl, IDictionary<string, string> vars)
        {
            var before = new List<string>();
            var after = new List<string>();
            var target = before;
            foreach (var line in (tpl ?? "").Split(LineBreaks, StringSplitOptions.None))
            {
                if (target == before && JsRegex.Test(BodyMarkRe, line, "i"))
                {
                    target = after;
                    continue;
                }
                target.Add(FillTemplate(line, vars));
            }
            return Tuple.Create(TrimBlank(before), TrimBlank(after));
        }

        private static List<string> TrimBlank(List<string> a)
        {
            int first = 0, last = a.Count - 1;
            while (first <= last && a[first].Length == 0) first++;
            while (last >= first && a[last].Length == 0) last--;
            return a.GetRange(first, last - first + 1);
        }

        /// <summary>"표시 이름 &lt;메일 주소&gt;" 는 메일 주소만 (Outlook 이 주소록에서 찾아 이름을 보여 줌)</summary>
        public static string RecipientAddress(string v)
        {
            var m = JsRegex.Match(@"<\s*([^<>\s@]+@[^<>\s]+)\s*>\s*$", v ?? "");
            return m.Success ? m.Groups[1].Value : JsTrim(v ?? "");
        }

        /// <summary>메일 제목·본문에 WO 번호가 적혀 있으면 사용</summary>
        public static string FindWO(string s)
        {
            var m = JsRegex.Match(@"\bWO[-_ ]?(\d{6,})\b", s, "i");
            return m.Success ? "WO-" + m.Groups[1].Value : "";
        }
    }
}
