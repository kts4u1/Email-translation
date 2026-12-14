using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace DnRequest.Tests
{
    /// <summary>
    /// dotnet DnRequest.Tests.dll parity  : 표준 입력의 JSON 요청들을 desktop/Core 로 처리해 JSON 으로 출력 (converter.js 비교용)
    /// dotnet DnRequest.Tests.dll         : 가짜 Outlook 으로 MailWatcher·설정 파일 동작 확인
    /// </summary>
    internal static class Program
    {
        private static int Main(string[] args)
        {
            Console.OutputEncoding = new UTF8Encoding(false);
            if (args.Length > 0 && args[0] == "parity") return Parity.Run();
            return WatcherTests.Run();
        }
    }

    // =========================================================================
    // converter.js 비교용 JSON 입출력
    // =========================================================================
    internal static class Parity
    {
        public static int Run()
        {
            Console.InputEncoding = new UTF8Encoding(false);
            string input = Console.In.ReadToEnd();
            var requests = JsonNode.Parse(input).AsArray();
            var output = new JsonArray();
            foreach (var r in requests) output.Add(Handle(r.AsObject()));
            Console.Out.Write(output.ToJsonString(new JsonSerializerOptions { WriteIndented = false }));
            return 0;
        }

        private static string Str(JsonObject o, string key) => o.TryGetPropertyValue(key, out var v) && v != null ? v.GetValue<string>() : "";

        private static JsonNode Handle(JsonObject r)
        {
            string op = Str(r, "op");
            switch (op)
            {
                case "parseRows":
                    return Fields(Converter.ParseRows(r["rows"].AsArray().Select(row => row.AsArray().Select(c => c.GetValue<string>()).ToArray())));
                case "htmlToRows":
                    return new JsonArray(Converter.HtmlToRows(Str(r, "html")).Select(row => (JsonNode)new JsonArray(row.Select(c => (JsonNode)c).ToArray())).ToArray());
                case "htmlToText":
                    return Converter.HtmlToText(Str(r, "s"));
                case "cleanText":
                    return Converter.CleanText(Str(r, "s"));
                case "parseSubject":
                    return Subject(Converter.ParseSubject(Str(r, "s")));
                case "parseParts":
                    return Parts(Converter.ParseParts(Str(r, "s")));
                case "normalizeLocation":
                    return Converter.NormalizeLocation(Str(r, "s"));
                case "shortHospital":
                    return Converter.ShortHospital(Str(r, "s"));
                case "normalizeWO":
                    return Converter.NormalizeWO(Str(r, "s"));
                case "formatPhone":
                    return Converter.FormatPhone(Str(r, "s"));
                case "splitNamePhone":
                    var np = Converter.SplitNamePhone(Str(r, "s"));
                    return new JsonObject { ["name"] = np.Item1, ["phone"] = np.Item2 };
                case "mapDnLevel":
                    return Converter.MapDnLevel(Str(r, "s"), new ConverterSettings().DnLevelMap);
                case "convert":
                    return Convert(r);
                case "addressBook":
                    return Book(r);
                default:
                    throw new InvalidOperationException("unknown op " + op);
            }
        }

        private static JsonNode Convert(JsonObject r)
        {
            var settings = Settings(r["settings"] as JsonObject);
            var parsed = Converter.ParseEmail(Str(r, "html"), Str(r, "text"), Str(r, "subject"));
            var model = Converter.CreateRequest(parsed, settings);
            model.Wo = Str(r, "wo");
            model.CaseNo = Str(r, "caseNo");
            if (r.ContainsKey("phone")) model.Phone = Str(r, "phone");
            if (r.ContainsKey("senderEmail")) model.SenderEmail = Str(r, "senderEmail");
            bool placeholders = r.TryGetPropertyValue("placeholders", out var ph) && ph != null && ph.GetValue<bool>();
            var outp = Converter.RenderEmail(model, settings, placeholders);
            return new JsonObject
            {
                ["source"] = parsed.Source,
                ["fields"] = Fields(parsed.Fields),
                ["subject"] = Subject(parsed.Subject),
                ["model"] = new JsonObject
                {
                    ["subject"] = model.Subject,
                    ["modality"] = model.Modality,
                    ["hospital"] = model.Hospital,
                    ["engineer"] = model.Engineer,
                    ["phone"] = model.Phone,
                    ["engineerEmail"] = model.EngineerEmail,
                    ["note"] = model.Note,
                    ["rows"] = new JsonArray(model.Rows.Select(x => (JsonNode)new JsonObject
                    {
                        ["type"] = x.Type, ["partNo"] = x.PartNo, ["desc"] = x.Desc, ["qty"] = x.Qty, ["dnLevel"] = x.DnLevel, ["location"] = x.Location,
                    }).ToArray()),
                },
                ["out"] = new JsonObject
                {
                    ["subject"] = outp.Subject,
                    ["heading"] = outp.Heading,
                    ["to"] = new JsonArray(outp.To.Select(x => (JsonNode)x).ToArray()),
                    ["cc"] = new JsonArray(outp.Cc.Select(x => (JsonNode)x).ToArray()),
                    ["html"] = outp.Html,
                },
            };
        }

        private static List<string> Strings(JsonNode n)
        {
            if (n == null) return null;
            if (n is JsonArray a) return a.Select(x => x.GetValue<string>()).ToList();
            return new List<string> { n.GetValue<string>() };
        }

        // 주소록: 기록 → 추천 → 기본값 변환
        private static JsonNode Book(JsonObject r)
        {
            var book = new List<AddressEntry>();
            foreach (var rec in r["records"].AsArray())
                AddressBook.Record(book, Strings(rec["to"]), Strings(rec["cc"]), rec["day"].GetValue<string>());
            var suggest = new JsonArray();
            foreach (var q in r["suggest"].AsArray())
            {
                int limit = q["limit"] == null ? 8 : q["limit"].GetValue<int>();
                suggest.Add((JsonNode)new JsonArray(AddressBook.Suggest(book, q["field"].GetValue<string>(), Strings(q["exclude"]), limit).Select(x => (JsonNode)x).ToArray()));
            }
            var templates = new JsonArray();
            foreach (var t in r["template"].AsArray())
                templates.Add((JsonNode)AddressBook.ToTemplate(Strings(t["list"]), t["engineerEmail"]?.GetValue<string>() ?? "", t["previous"]?.GetValue<string>() ?? "",
                    t["senderEmail"]?.GetValue<string>() ?? ""));
            return new JsonObject
            {
                ["book"] = new JsonArray(book.Select(e => (JsonNode)new JsonObject { ["addr"] = e.Addr, ["to"] = e.To, ["cc"] = e.Cc, ["last"] = e.Last }).ToArray()),
                ["suggest"] = suggest,
                ["template"] = templates,
            };
        }

        // converter.js 의 설정 객체 → ConverterSettings
        private static ConverterSettings Settings(JsonObject o)
        {
            var s = new ConverterSettings();
            if (o == null) return s;
            foreach (var kv in o)
            {
                var v = kv.Value;
                switch (kv.Key)
                {
                    case "to": s.To = v.GetValue<string>(); break;
                    case "cc": s.Cc = v.GetValue<string>(); break;
                    case "subjectTemplate": s.SubjectTemplate = v.GetValue<string>(); break;
                    case "headingTemplate": s.HeadingTemplate = v.GetValue<string>(); break;
                    case "intro": s.Intro = v.GetValue<string>(); break;
                    case "defaultModality": s.DefaultModality = v.GetValue<string>(); break;
                    case "orderDnLevel": s.OrderDnLevel = v.GetValue<string>(); break;
                    case "orderLocationSuffix": s.OrderLocationSuffix = v.GetValue<string>(); break;
                    case "normalizeLocation": s.NormalizeLocation = v.GetValue<bool>(); break;
                    case "splitTables": s.SplitTables = v.GetValue<bool>(); break;
                    case "dnLevelMap":
                        foreach (var e in v.AsObject())
                        {
                            s.DnLevelMap.RemoveAll(x => x.Key == e.Key);
                            s.DnLevelMap.Add(new KeyValuePair<string, string>(e.Key, e.Value.GetValue<string>()));
                        }
                        break;
                    case "engineers":
                        foreach (var e in v.AsObject())
                        {
                            var info = e.Value.AsObject();
                            s.Engineers.Add(new Engineer
                            {
                                Name = e.Key,
                                Phone = info.ContainsKey("phone") ? info["phone"].GetValue<string>() : "",
                                Email = info.ContainsKey("email") ? info["email"].GetValue<string>() : "",
                            });
                        }
                        break;
                    case "partCatalog":
                        foreach (var e in v.AsObject()) s.PartCatalog[e.Key] = e.Value.GetValue<string>();
                        break;
                    default:
                        throw new InvalidOperationException("unknown setting " + kv.Key);
                }
            }
            return s;
        }

        private static JsonObject Fields(Dictionary<string, string> f)
        {
            var o = new JsonObject();
            foreach (var kv in f) o[kv.Key] = kv.Value;
            return o;
        }

        private static JsonNode Subject(SubjectInfo s)
        {
            if (s == null) return null;
            return new JsonObject
            {
                ["modality"] = s.Modality,
                ["callType"] = s.CallType,
                ["hospital"] = s.Hospital,
                ["dnCount"] = s.DnCount,
                ["orderCount"] = s.OrderCount,
            };
        }

        private static JsonArray Parts(List<Part> parts)
        {
            return new JsonArray(parts.Select(p => (JsonNode)new JsonObject { ["partNo"] = p.PartNo, ["desc"] = p.Desc, ["qty"] = p.Qty }).ToArray());
        }
    }
}
