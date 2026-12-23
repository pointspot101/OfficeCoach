using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace OfficeCoach
{
    /// <summary>엑셀 채점. 결과 숫자만 보지 않고, 요구한 함수·참조 범위·규칙·위치가 맞는지 확인하고 다시 볼 곳을 알려 준다</summary>
    public static class Grade
    {
        static readonly Regex Str = new Regex("\"[^\"]*\""), Ref = new Regex(@"(?<![A-Z0-9_.])\$?([A-Z]{1,2})\$?(\d{1,5})(?::\$?([A-Z]{1,2})\$?(\d{1,5}))?(?![A-Z0-9(_])"), ColRef = new Regex(@"(?<![A-Z0-9_.])\$?([A-Z]{1,2}):\$?([A-Z]{1,2})(?![A-Z0-9])"), Fun = new Regex(@"([A-Z][A-Z0-9.]*)\("), Lit = new Regex(@"(?<![A-Z$0-9.])\d+(?:\.\d+)?%?(?![A-Z0-9:.])");
        public static int Col(string s) { int n = 0; foreach (var c in s) n = n * 26 + c - 64; return n; }
        public static string A1(int c, int r) { var s = ""; while (c > 0) { s = (char)(65 + (c - 1) % 26) + s; c = (c - 1) / 26; } return s + r; }
        public static string[] CellsOf(string range)
        {
            var p = range.Split(':'); Match a = Regex.Match(p[0], @"([A-Z]+)(\d+)"), b = Regex.Match(p[p.Length - 1], @"([A-Z]+)(\d+)"); var l = new List<string>();
            for (int r = int.Parse(a.Groups[2].Value); r <= int.Parse(b.Groups[2].Value); r++) for (int c = Col(a.Groups[1].Value); c <= Col(b.Groups[1].Value); c++) l.Add(A1(c, r)); return l.ToArray();
        }
        static string Bare(string f) { return Str.Replace(f.ToUpperInvariant().Replace("_XLFN.", "").Replace(" ", ""), "\"\""); }
        static HashSet<string> Refs(string f) { var s = new HashSet<string>(); foreach (Match m in Ref.Matches(Bare(f))) { var a = m.Groups[1].Value + m.Groups[2].Value; foreach (var x in CellsOf(m.Groups[3].Success ? a + ":" + m.Groups[3].Value + m.Groups[4].Value : a)) s.Add(x); } return s; }
        static string[] Funs(string f) { return Fun.Matches(Bare(f)).Cast<Match>().Select(m => m.Groups[1].Value).Distinct().ToArray(); }
        static double[] Lits(string f) { return Lit.Matches(Ref.Replace(Bare(f), "@")).Cast<Match>().Select(m => m.Value.EndsWith("%") ? double.Parse(m.Value.TrimEnd('%'), CultureInfo.InvariantCulture) / 100 : double.Parse(m.Value, CultureInfo.InvariantCulture)).ToArray(); }
        /// <summary>채우기 핸들로 끌었을 때처럼 참조를 옮긴다</summary>
        public static string Shift(string f, int dc, int dr)
        {
            var parts = Regex.Split(f, "(\"[^\"]*\")"); for (int i = 0; i < parts.Length; i += 2) parts[i] = Regex.Replace(parts[i], @"(\$?)([A-Z])(\$?)(\d+)(?![\d(])", m => m.Groups[1].Value + (m.Groups[1].Value != "" ? m.Groups[2].Value : ((char)(m.Groups[2].Value[0] + dc)).ToString()) + m.Groups[3].Value + (m.Groups[3].Value != "" ? m.Groups[4].Value : (int.Parse(m.Groups[4].Value) + dr).ToString())); return string.Concat(parts);
        }
        static string Range(IEnumerable<string> refs)
        {
            var c = refs.Select(x => Regex.Match(x, @"([A-Z]+)(\d+)")).Select(m => new { c = Col(m.Groups[1].Value), r = int.Parse(m.Groups[2].Value) }).ToArray(); if (c.Length == 1) return A1(c[0].c, c[0].r);
            int c1 = c.Min(x => x.c), c2 = c.Max(x => x.c), r1 = c.Min(x => x.r), r2 = c.Max(x => x.r); return (c2 - c1 + 1) * (r2 - r1 + 1) == c.Length ? A1(c1, r1) + "부터 " + A1(c2, r2) : string.Join(", ", c.Select(x => A1(x.c, x.r)).ToArray());
        }
        /// <summary>수식이 맞으면 null, 아니면 어디를 다시 봐야 하는지</summary>
        public static string Formula(string cell, string f, V v, string want)
        {
            if (f == "") return ""; if (!f.StartsWith("=")) return "[" + cell + "]에 계산 결과를 직접 넣으셨어요. = 로 시작하는 수식으로 바꿔 주세요. 그래야 원래 숫자가 바뀔 때 함께 바뀝니다.";
            var miss = Funs(want).Where(x => !Funs(f).Contains(x)).ToArray(); var refs = Refs(f); var need = Refs(want);
            if (refs.Count == 0 && need.Count > 0) return "[" + cell + "]의 수식에 칸 주소가 없습니다. 숫자 대신 [" + Range(need) + "]" + H.Eul(Range(need), "을", "를") + " 넣어 주세요.";
            if (miss.Length > 0) return "[" + cell + "]에 [" + miss[0] + "] 함수를 써 주세요. 답이 같아도 이 과정에서는 이 함수를 연습합니다.";
            var b = Bare(f); foreach (Match m in ColRef.Matches(b)) { int c1 = Col(m.Groups[1].Value), c2 = Col(m.Groups[2].Value); if (Funs(want).Any(x => x == "VLOOKUP" || x.EndsWith("IF"))) foreach (var n in need) { int c = Col(Regex.Match(n, "[A-Z]+").Value); if (c >= c1 && c <= c2) refs.Add(n); } }
            var no = need.Except(refs).ToArray(); if (no.Length > 0) return "[" + cell + "]의 수식에서 [" + no[0] + "]" + H.Eul(no[0], "이", "가") + " 빠졌습니다. 필요한 칸은 [" + Range(need) + "]입니다." + (want.Contains("$") ? " 움직이면 안 되는 칸에는 $를 붙이세요." : "");
            var over = refs.Except(need).ToArray(); if (over.Length > 0) return "[" + cell + "]의 수식에 필요 없는 [" + over[0] + "]까지 들어갔습니다. 필요한 칸은 [" + Range(need) + "]입니다.";
            if (v.IsNum && Lits(f).Any(x => Math.Abs(x - v.N) < 1e-9 && Math.Abs(x) > 1) && !Lits(want).Any(x => Math.Abs(x - v.N) < 1e-9)) return "[" + cell + "]의 수식에 계산 결과 숫자가 그대로 들어 있습니다. 칸 주소로만 계산해 주세요.";
            return null;
        }
        /// <summary>한 단계 전체를 본다. null 이면 맞음, 빈 글이면 아직 하지 않은 것</summary>
        public static string Check(IXl d, string answer)
        {
            foreach (var raw in answer.Split(new[] { " ; " }, StringSplitOptions.None))
            {
                var op = raw.Trim(); int at = op.IndexOf(":="); string why;
                if (at > 0)
                {
                    var val = op.Substring(at + 2).Trim(); if (!val.StartsWith("=")) continue; var cs = CellsOf(op.Substring(0, at).Trim()); Match o = Regex.Match(cs[0], @"([A-Z]+)(\d+)");
                    foreach (var c in cs) { var m = Regex.Match(c, @"([A-Z]+)(\d+)"); why = Formula(c, d.f(c), d.v(c), Shift(val, Col(m.Groups[1].Value) - Col(o.Groups[1].Value), int.Parse(m.Groups[2].Value) - int.Parse(o.Groups[2].Value))); if (why == "") return Stray(d, c, Shift(val, Col(m.Groups[1].Value) - Col(o.Groups[1].Value), int.Parse(m.Groups[2].Value) - int.Parse(o.Groups[2].Value))); if (why != null) return why; } continue;
                }
                var w = op.Split(new[] { ' ' }, 3); var r = w.Length > 1 ? w[1] : ""; string to = r.Replace(":", "]부터 [");
                switch (w[0])
                {
                    case "cond": if (!d.condOn(r, w[2])) return d.cond ? "규칙이 다른 칸이나 다른 글자에 걸려 있습니다. [" + to + "]까지 선택하고 \"" + w[2] + "\"" + H.Eul(w[2], "을", "를") + " 넣어 주세요. 조건부 서식의 규칙 관리에서 범위를 볼 수 있습니다." : ""; break;
                    case "dv": { var l = d.dvList(r); if (l == null || Clean(l) != Clean(w[2])) return string.IsNullOrEmpty(l) ? "" : "목록의 항목이 다릅니다. [" + to + "]까지 선택하고 원본 칸에 \"" + w[2] + "\"" + H.Eul(w[2], "을", "를") + " 넣어 주세요."; break; }
                    case "freeze": if (!d.freezeTop) return d.freeze ? "다른 곳이 고정됐습니다. 틀 고정 취소를 누른 뒤 [첫 행 고정]을 골라 주세요." : ""; break;
                    case "chart": if (!d.chartOn(r)) return d.charts.Length > 0 ? "차트가 다른 칸으로 만들어졌습니다. 차트를 지우고 [" + to + "]까지 선택한 뒤 다시 넣어 주세요." : ""; break;
                    case "button": { var m = d.macro; if (m == "") return ""; if (m != "합계넣기") return "도형에 다른 매크로 [" + m + "]" + H.Eul(m, "이", "가") + " 연결됐습니다. 매크로 지정에서 [합계넣기]를 골라 주세요."; break; }
                    case "bold": foreach (var c in CellsOf(r)) if (!d.bold(c) && d.v(c).ToString() != "") return "[" + c + "]" + H.Eul(c, "이", "가") + " 아직 굵지 않습니다. [" + to + "]까지 선택해 주세요."; break;
                    case "fill": foreach (var c in CellsOf(r)) if (!d.fill(c)) return "[" + c + "]에 아직 채우기 색이 없습니다. [" + to + "]까지 선택해 주세요."; break;
                    case "center": foreach (var c in CellsOf(r)) if (!d.center(c) && d.v(c).ToString() != "") return "[" + c + "]" + H.Eul(c, "이", "가") + " 아직 가운데가 아닙니다."; break;
                    case "grid": foreach (var c in CellsOf(r)) if (!d.line(c, "bottom") && !d.line(c, "right") && d.v(c).ToString() != "") return "[" + c + "]에 테두리가 빠졌습니다. [" + to + "]까지 선택하고 모든 테두리를 넣어 주세요."; break;
                    case "nf": { var kind = w[2].Contains("%") ? "%" : w[2].Contains("#,##0") ? "#,##0" : null; if (kind == null) break; foreach (var c in CellsOf(r)) if (d.v(c).IsNum && !d.nf(c).Contains(kind)) return "[" + c + "]의 표시 형식이 아직 바뀌지 않았습니다. [" + to + "]까지 선택해 주세요."; break; }
                }
            }
            return null;
        }
        /// <summary>칸 주소와 함수는 맞는데 숫자나 계산 기호가 보기와 다른 것. 답이 틀렸을 때만 알려 준다</summary>
        static string Unlike(string cell, string f, string want)
        {
            if (!f.StartsWith("=") || Formula(cell, f, default(V), want) != null) return null; var a = Lits(f).ToList(); var no = new List<double>(); foreach (var x in Lits(want)) if (!a.Remove(x)) no.Add(x);
            if (no.Count > 0) return "[" + cell + "]의 수식에서 [" + no[0].ToString(CultureInfo.InvariantCulture) + "]" + H.Eul(no[0].ToString(CultureInfo.InvariantCulture), "이", "가") + " 빠졌거나 다릅니다. 보기의 수식과 한 글자씩 견주어 보세요.";
            Func<string, string> ops = x => new string(Bare(x.StartsWith("=+") ? "=" + x.Substring(2) : x).Where(c => "+-*/".IndexOf(c) >= 0).OrderBy(c => c).ToArray()); return ops(f) != ops(want) ? "[" + cell + "]의 수식에서 계산 기호 + - * / 가 보기와 다릅니다. 한 글자씩 견주어 보세요." : null;
        }
        /// <summary>이미 쓴 수식 가운데 틀린 첫 칸과 까닭. 없으면 null</summary>
        public static string[] Wrong(IXl d, string answer)
        {
            foreach (var raw in answer.Split(new[] { " ; " }, StringSplitOptions.None))
            {
                var op = raw.Trim(); int at = op.IndexOf(":="); if (at < 1) continue; var val = op.Substring(at + 2).Trim(); if (!val.StartsWith("=")) continue; var cs = CellsOf(op.Substring(0, at).Trim()); var o = Regex.Match(cs[0], @"([A-Z]+)(\d+)");
                foreach (var c in cs) { var f = d.f(c); if (f == "") continue; var m = Regex.Match(c, @"([A-Z]+)(\d+)"); var w = Shift(val, Col(m.Groups[1].Value) - Col(o.Groups[1].Value), int.Parse(m.Groups[2].Value) - int.Parse(o.Groups[2].Value)); var why = Formula(c, f, d.v(c), w); if (string.IsNullOrEmpty(why)) why = Unlike(c, f, w); if (!string.IsNullOrEmpty(why)) return new[] { c, why }; }
            }
            return null;
        }
        /// <summary>맞는 수식이 엉뚱한 칸에 들어갔는지 방금 쓰던 칸 둘레에서 찾는다</summary>
        static string Stray(IXl d, string cell, string want)
        {
            var m = Regex.Match(d.sel, @"^([A-Z]+)(\d+)$"); if (!m.Success) return ""; int c = Col(m.Groups[1].Value), r = int.Parse(m.Groups[2].Value);
            foreach (var a in new[] { A1(c, r), r > 1 ? A1(c, r - 1) : "", c > 1 ? A1(c - 1, r) : "" }) if (a != "" && a != cell && d.f(a).StartsWith("=") && Formula(a, d.f(a), d.v(a), want) == null) return "수식은 맞는데 [" + a + "]에 들어갔습니다. 그 칸은 지우고 [" + cell + "]에 넣어 주세요.";
            return "";
        }
        /// <summary>글자 크기는 끝났고 굵게만 남았는지</summary>
        public static bool Bold(IXl d, string[] ops) { var z = ops.FirstOrDefault(x => x.StartsWith("size ")); var b = ops.FirstOrDefault(x => x.StartsWith("bold ")); if (z == null || b == null) return false; var q = z.Split(' '); return d.size(CellsOf(q[1])[0]) >= double.Parse(q[2], CultureInfo.InvariantCulture) && !d.bold(CellsOf(b.Substring(5).Trim())[0]); }
        static string Clean(string s) { return Regex.Replace(s, @"[\s""]", "").Replace(';', ','); }
        /// <summary>과정의 모범 답안을 채점 기준으로도 쓴다</summary>
        public static Lesson[] Strict(Lesson[] all)
        {
            foreach (var l in all) foreach (var s in l.S)
                {
                    if (s.Manual || string.IsNullOrEmpty(s.A)) continue; var a = s.A; var old = s.C; s.C = (x, m) => old(x, m) && Check((IXl)x, a) == null; s.Hint = x => { var h = Check((IXl)x, a); if (!string.IsNullOrEmpty(h)) return h; var w = Wrong((IXl)x, a); return w == null ? null : w[1]; };
                }
            return all;
        }
    }
}
