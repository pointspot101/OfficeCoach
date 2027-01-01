// 나라별 서류 과정에서 쓰는 단계 묶음. "영어 || 일본어" 는 만들 때 한쪽만 남는다
using System;
using System.Linq;
using static OfficeCoach.H;
namespace OfficeCoach
{
public static partial class ExcelLessons
{
static Step Fm(string r, string f, string q, string w = null, string o = null) { var a = r + " := " + f; var c = Grade.CellsOf(r); return new Step { A = a, Q = q, W = w, O = o, T = f, At = c[0], K = c.Length == 1 ? c[0] : null, C = X(d => c.All(x => d.f(x).StartsWith("=")) && Grade.Wrong(d, a) == null) }; }
static Step Ty(string cell, string v, string q, string w = null, string o = null) { double n; bool num = double.TryParse(v, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out n); return new Step { A = cell + " := " + v, Q = q, W = w, O = o, T = v, K = cell, C = X(d => num ? d.v(cell) == n : d.v(cell) == v) }; }
static Step Pick(string a, string q, string w = null, string t = null, string at = null) { var p = a.Split(new[] { " ; " }, StringSplitOptions.None).Select(x => x.Split(new[] { " := " }, StringSplitOptions.None)).ToArray(); return new Step { A = a, Q = q, W = w, T = t, At = at, C = X(d => p.All(x => d.v(x[0]) == x[1])) }; }
static Step Day(string cell, string q, string w = null) { return new Step { A = "today " + cell, Q = q, W = w, C = X(d => IsToday(d.v(cell))) }; }
static Step Dv(string r, string items) { var p = r.Split(':'); return new Step { A = "dv " + r + " " + items, Q = string.Format("Select [{0}] to [{1}] and create a list to choose from. || [{0}] から [{1}] までを選択して、選べるリストを作ってください。", p[0], p[1]), T = items, At = "원본 칸", P = L("데이터", "데이터 유효성 검사", "제한 대상: 목록"), C = X(d => d.dv == "List") }; }
static Step Hi(string r, string t, string o = null) { var p = r.Split(':'); return new Step { A = "cond " + r + " " + t, Q = string.Format("Select [{0}] to [{1}] and give the \"{2}\" cells a color. || [{0}] から [{1}] までを選択して、\"{2}\" のセルに色が付くようにしてください。", p[0], p[1], t), O = o, T = t, At = "조건 칸", P = L("홈", "조건부 서식", "셀 강조 규칙", "텍스트 포함"), C = X(d => d.cond) }; }
static Step Fz() { return new Step { A = "freeze", Q = "Freeze the top row. || 先頭の行を固定してください。", W = "The headings stay in view however long the list gets. || 表がどれだけ長くなっても、見出しがずっと見えます。", P = L("보기", "틀 고정", "첫 행 고정"), C = X(d => d.freeze) }; }
static Step Pc(string r, bool one = true) { var p = r.Split(':'); return new Step { A = "nf " + r + (one ? " 0.0%" : " 0%"), Q = one ? string.Format("Show [{0}] to [{1}] as percentages with one decimal. || [{0}] から [{1}] までをパーセント、小数1桁で表示してください。", p[0], p[p.Length - 1]) : string.Format("Show [{0}] as a percentage. || [{0}] をパーセントで表示してください。", p[0]), P = one ? L("홈", "백분율 스타일( % )", "자릿수 늘림") : L("홈", "백분율 스타일( % )"), C = X(d => Grade.CellsOf(r).All(a => Rx(one ? @"0\.0%" : "%", d.nf(a)))) }; }
static Step Ch(string r, string w = null, string o = null) { var p = r.Split(':'); return new Step { A = "chart " + r, Q = string.Format("Select [{0}] to [{1}] and insert a column chart. || [{0}] から [{1}] までを選択して、縦棒グラフを入れてください。", p[0], p[1]), W = w, O = o, P = L("삽입", "세로 또는 가로 막대형 차트 삽입", "묶은 세로 막대형"), C = X(d => d.charts.Any(t => Rx("^Column", t))) }; }
static Step One(string r) { var p = r.Split(':'); return new Step { A = "nf " + r + " 0.0", Q = string.Format("Select [{0}] to [{1}] and show one decimal first. || [{0}] から [{1}] までを選択して、先に小数1桁の表示にしておいてください。", p[0], p[1]), W = "Click [Increase Decimal] once. The cells are empty, so nothing seems to change. If you enter the formula first, Excel treats the result as a time of day and shows 0:00. || [小数点以下の表示桁数を増やす] を1回押します。今は空欄なので見た目は変わりません。先に数式を入れると、Excel が結果を時刻とみなして 0:00 と表示します。", O = "Now the hours will appear as a number. || これで、数式を入れると時間が数字で表示されます。", P = L("홈", "자릿수 늘림 또는 자릿수 줄임"), C = X(d => Grade.CellsOf(r).All(a => Rx(@"0\.0(?!0)", d.nf(a)))) }; }
}
}
