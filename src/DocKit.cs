using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using static OfficeCoach.H;

namespace OfficeCoach
{
/// <summary>워드와 한글의 메뉴·단축키 차이를 모아 둔 곳. 과정 내용은 LessonsWord.cs, LessonsHwp.cs 에 있다</summary>
public class DocKit
{
    readonly bool W;
    public DocKit(bool word) { W = word; }
    static Func<object, object, bool> X(Func<Doc, bool> f) { return (s, m) => f((Doc)s); }
    static Action<object> Y(Action<Doc> f) { return s => f((Doc)s); }
    static string Quote(string t) { return "\"" + t + "\""; }
    static string Short(string t) { t = t.Trim(); return Quote(t.Length > 18 ? t.Substring(0, 17) + "…" : t); }

    string Leave { get { return W ? "표 아래 빈 줄을 클릭하고 입력하세요. [Ctrl + End]를 누르면 문서 맨 끝으로 갑니다." : "[Shift + Esc]로 표에서 나온 뒤 [Ctrl + PgDn], Enter를 누르고 입력하세요."; } }
    string Pick { get { return W ? "줄 앞에서 세 번 연달아 클릭하면 한 문단이 선택됩니다." : "줄 안에 커서를 두고 [F3]을 세 번 누르면 한 문단이 선택됩니다."; } }

    // ------------------------------------------------ 글 입력
    public Step Line(string t, string w = null, bool afterTable = false)
    {
        return new Step { Q = afterTable ? "표 아래에 이어서 입력하세요." : "아래 글을 그대로 입력하고 Enter를 누르세요.", T = t, At = afterTable ? "표 아래" : null, W = w ?? (afterTable ? Leave : null), M = "글자가 안내와 다릅니다. 띄어쓰기는 달라도 됩니다.", C = X(d => d.Has(t)), Hint = NearLine(t), Bad = Y(d => Add(d, t.Substring(0, t.Length - 1) + "흠")), Do = Y(d => Add(d, t)) };
    }
    public Step Lines(string q, string w, params string[] t)
    {
        return new Step { Q = q, T = string.Join("\n", t), W = w, C = X(d => t.All(d.Has)), Hint = NearLine(t), Bad = Y(d => { foreach (var x in t.Skip(1)) Add(d, x); }), Do = Y(d => { foreach (var x in t) Add(d, x); }) };
    }
    public Step LinesAfter(string q, params string[] t) { var s = Lines(q, Leave, t); s.At = "표 아래"; return s; }
    /// <summary>거의 맞게 쓴 줄이 있으면 어느 줄인지 알려 준다</summary>
    static Func<object, string> NearLine(params string[] t)
    {
        return s => { var d = (Doc)s; foreach (var x in t) { if (d.Has(x)) continue; var n = Doc.Norm(x); var p = d.Paras.Where(q => !t.Any(z => Doc.Norm(z) == Doc.Norm(q.Text))).Select(q => new { q.Text, k = Dist(Doc.Norm(q.Text), n) }).OrderBy(q => q.k).FirstOrDefault(); if (p != null && p.k <= Math.Max(1, n.Length / 4)) return Short(p.Text) + " 줄에 다른 글자가 있습니다. 보기와 한 글자씩 견주어 보세요."; } return null; };
    }
    static int Dist(string a, string b) { if (Math.Abs(a.Length - b.Length) > 12) return 99; var p = Enumerable.Range(0, b.Length + 1).ToArray(); for (int i = 1; i <= a.Length; i++) { int up = p[0]; p[0] = i; for (int j = 1; j <= b.Length; j++) { int o = p[j]; p[j] = Math.Min(Math.Min(p[j], p[j - 1]) + 1, up + (a[i - 1] == b[j - 1] ? 0 : 1)); up = o; } } return p[b.Length]; }
    static void Add(Doc d, string t) { var p = new Para { Text = t }; d.Paras.Add(p); d.Flow.Add(p); }

    // ------------------------------------------------ 글자와 문단
    public Step Size(string t, int n, string w = null)
    {
        return new Step { Q = Short(t) + " 줄을 선택하고 글자 크기를 [" + n + "]" + ("036".IndexOf((char)('0' + n % 10)) >= 0 ? "으로" : "로") + " 바꾸세요.", P = W ? L("홈", "글꼴 크기") : L("서식 도구 상자", "글자 크기"), W = w ?? Pick, C = X(d => d.P(t) != null && Near(d.P(t).Size, n)), Do = Y(d => d.P(t).Size = n) };
    }
    public Step Bold(params string[] t)
    {
        return new Step { Q = string.Join(", ", t.Select(Short)) + Eul(t.Last(), "을", "를") + " 선택하고 [Ctrl + B]로 굵게 하세요.", P = W ? L("홈", "굵게") : L("서식 도구 상자", "진하게"), W = t.Length > 1 ? "한 줄씩 선택해 차례로 해도 됩니다." : null, C = X(d => t.All(x => d.P(x) != null && d.P(x).Bold)), Do = Y(d => { foreach (var x in t) d.P(x).Bold = true; }) };
    }
    public Step Under(string t) { return new Step { Q = Short(t) + Eul(t, "을", "를") + " 선택하고 [Ctrl + U]로 밑줄을 그으세요.", P = W ? L("홈", "밑줄") : L("서식 도구 상자", "밑줄"), C = X(d => d.P(t) != null && d.P(t).Under), Do = Y(d => d.P(t).Under = true) }; }
    public Step Center(params string[] t) { return Align("Center", "가운데로 맞추세요", W ? "Ctrl + E" : "Ctrl + Shift + C", W ? "가운데 맞춤" : "가운데 정렬", t); }
    public Step Right(params string[] t) { return Align("Right", "오른쪽으로 맞추세요", W ? "Ctrl + R" : "Ctrl + Shift + R", W ? "오른쪽 맞춤" : "오른쪽 정렬", t); }
    Step Align(string a, string what, string key, string menu, string[] t)
    {
        return new Step { Q = string.Join(", ", t.Select(Short)) + " 줄에 커서를 두고 [" + key + "]로 " + what + ".", P = W ? L("홈", menu) : L("서식 도구 상자", menu), W = t.Length > 1 ? "여러 줄을 한꺼번에 선택하고 해도 됩니다." : "정렬은 문단 전체에 적용되므로 글자를 선택하지 않아도 됩니다.", C = X(d => t.All(x => d.P(x) != null && d.P(x).Align == a)), Do = Y(d => { foreach (var x in t) d.P(x).Align = a; }) };
    }
    public Step Spacing(string t, int pct)
    {
        var word = pct == 200 ? "2.0" : "1.5"; var key = pct == 200 ? "Ctrl + 2" : "Ctrl + 5";
        return new Step { Q = W ? Short(t) + " 문단에 커서를 두고 [" + key + "]로 줄 간격을 [" + word + "]로 바꾸세요." : Short(t) + " 문단에 커서를 두고 줄 간격을 [" + pct + "%]로 바꾸세요.", P = W ? L("홈", "선 및 단락 간격", word) : L("서식 도구 상자", "줄 간격", pct + "%"),
            W = W ? null : "[Alt + Shift + Z]를 누를 때마다 줄 간격이 넓어집니다.", C = X(d => d.P(t) != null && Math.Abs(d.P(t).Line - pct) < 3), Do = Y(d => d.P(t).Line = pct) };
    }
    public Step Bullets(params string[] t)
    {
        return new Step { Q = Short(t[0]) + "부터 " + Short(t.Last()) + "까지 선택하고 글머리 기호를 넣으세요.", P = W ? L("홈", "글머리 기호") : L("서식", "글머리표"), W = W ? "첫 줄 앞에서 마지막 줄 끝까지 끌면 여러 문단이 선택됩니다." : "여러 줄을 끌어 선택한 뒤 넣으세요. [Ctrl + Shift + Delete]를 눌러도 됩니다.", C = X(d => t.All(x => d.P(x) != null && d.P(x).List)), Do = Y(d => { foreach (var x in t) d.P(x).List = true; }) };
    }

    // ------------------------------------------------ 표
    public Step Table(int r, int c, string w = null)
    {
        return new Step { Q = "맨 아래 빈 줄에 [" + r + "]줄 [" + c + "]칸 표를 넣으세요.", P = W ? L("삽입", "표", c + " x " + r + " 표") : L("입력", "표", "줄 " + r + ", 칸 " + c, "만들기"),
            W = w ?? (W ? "격자에 없으면 삽입, 표, 표 삽입에서 열 개수 " + c + ", 행 개수 " + r + "을 넣으세요." : "[Ctrl + N]을 누르고 이어서 [T]를 눌러도 됩니다."), C = X(d => d.T(r, c) != null),
            Do = Y(d => { var t = new Tbl { Rows = r, Cols = c }; for (int i = 0; i < r; i++) for (int j = 0; j < c; j++) t.Cells.Add(new Cell { R = i, C = j }); d.Tables.Add(t); d.Flow.Add(t); }) };
    }
    /// <summary>row 번째 줄부터 rows 를 채운다. 칸은 | 로 나눈다</summary>
    public Step Cells(int row, string q, string w, params string[] rows)
    {
        var all = rows.SelectMany(x => x.Split('|')).Select(x => x.Trim()).Where(x => x != "").ToArray();
        return new Step { Q = q, T = string.Join("\n", rows.Select(x => string.Join(" │ ", x.Split('|').Select(y => y.Trim() == "" ? "(빈칸)" : y.Trim())))), At = "표", W = w ?? "│ 자리에서 [Tab]을 눌러 다음 칸으로 가세요.", M = null,
            C = X(d => d.Tables.Any(t => rows.Select((x, i) => RowOk(t, row + i, x)).All(x => x))), Hint = s => { var d = (Doc)s; if (d.Tables.Count == 0 || !all.All(x => d.C(x) != null)) return null; return "글자는 모두 있는데 칸 위치가 다릅니다. 보기와 같은 줄, 같은 칸에 있는지 확인해 주세요."; },
            Bad = Y(d => { var t = d.Tables.Last(); var v = rows[0].Split('|'); for (int j = 0; j < v.Length; j++) t.Cells.First(c => c.R == (row + 1) % t.Rows && c.C == j).Text = v[j].Trim(); }),
            Do = Y(d => { var t = d.Tables.Last(); for (int i = 0; i < rows.Length; i++) { var v = rows[i].Split('|'); for (int j = 0; j < v.Length; j++) if (v[j].Trim() != "") t.Cells.First(c => c.R == row + i && c.C == j).Text = v[j].Trim(); } }) };
    }
    /// <summary>요구한 줄의 요구한 칸에 들어 있는지. 합친 줄은 순서만 본다</summary>
    static bool RowOk(Tbl t, int r, string want)
    {
        var c = t.Cells.Where(x => x.R == r).OrderBy(x => x.C).Select(x => Doc.Norm(x.Text)).ToArray(); var v = want.Split('|').Select(x => x.Trim()).ToArray();
        if (c.Length == t.Cols) return v.Select((x, j) => x == "" || j < c.Length && c[j] == Doc.Norm(x)).All(x => x); int at = 0; foreach (var x in v.Where(x => x != "")) { while (at < c.Length && c[at] != Doc.Norm(x)) at++; if (at++ >= c.Length) return false; } return true;
    }
    public Step CellHead(params string[] t)
    {
        return new Step { CellText = t, Q = "제목 칸 " + string.Join(", ", t.Take(4).Select(Quote)) + (t.Length > 4 ? " 등" : "") + Eul(t.Length > 4 ? "등" : t.Last(), "을", "를") + " 굵게, 가운데로 맞추세요.",
            P = W ? L("Ctrl + B", "Ctrl + E") : L("F5로 칸 선택", "Ctrl + B", "Ctrl + Shift + C"), W = W ? "칸을 끌어서 여러 개를 한 번에 선택하세요." : "[F5]를 두 번 누르고 방향키를 누르면 여러 칸이 선택됩니다. 떨어진 칸은 Ctrl을 누르고 클릭하세요.",
            C = X(d => t.All(x => d.C(x) != null && d.C(x).Bold && d.C(x).Align == "Center")), Do = Y(d => { foreach (var x in t) { d.C(x).Bold = true; d.C(x).Align = "Center"; } }) };
    }
    public Step CellFill(params string[] t)
    {
        return new Step { CellText = t, Q = "같은 제목 칸에 옅은 배경색을 넣으세요.", P = W ? L("테이블 디자인", "음영") : L("F5로 칸 선택", "C", "배경 탭", "면 색"), W = W ? "색은 자유입니다. 글자가 잘 보이는 옅은 색을 고르세요." : "칸을 선택한 채로 키보드의 [C]를 누르면 셀 테두리/배경 창이 열립니다. 색은 자유입니다.",
            C = X(d => t.All(x => d.C(x) != null && d.C(x).Fill)), Do = Y(d => { foreach (var x in t) d.C(x).Fill = true; }) };
    }
    /// <summary>row 줄의 from 부터 to 칸까지 합친다</summary>
    public Step Merge(int row, int from, int to, string q, string w = null)
    {
        return new Step { CellAt = new[] { row, from, to }, Q = q, P = W ? L("레이아웃(표)", "셀 병합") : L("F5로 칸 선택", "M"), W = w ?? (W ? "합칠 칸을 끌어서 선택한 뒤 누르세요." : "첫 칸에서 [F5]를 두 번 누르고, 오른쪽 방향키로 넓힌 뒤 키보드의 [M]을 누르면 합쳐집니다."), C = X(d => d.Tables.Any(t => t.Cells.Count(c => c.R == row) == t.Cols - (to - from) && t.Rows > row)), Hint = s => ((Doc)s).Tables.Any(t => t.Merged) && !((Doc)s).Tables.Any(t => t.Cells.Count(c => c.R == row) == t.Cols - (to - from)) ? "다른 칸이 합쳐졌습니다. [Ctrl + Z]로 되돌리고 " + (row + 1) + "번째 줄을 합쳐 주세요." : null,
            Do = Y(d => { var t = d.Tables.Last(); var k = t.Cells.First(c => c.R == row && c.C == from); k.Text = string.Join("", t.Cells.Where(c => c.R == row && c.C >= from && c.C <= to).Select(c => c.Text)); t.Cells.RemoveAll(c => c.R == row && c.C > from && c.C <= to); k.CS = to - from + 1; }) };
    }
    static bool Hit(Cell c, string digits) { return Regex.Replace(c.Text, @"\D", "") == digits && !c.Text.Contains("-"); }
    public Step AddRow(int rows, int cols)
    {
        return new Step { Q = "표에 줄을 하나 더 추가하세요.", P = W ? L("레이아웃(표)", "아래에 삽입") : L("Ctrl + Enter"), W = W ? "표의 마지막 칸에서 [Tab]을 눌러도 줄이 늘어납니다." : "표 안에 커서를 두고 누르면 아래에 줄이 생깁니다.", C = X(d => d.T(rows + 1, cols) != null),
            Do = Y(d => { var t = d.Tables.Last(); for (int j = 0; j < t.Cols; j++) t.Cells.Add(new Cell { R = t.Rows, C = j }); t.Rows++; }) };
    }
    public Step Sum(int row, int col, string sum, string label)
    {
        var digits = Regex.Replace(sum, @"\D", "");
        return new Step { CellAt = new[] { row, col, col }, Q = W ? Quote(label) + " 칸을 클릭하고 표 수식으로 합계를 넣으세요." : "더할 숫자와 " + Quote(label) + " 칸까지 [F5]로 선택하고 [Ctrl + Shift + S]를 누르세요.", P = W ? L("레이아웃(표)", "수식", "확인") : L("표 레이아웃", "계산식", "블록 합계"), T = W ? "=SUM(ABOVE)" : null, At = W ? "수식 칸" : null,
            W = W ? "위쪽 숫자를 모두 더하라는 뜻입니다. 숫자를 고친 뒤에는 결과를 클릭하고 F9를 눌러야 다시 계산됩니다." : "맨 위 숫자 칸에서 [F5]를 두 번 누르고, 아래 방향키로 합계 칸까지 넓히세요. 블록의 마지막 빈칸에 합계가 들어갑니다.", C = X(d => d.Tables.Any(t => t.Cells.Any(c => c.R == row && c.Calc && Hit(c, digits)))),
            Soft = W ? (Func<object, bool>)null : s => ((Doc)s).Tables.Any(t => t.Cells.Any(c => c.R == row && Hit(c, digits))), SoftText = "합계 기능으로 넣었어요",
            Hint = s => { var c = ((Doc)s).Tables.SelectMany(t => t.Cells).FirstOrDefault(x => Hit(x, digits)); if (c == null) return null; return c.R != row ? "합계가 다른 줄에 들어갔습니다. " + Quote(label) + " 칸에 넣어 주세요." : W ? "숫자를 직접 넣으셨습니다. 지우고 [수식]으로 넣어 주세요. 그래야 숫자가 바뀔 때 다시 계산할 수 있습니다." : "숫자는 맞습니다. 직접 쳤다면 지우고 [Ctrl + Shift + S]로 다시 넣어 주세요."; },
            Bad = Y(d => d.Tables.Last().Cells.First(c => c.R == row && c.C == col).Text = sum),
            Do = Y(d => { var c = d.Tables.Last().Cells.First(x => x.R == row && x.C == col); c.Text = sum; c.Calc = true; }) };
    }

    // ------------------------------------------------ 쪽
    public Step PageNum() { return new Step { Q = "쪽 번호를 넣으세요.", P = W ? L("삽입", "페이지 번호", "아래쪽", "일반 번호 2") : L("쪽", "쪽 번호 매기기", "넣기"), W = W ? "넣은 뒤 [머리글/바닥글 닫기]를 누르거나 본문을 두 번 클릭하면 돌아옵니다." : "[Ctrl + N]을 누르고 이어서 [P]를 눌러도 됩니다.", C = X(d => d.PageNum), Do = Y(d => d.PageNum = true) }; }
    public Step Header(string t) { return new Step { Q = (W ? "머리글" : "머리말") + "에 아래 글을 넣으세요.", T = t, At = W ? "머리글" : "머리말", P = W ? L("삽입", "머리글", "비어 있음") : L("쪽", "머리말", "모양 없음"), W = W ? "종이 맨 위를 두 번 클릭해도 됩니다. 다 쓰면 본문을 두 번 클릭해 나오세요." : "[Ctrl + N]을 누르고 이어서 [H]를 눌러도 됩니다. 다 쓰면 [Shift + Esc]로 나오세요.", C = X(d => Doc.Norm(d.Header).Contains(Doc.Norm(t))), Do = Y(d => d.Header = t) }; }
    public Step Landscape() { return new Step { Q = "용지를 가로로 바꾸세요.", P = W ? L("레이아웃", "용지 방향", "가로") : L("F7", "용지 방향: 가로", "설정"), C = X(d => d.Landscape), Do = Y(d => d.Landscape = true) }; }
    public Step Margin(int mm) { return new Step { Q = "왼쪽 여백을 [" + mm + "mm]로 바꾸세요. 오른쪽도 같게 맞추세요.", P = W ? L("레이아웃", "여백", "사용자 지정 여백") : L("F7", "용지 여백", "설정"), T = W ? (mm / 10.0).ToString("0.##") + "cm" : mm + "mm", At = "왼쪽 여백 칸", C = X(d => Math.Abs(d.MarginL - mm) < 0.8), Do = Y(d => d.MarginL = mm) }; }
    public Step Break(string before) { return new Step { Q = Short(before) + " 글자 바로 앞을 클릭하고 [Ctrl + Enter]를 누르세요.", W = "Enter를 여러 번 치는 것보다 정확합니다. 앞쪽 내용이 늘어도 항상 새 쪽에서 시작합니다.", P = W ? L("또는 삽입", "페이지 나누기") : L("또는 쪽", "쪽 나누기"), C = X(d => d.P(before) != null && d.P(before).Break), Do = Y(d => d.P(before).Break = true) }; }
    public Step Replace(string a, string b, params string[] results) { return new Step { Q = "[Ctrl + H]로 \"" + a + "\"" + Eul(a, "을", "를") + " 모두 [" + b + "]" + Eul(b, "으로", "로").Replace("으로으로", "으로") + " 바꾸세요.", T = b, At = W ? "바꿀 내용 칸" : "바꿀 내용 칸", P = W ? L("또는 홈", "바꾸기", "모두 바꾸기") : L("또는 편집", "찾아 바꾸기", "모두 바꾸기"), C = X(d => results.All(d.Has)), Do = Y(d => { foreach (var p in d.Paras) p.Text = p.Text.Replace(a, b); }), O = "여러 곳이 한 번에 바뀌었습니다." }; }
    public Step Print() { return new Step { Q = "[Ctrl + P]로 인쇄 모양을 확인하세요.", W = "한 쪽에 들어가는지, 표가 잘리지 않는지 보면 됩니다. Esc로 나온 뒤 아래 버튼을 누르세요.", Manual = true }; }
    public Step Save(string name) { return new Step { Q = "[" + (W ? "Ctrl + S" : "Alt + S") + "]로 저장해 보세요.", T = name, At = "파일 이름", W = "날짜와 제목을 파일 이름에 넣으면 나중에 찾기 쉽습니다. 어느 폴더에 저장하는지 함께 봐 두세요.", C = X(d => Named(d, name)), Hint = s => ((Doc)s).File != "" && !Named((Doc)s, name) ? "저장은 됐는데 이름이 다릅니다. 지금 이름은 " + Quote(((Doc)s).File) + "입니다. 다른 이름으로 저장해 보세요." : null, Soft = s => ((Doc)s).File != "", SoftText = "저장했어요", Do = Y(d => d.File = name + ".x") }; }
    static bool Named(Doc d, string n) { return Doc.Norm(d.File).Contains(Doc.Norm(n)); }
    public Step SaveAs(string name) { var s = Save(name); s.Q = "[" + (W ? "F12" : "Alt + V") + "]를 눌러 다른 이름으로 저장하세요."; s.W = "원래 파일은 그대로 남고, 고친 문서가 새 파일이 됩니다."; s.P = W ? L("또는 파일", "다른 이름으로 저장") : L("또는 파일", "다른 이름으로 저장하기"); return s; }
    public Step Reopen() { return new Step { Q = "문서를 닫고, 저장한 파일을 찾아 다시 열어 보세요.", W = "[문서] 폴더나 [파일] 메뉴의 최근 문서에서 찾을 수 있습니다. 안내 창이 닫히면 다시 열어 이 과정의 마지막 단계로 오세요. 찾았으면 아래 버튼을 누르세요.", Manual = true }; }
    public Step Copy(string t) { return new Step { Q = Short(t) + " 줄을 선택해 [Ctrl + C]로 복사하고, 맨 아래 빈 줄에 [Ctrl + V]로 붙여 넣으세요.", W = Pick + " Ctrl을 누른 채 C를 한 번 누르면 복사됩니다. 화면은 바뀌지 않습니다.", C = X(d => d.Paras.Count(p => Doc.Norm(p.Text) == Doc.Norm(t)) >= 2), Do = Y(d => Add(d, t)) }; }
    public Step Change(string from, string to, string w = null) { return new Step { Q = Short(from) + " 줄을 아래처럼 고치세요.", T = to, W = w ?? "바뀐 부분만 지우고 다시 치면 됩니다. 새 줄을 만들지 마세요.", C = X(d => d.Has(to) && !d.Has(from)), Hint = s => ((Doc)s).Has(to) && ((Doc)s).Has(from) ? "새 줄이 생기고 예전 줄이 남아 있습니다. 예전 줄은 지워 주세요." : null, Bad = Y(d => Add(d, to)), Do = Y(d => d.P(from).Text = to) }; }
    public Lesson MeetingNotice() { string t = "12월 정기 회의 안내", a = "일시: 2026년 12월 28일(월) 오전 10시", b = "장소: 3층 회의실", c = "준비물: 부서별 내년 예산안";
        return Make("서류 양식", "회의 안내문", "메일로 보내기 전에 파일 이름, 날짜, 첨부 파일을 한 번 더 확인하세요.", Line(t, null), Lines("안내 내용을 입력하세요.", null, "다음과 같이 정기 회의를 엽니다.", a, b, c), Center(t), Size(t, 22), Bold(t), Bullets(a, b, c), Change(b, "장소: 5층 대회의실", "장소가 바뀌었다는 연락을 받았습니다. 바뀐 부분만 고치세요."), SaveAs("회의 안내문")); }
    /// <summary>8주차 종합 과제. 메뉴와 순서를 알려 주지 않는다</summary>
    public Lesson SoloNotice() { string t = "봄맞이 걷기 모임 안내", a = "일시: 2027년 4월 10일(토) 오전 9시", b = "장소: 가나공원 정문"; var l = Make("혼자 하는 과제", "혼자 만드는 행사 안내문", "막혔던 부분은 숫자와 이름을 바꿔 한 번 더 해 보세요.",
        Lines("제목, 일시, 장소, 준비물을 한 줄씩 쓰세요.", null, t, a, b, "준비물: 편한 신발과 물"), Center(t), Size(t, 24), Bold(t), Bullets(a, b), Table(3, 2), Cells(0, "모임 순서를 표로 쓰세요.", null, "시간|내용", "09:00|준비 운동", "09:20|공원 두 바퀴"), CellHead("시간", "내용"), Change(a, "일시: 2027년 4월 17일(토) 오전 9시", "행사 날짜가 한 주 미뤄졌습니다."), SaveAs("걷기 모임 안내문"), Reopen()); l.Form = l.Solo = true; return l; }

    public static Lesson Make(string u, string n, string e, params Step[] s) { return new Lesson { U = u, N = n, E = e, S = s, Form = u == "서류 양식" }; }

    /// <summary>두 프로그램에 공통인 기초 과정. 메뉴와 단축키는 프로그램에 맞게 나온다</summary>
    public Lesson[] Basics()
    {
        string p1 = "안녕하세요. 총무팀 김하늘입니다.", p2 = "다음 주 비품 점검 일정을 알려드립니다.", p3 = "점검 시간에는 자리를 비워 주세요.";
        return new[] {
        Make("컴퓨터 첫걸음", "한 줄 쓰고 저장하기", "문서 열기, 입력, 저장, 다시 열기. 이 네 가지를 혼자 할 수 있으면 나머지는 연습입니다.",
            Line("안녕하세요. 반갑습니다.", "글자가 들어갈 곳에서 깜박이는 막대를 커서라고 합니다. 빈 종이를 한 번 클릭하고 치세요."), Line("Hello", "키보드의 [한/영] 키를 한 번 누르면 영어가 나옵니다. 다시 누르면 한글로 돌아옵니다. 첫 글자는 Shift를 누른 채 치세요."),
            Copy("안녕하세요. 반갑습니다."), Bold("Hello"), Save("첫걸음 연습"), Reopen()),
        Make("기초", "글 입력과 꾸미기", "글을 먼저 다 쓰고, 꾸미기는 나중에. 이 순서가 가장 빠릅니다.",
            Line("비품 점검 안내", "제목부터 씁니다. 크기와 정렬은 나중에 바꾸니 지금은 글만 치세요."),
            Lines("이어서 세 줄을 입력하세요.", "한 줄이 끝날 때마다 Enter를 누르세요.", p1, p2, p3),
            Center("비품 점검 안내"), Size("비품 점검 안내", 20), Bold("비품 점검 안내"), Under(p3)),
        Make("기초", "문단 다듬기", "정렬, 줄 간격, 글머리 기호는 모두 문단에 적용됩니다.",
            Line("준비물", null), Lines("준비물 세 가지를 한 줄에 하나씩 입력하세요.", null, "신분증", "노트북과 충전기", "회의 자료 3부"),
            Bullets("신분증", "노트북과 충전기", "회의 자료 3부"), Size("준비물", 16), Bold("준비물"), Spacing("준비물", 200)),
        Make("기초", "표 만들기", "표는 줄과 칸을 정해 넣고, Tab으로 옮겨 가며 채웁니다.",
            Line("비품 신청 목록", null), Table(3, 3), Cells(0, "첫 줄에 제목을 입력하세요.", null, "품명|수량|사유"), Cells(1, "나머지 두 줄을 채우세요.", null, "마우스|2|고장", "모니터 받침대|1|신규 입사"),
            AddRow(3, 3), Cells(3, "새로 생긴 줄을 채우세요.", null, "키보드|1|교체"), CellHead("품명", "수량", "사유"), CellFill("품명", "수량", "사유")),
        Make("기초", "칸 합치기와 합계", "합계 줄은 칸을 합쳐 두면 읽기 쉽습니다.",
            Table(4, 3), Cells(0, "표를 채우세요.", null, "품명|수량|금액", "마우스|2|30,000", "키보드|1|45,000", "합계"), Sum(3, 2, "75,000", "합계 줄의 마지막"),
            Merge(3, 0, 1, "\"합계\" 칸과 바로 오른쪽 빈칸을 합치세요."), CellHead("품명", "수량", "금액")),
        Make("기초", "쪽 꾸미기", "쪽 번호와 머리말은 한 번만 넣으면 모든 쪽에 나옵니다.",
            Lines("두 줄을 입력하세요.", null, "1장 현황", "2장 계획"), Break("2장 계획"), PageNum(), Header("내부 검토용"), Margin(25)),
        Make("단축키", "빠르게 고치기", W ? "Ctrl + H 바꾸기, Ctrl + Z 되돌리기, F4 방금 한 일 반복. 세 개를 먼저 익히세요." : "Ctrl + H 바꾸기, Ctrl + Z 되돌리기, F3 블록 선택. 세 개를 먼저 익히세요.",
            Lines("세 줄을 입력하세요.", null, "영업1팀 회의는 월요일입니다.", "영업1팀 자료는 공유 폴더에 있습니다.", "총무팀 회의는 화요일입니다."),
            Replace("영업1팀", "국내영업팀", "국내영업팀 회의는 월요일입니다.", "국내영업팀 자료는 공유 폴더에 있습니다."),
            Bold("총무팀 회의는 화요일입니다."), Right("총무팀 회의는 화요일입니다."), Save("회의 일정")) };
    }
}
}
