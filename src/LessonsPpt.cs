// 파워포인트 과정
using System;
using System.Linq;
using static OfficeCoach.H;

namespace OfficeCoach
{
public static class PptLessons
{
    static Func<object, object, bool> X(Func<Ppt, bool> f) { return (s, m) => f((Ppt)s); }
    static Action<object> Y(Action<Ppt> f) { return s => f((Ppt)s); }
    static int uid = 1000;
    static Shp Put(Ppt d, int slide, string kind, string text, double x, double y, double w, double h)
    {
        var s = new Shp { Id = "n" + uid++, Kind = kind, Text = text, L = x, T = y, W = w, H = h, Size = 18, Color = "1" };
        d.Now.Slides[slide - 1].Shapes.Add(s); return s;
    }
    static Lesson Basic(string n, string e, params Step[] s) { return new Lesson { U = "기초", N = n, E = e, S = s }; }
    static Lesson Form(string n, string e, params Step[] s) { return new Lesson { U = "서류 양식", N = n, E = e, S = s, Form = true }; }

    /// <summary>요구한 슬라이드에 그 글이 있는지</summary>
    static bool On(Ppt d, int n, string t) { var x = Doc.Norm(t); return d.Now.Slides.Count >= n && d.Now.Slides[n - 1].Shapes.Any(s => Doc.Norm(s.Text).Contains(x) || s.Text.Replace("\v", "\r").Split('\r', '\n').Any(l => Doc.Norm(l) == x)); }
    static Func<object, string> Else(int n, params string[] t) { return s => { var d = (Ppt)s; return t.All(x => d.Has(x).Any()) && !t.All(x => On(d, n, x)) ? "다른 슬라이드에 입력했습니다. 왼쪽 목록에서 " + n + "번째 슬라이드를 눌러 주세요." : null; }; }
    // ------------------------------------------------ 자주 쓰는 단계
    static Step Cover(string title, string sub) { return new Step { Q = "첫 슬라이드의 제목과 부제목 칸에 입력하세요.", T = title + "\n" + sub, At = "제목, 부제목 칸", W = "칸을 클릭하고 바로 치면 됩니다. 다 쳤으면 빈 곳을 클릭하세요.", C = X(d => On(d, 1, title) && On(d, 1, sub)), Hint = Else(1, title, sub), Do = Y(d => { Put(d, 1, "Placeholder", title, 80, 170, 800, 90).Size = 44; Put(d, 1, "Placeholder", sub, 80, 280, 800, 50).Size = 22; }) }; }
    static Step Slide(int n, string layout) { return new Step { Q = n + "번째 슬라이드를 추가하세요.", P = L("홈", "새 슬라이드", layout), W = "[Ctrl + M]을 눌러도 됩니다. 모양은 홈, 레이아웃에서 바꿀 수 있습니다.", C = X(d => d.Now.Slides.Count >= n), Do = Y(d => d.Now.Slides.Add(new Sld { Id = "s" + uid++, Layout = 2 })) }; }
    static Step Head(int n, string t) { return new Step { Q = n + "번째 슬라이드 제목을 입력하세요.", T = t, At = "제목 칸", C = X(d => On(d, n, t)), Hint = Else(n, t), Bad = Y(d => Put(d, 1, "Placeholder", t, 50, 30, 860, 60)), Do = Y(d => Put(d, n, "Placeholder", t, 50, 30, 860, 60).Size = 32) }; }
    static Step Body(int n, params string[] t) { return new Step { Q = "내용 칸에 한 줄씩 입력하세요.", T = string.Join("\n", t), At = "내용 칸", W = "Enter를 누르면 글머리 기호가 자동으로 이어집니다.", C = X(d => t.All(x => On(d, n, x))), Hint = Else(n, t), Bad = Y(d => Put(d, 1, "Placeholder", string.Join("\r", t), 50, 120, 860, 340)), Do = Y(d => Put(d, n, "Placeholder", string.Join("\r", t), 50, 120, 860, 340).Size = 24) }; }
    static Step Sz(string t, int n) { return new Step { Q = "\"" + t + "\" 글자를 선택하고 크기를 [" + n + "]" + Eul(n.ToString(), "으로", "로") + " 바꾸세요.", P = L("홈", "글꼴 크기"), W = "글상자 테두리를 클릭하면 안의 글자가 한꺼번에 바뀝니다.", C = X(d => d.Has(t).Any(s => Near(s.Size, n))), Do = Y(d => d.Has(t).First().Size = n) }; }
    static Step Bd(string t) { return new Step { Q = "\"" + t + "\" 글자를 [Ctrl + B]로 굵게 하세요.", P = L("홈", "굵게"), C = X(d => d.Has(t).Any(s => s.Bold)), Do = Y(d => d.Has(t).First().Bold = true) }; }
    static Step Tb(int n, int r, int c) { return new Step { Q = "[" + r + "]줄 [" + c + "]칸 표를 넣으세요.", P = L("삽입", "표", c + " x " + r + " 표"), W = "내용 칸 가운데의 표 그림을 클릭해도 됩니다.", C = X(d => d.Now.Slides.Count >= n && d.Now.Slides[n - 1].Shapes.Any(s => s.Kind == "Table" && s.Rows == r && s.Cols == c)), Hint = s => ((Ppt)s).Added.Any(x => x.Kind == "Table" && x.Rows == r && x.Cols == c) ? "표가 다른 슬라이드에 들어갔습니다. " + n + "번째 슬라이드에 넣어 주세요." : null, Do = Y(d => { var t = Put(d, n, "Table", "", 50, 120, 860, r * 50); t.Rows = r; t.Cols = c; for (int i = 0; i < r * c; i++) t.Cells.Add(""); }) }; }
    static Step Tc(string q, params string[] rows)
    {
        var all = rows.SelectMany(x => x.Split('|')).Select(x => x.Trim()).Where(x => x != "").ToArray();
        return new Step { Q = q, T = string.Join("\n", rows.Select(x => x.Replace("|", " │ "))), At = "표", W = "│ 자리에서 [Tab]을 눌러 다음 칸으로 가세요.", C = X(d => { var have = d.All.Where(s => s.Kind == "Table").SelectMany(s => s.Cells).Select(Doc.Norm).ToList(); return all.All(x => have.Contains(Doc.Norm(x))); }),
            Do = Y(d => { var t = d.All.Last(s => s.Kind == "Table"); int at = t.Cells.TakeWhile(x => x != "").Count(); foreach (var x in rows.SelectMany(r => r.Split('|'))) t.Cells[at++] = x.Trim(); }) };
    }
    static Step Bx(string q, int n, string shape, string w = null, params string[] path) { return new Step { Q = q, P = path.Length > 0 ? path : L("삽입", "도형", shape), W = w, Start = s => ((Ppt)s).Boxes.Count(), C = (s, m) => ((Ppt)s).Boxes.Count() >= n }; }
    static Step Boxes(int slide, string q, string shape, int n, double[][] xy, string w = null)
    {
        var st = Bx(q, n, shape, w ?? "하나를 그린 뒤 선택한 채로 [Ctrl + D]를 누르면 똑같은 도형이 복제됩니다.");
        st.Do = Y(d => { int k = d.Boxes.Count(); foreach (var p in xy) if (k++ < n) Put(d, slide, "Shape", "", p[0], p[1], p[2], p[3]); }); return st;
    }
    static Step Bt(string q, params string[] t) { return new Step { Q = q, T = string.Join("\n", t), At = "도형 안", W = "도형을 클릭하고 바로 치면 안에 글자가 들어갑니다.", C = X(d => t.All(x => d.Boxes.Any(s => Doc.Norm(s.Text).Contains(Doc.Norm(x))))), Do = Y(d => { foreach (var x in t) d.Boxes.First(s => s.Text == "").Text = x; }) }; }
    static Step Top(int n, string q) { return new Step { Q = q, P = L("도형 서식", "맞춤", "위쪽 맞춤"), W = "Shift를 누른 채 차례로 클릭하거나, 도형을 모두 감싸게 끌면 함께 선택됩니다. 이미 줄이 맞으면 바로 넘어갑니다.", C = X(d => d.Boxes.GroupBy(b => Math.Round(b.T)).Any(g => g.Count() >= n && g.Select(b => Math.Round(b.L)).Distinct().Count() >= n)), Do = Y(d => { }) }; }
    static Step Paint(string q) { return new Step { Q = q, P = L("도형 서식", "도형 채우기"), W = "강조할 하나만 진한 색으로 두면 눈길이 먼저 갑니다.", C = X(d => d.Boxes.Select(b => b.Color).Distinct().Count() >= 2), Do = Y(d => d.Boxes.First().Color = "2") }; }
    static Step Conn(int slide, int n, string q, double[][] xy) { return new Step { Q = q, P = L("삽입", "도형", "선", "꺾인 연결선"), W = "도형 가장자리의 점에서 시작해 다른 도형의 점까지 끌면, 도형을 옮겨도 선이 따라갑니다.", C = X(d => d.Added.Count(s => s.Kind == "Line") >= n), Do = Y(d => { foreach (var p in xy) Put(d, slide, "Line", "", p[0], p[1], p[2], p[3]); }) }; }
    static Step Chart(int slide, string kind, string menu, string w) { return new Step { Q = menu + " 차트를 넣으세요.", P = L("삽입", "차트", menu, "확인"), W = w, C = X(d => d.Now.Slides.Count >= slide && d.Now.Slides[slide - 1].Shapes.Any(s => s.Kind == "Chart" && s.ChartKind.StartsWith(kind))), Hint = s => ((Ppt)s).Added.Any(x => x.Kind == "Chart") ? "차트의 종류나 슬라이드가 다릅니다. " + slide + "번째 슬라이드에 " + menu + " 차트를 넣어 주세요." : null, Do = Y(d => Put(d, slide, "Chart", "", 50, 110, 860, 360).ChartKind = kind) }; }
    static Step Theme() { return new Step { Q = "마음에 드는 테마를 하나 고르세요.", P = L("디자인", "테마"), W = "색과 글꼴이 모든 슬라이드에 한꺼번에 적용됩니다. 업무용은 흰 바탕이 무난합니다.", Start = s => ((Ppt)s).Now.Theme, C = (s, m) => ((Ppt)s).Now.Theme != (string)m, Do = Y(d => d.Now.Theme += "2") }; }
    static Step Num() { return new Step { Q = "슬라이드 번호를 넣으세요.", P = L("삽입", "슬라이드 번호", "슬라이드 번호 체크", "모두 적용"), C = X(d => d.Now.Slides.Count(s => s.Num) >= Math.Max(1, d.Now.Slides.Count - 1)), Do = Y(d => d.Now.Slides.ForEach(s => s.Num = true)) }; }
    static Step Trans() { return new Step { Q = "모든 슬라이드에 같은 전환 효과를 넣으세요.", P = L("전환", "밝기 변화", "모두 적용"), W = "효과는 하나로 통일하는 것이 보기 좋습니다.", C = X(d => d.Now.Slides.All(s => s.Trans != 0)), Do = Y(d => d.Now.Slides.ForEach(s => s.Trans = 1)) }; }
    static Step Note(string t) { return new Step { Q = "아래쪽 [슬라이드 노트]에 발표할 말을 적으세요.", T = t, At = "슬라이드 노트", P = L("보기", "슬라이드 노트"), W = "발표자에게만 보이고 청중 화면에는 나오지 않습니다.", C = X(d => d.Now.Slides.Any(s => Doc.Norm(s.Notes).Contains(Doc.Norm(t)))), Do = Y(d => d.Now.Slides.Last().Notes = t) }; }
    static Step Show() { return new Step { Q = "[F5]로 발표 화면을 열어 넘겨 본 뒤 [Esc]로 나오세요.", P = L("슬라이드 쇼", "처음부터"), W = "노트북은 Fn + F5일 수 있습니다. 해 본 뒤 아래 버튼을 눌러 주세요.", Manual = true }; }

    public static readonly Lesson[] All = {
    Basic("슬라이드와 글자", "클릭해서 치고, 선택해서 꾸미기. 모든 글자에 같은 방법을 씁니다.",
        Slide(2, "제목 및 내용"), Head(2, "우리 동네 카페"), Sz("우리 동네 카페", 54), Bd("우리 동네 카페")),
    Basic("도형", "하나를 제대로 만들고, 복제하고, 맞춤. 깔끔한 도식의 기본입니다.",
        Boxes(1, "직사각형 도형을 하나 넣으세요.", "직사각형", 1, new[] { new double[] { 100, 200, 180, 90 } }, "원하는 자리에서 대각선으로 끌면 그려집니다."), Bt("도형을 선택한 채로 [1단계]라고 입력하세요.", "1단계"),
        new Step { Q = "도형의 채우기 색을 다른 색으로 바꾸세요.", P = L("도형 서식", "도형 채우기"), Start = s => ((Ppt)s).Boxes.Select(b => b.Id + "/" + b.Color).ToArray(), C = (s, m) => ((Ppt)s).Boxes.Any(b => ((string[])m).Any(x => x.StartsWith(b.Id + "/")) && !((string[])m).Contains(b.Id + "/" + b.Color)), Do = Y(d => d.Boxes.First().Color = "9") },
        new Step { Q = "도형을 선택하고 [Ctrl + D]로 복제하세요.", W = "새로 그리지 않고 복제하면 크기와 색이 똑같습니다.", Start = s => ((Ppt)s).Boxes.Count(), C = (s, m) => ((Ppt)s).Boxes.Count() > (int)m, Do = Y(d => Put(d, 1, "Shape", "1단계", 320, 215, 180, 90)) },
        new Step { Q = "두 도형을 Shift를 누른 채 클릭해 함께 선택하고, 위쪽 맞춤을 하세요.", P = L("도형 서식", "맞춤", "위쪽 맞춤"), W = "두 도형이 겹치면 먼저 옆으로 떼어 놓으세요.", C = X(d => { var b = d.Boxes.ToArray(); return b.Where((x, i) => b.Where((y, j) => j > i && Math.Abs(x.T - y.T) < 1 && Math.Abs(x.L - y.L) > 10).Any()).Any(); }), Do = Y(d => d.Boxes.Last().T = d.Boxes.First().T), O = "높이가 정확히 같아졌습니다." }),
    Basic("표", "표는 처음부터 완벽할 필요가 없습니다. 행과 열은 언제든 늘릴 수 있습니다.",
        Tb(1, 3, 3), Tc("표의 첫 줄을 채우세요.", "메뉴|가격|비고"),
        new Step { Q = "표에 행을 하나 더 추가하세요.", P = L("레이아웃(표)", "아래에 삽입"), W = "표의 마지막 칸에서 Tab을 눌러도 행이 늘어납니다.", C = X(d => d.Added.Any(s => s.Kind == "Table" && s.Rows > 3)), Do = Y(d => d.Added.First(s => s.Kind == "Table").Rows = 4) }),
    Basic("순서 정리와 발표", "복제, 끌어서 이동, 삭제. 순서는 왼쪽 목록에서 모두 정리합니다.",
        new Step { Q = "왼쪽 목록에서 슬라이드를 하나 클릭하고 [Ctrl + D]로 복제하세요.", C = X(d => d.Now.Slides.Count > d.Base.Slides.Count), Do = Y(d => d.Now.Slides.Add(new Sld { Id = "s" + uid++ })) },
        new Step { Q = "왼쪽 목록에서 슬라이드 하나를 끌어 순서를 바꾸세요.", Start = s => ((Ppt)s).Now.Slides.Select(x => x.Id).ToArray(), C = (s, m) => { var n = ((Ppt)s).Now.Slides.Select(x => x.Id).ToArray(); var o = (string[])m; return n.Length >= o.Length && !n.Where(o.Contains).SequenceEqual(o.Where(n.Contains)); }, Do = Y(d => d.Now.Slides.Reverse()) },
        new Step { Q = "필요 없는 슬라이드 하나를 클릭하고 Delete로 지우세요.", Start = s => ((Ppt)s).Now.Slides.Count, C = (s, m) => ((Ppt)s).Now.Slides.Count < (int)m, Do = Y(d => d.Now.Slides.RemoveAt(0)) }, Show()),

    Form("업무 제안서", "제안서는 문제, 해결책, 비용, 요청 순서로 짧게 끝내세요.",
        Cover("온라인 예약 도입 제안", "고객지원팀 2026년 12월"), Slide(2, "제목 및 내용"), Head(2, "지금의 문제"), Body(2, "전화 예약이 하루 평균 60건", "점심시간 통화 실패율 35%", "예약 착오로 매달 12건 불만 접수"),
        Slide(3, "제목 및 내용"), Head(3, "도입 방안 비교"), Tb(3, 3, 3), Tc("비교표를 채우세요.", "구분|직접 개발|외부 서비스", "기간|4개월|2주", "첫해 비용|2,400만 원|360만 원"),
        Slide(4, "제목 및 내용"), Head(4, "요청 사항"), Body(4, "외부 서비스 1년 사용 승인", "1월 둘째 주 시범 운영 시작"), Theme(), Num(), Show()),
    Form("주간 업무 보고", "지난주 결과, 이번 주 계획, 도움이 필요한 일. 세 가지면 충분합니다.",
        Cover("주간 업무 보고", "영업팀 12월 넷째 주"), Slide(2, "제목 및 내용"), Head(2, "지난주 결과와 이번 주 계획"), Tb(2, 4, 3), Tc("제목 줄을 채우세요.", "업무|지난주 결과|이번 주 계획"), Tc("나머지 줄을 채우세요.", "신규 거래처|3곳 방문|견적 2건 발송", "기존 거래처|재계약 5건|미수금 확인", "행사 준비|초대 명단 확정|초대장 발송"),
        Slide(3, "제목 및 내용"), Head(3, "도움이 필요한 일"), Body(3, "초대장 인쇄비 15만 원 승인", "행사 당일 지원 인력 2명"), Num(), Trans()),
    Form("조직도", "같은 직급은 같은 높이, 같은 크기로. 줄만 맞아도 조직도는 깔끔해집니다.",
        Slide(2, "제목만"), Head(2, "한빛상사 조직도"), Boxes(2, "맨 위에 직사각형을 하나 그리세요.", "직사각형", 1, new[] { new double[] { 380, 120, 200, 60 } }, "대표 자리입니다. 가운데 위쪽에 그리세요."), Bt("도형 안에 입력하세요.", "대표이사 정노을"),
        Boxes(2, "아래쪽에 같은 도형 세 개를 나란히 놓으세요.", "직사각형", 4, new[] { new double[] { 100, 300, 200, 60 }, new double[] { 380, 300, 200, 60 }, new double[] { 660, 300, 200, 60 } }), new Step { Q = "아래 세 도형에 하나씩 입력하세요.", T = "총무팀 김하늘\n영업팀 이바다\n물류팀 박구름", At = "도형 안", W = "복제한 도형에 글자가 있으면 지우고 다시 치세요.", C = X(d => L("총무팀 김하늘", "영업팀 이바다", "물류팀 박구름").All(x => d.Boxes.Any(b => Doc.Norm(b.Text).Contains(Doc.Norm(x))))), Do = Y(d => { foreach (var x in L("총무팀 김하늘", "영업팀 이바다", "물류팀 박구름")) d.Boxes.First(s => s.Text == "").Text = x; }) },
        Top(3, "아래 세 도형을 함께 선택하고 위쪽 맞춤을 하세요."), Conn(2, 3, "대표와 각 팀을 연결선 세 개로 이으세요.", new[] { new double[] { 480, 180, -280, 120 }, new double[] { 480, 180, 0, 120 }, new double[] { 480, 180, 280, 120 } }), Paint("대표 도형만 다른 색으로 바꾸세요.")),
    Form("추진 일정표", "일정표는 단계 이름, 기간, 지금 위치만 보이면 됩니다.",
        Slide(2, "제목만"), Head(2, "홈페이지 개편 일정"), Boxes(2, "오각형 화살표를 하나 그리세요.", "화살표: 오각형", 1, new[] { new double[] { 50, 180, 220, 80 } }, "삽입, 도형의 블록 화살표에 있습니다."),
        Boxes(2, "같은 도형을 복제해 네 개를 옆으로 나란히 놓으세요.", "화살표: 오각형", 4, new[] { new double[] { 270, 180, 220, 80 }, new double[] { 490, 180, 220, 80 }, new double[] { 710, 180, 220, 80 } }), Bt("도형에 하나씩 입력하세요.", "1월 기획", "2월 디자인", "3월 개발", "4월 공개"),
        Top(4, "네 도형을 함께 선택하고 위쪽 맞춤을 하세요."), new Step { Q = "그대로 선택한 채 가로 간격을 같게 하세요.", P = L("도형 서식", "맞춤", "가로 간격을 동일하게"), W = "이미 간격이 같으면 바로 넘어갑니다.", C = X(d => { var b = d.Boxes.OrderBy(s => s.L).ToArray(); if (b.Length < 4) return false; var g = b.Skip(1).Select((s, i) => s.L - b[i].L - b[i].W).ToArray(); return g.Max() - g.Min() < 1.5; }), Do = Y(d => { }) },
        Paint("지금 진행 중인 단계 하나만 진한 색으로 바꾸세요."), Tb(2, 2, 4), Tc("아래 표에 단계별 할 일을 채우세요.", "요구 정리|시안 확정|기능 개발|점검과 공개", "기획팀|디자인팀|개발팀|전체")),
    Form("매출 실적 보고", "차트 제목에는 \"월별 매출\"이 아니라 결론을 쓰세요.",
        Cover("4분기 매출 실적", "영업팀 2026년 12월"), Slide(2, "제목 및 내용"), Head(2, "11월부터 온라인이 매장을 앞질렀습니다"), Chart(2, "Column", "묶은 세로 막대형", "함께 열리는 작은 엑셀 창의 숫자를 바꾸면 차트도 바뀝니다. 창을 닫아도 차트는 남습니다."),
        Slide(3, "제목 및 내용"), Head(3, "상품별 비중"), Chart(3, "Pie", "원형", "원형 차트는 조각이 다섯 개를 넘지 않을 때만 쓰세요."), Slide(4, "제목 및 내용"), Head(4, "다음 분기 계획"), Body(4, "온라인 광고 예산 20% 확대", "매장 재고를 온라인과 함께 관리"), Num(), Note("온라인 매출이 늘어난 이유는 11월 할인 행사와 새 앱 때문입니다."), Show()),
    Form("회사 소개서", "회사 소개는 무엇을 하는 회사인지 10초 안에 보여야 합니다.",
        Cover("한빛상사를 소개합니다", "사무용품을 하루 만에 보내 드립니다"), Slide(2, "제목만"), Head(2, "우리가 잘하는 세 가지"), Boxes(2, "모서리가 둥근 사각형 세 개를 나란히 놓으세요.", "사각형: 둥근 모서리", 3, new[] { new double[] { 60, 160, 260, 200 }, new double[] { 350, 160, 260, 200 }, new double[] { 640, 160, 260, 200 } }),
        Bt("도형에 하나씩 입력하세요.", "당일 출고", "1:1 담당자", "친환경 포장"), Top(3, "세 도형을 함께 선택하고 위쪽 맞춤을 하세요."), Paint("가장 강조할 도형 하나의 색을 바꾸세요."), Slide(3, "제목 및 내용"), Head(3, "연락처"), Body(3, "전화 02-000-1234", "이메일 hello@example.com", "서울시 가나구 다라로 1"), Theme(), Trans()),
    Form("교육 자료", "한 슬라이드에 한 가지 이야기만. 글이 많으면 노트로 옮기세요.",
        Cover("신입 사원 보안 교육", "정보보호팀"), Slide(2, "제목 및 내용"), Head(2, "오늘 배울 세 가지"), Body(2, "의심스러운 메일 구별하기", "안전한 비밀번호 만들기", "사고가 났을 때 신고하기"), Slide(3, "제목 및 내용"), Head(3, "의심스러운 메일의 특징"), Tb(3, 4, 2), Tc("표를 채우세요.", "확인할 것|위험 신호", "보낸 사람|주소가 회사 주소와 조금 다름", "내용|지금 당장 하라고 재촉함", "첨부 파일|기다리지 않던 압축 파일"),
        Note("실제로 받은 메일 사례를 하나 보여 주고 어디가 이상한지 물어보세요."), Num(), Trans(), Show()),
    Form("SWOT 분석표", "네 칸을 채우는 것이 끝이 아닙니다. 강점으로 어떤 기회를 잡을지까지 말해야 합니다.",
        Slide(2, "제목만"), Head(2, "온라인 진출 SWOT 분석"), Tb(2, 2, 2), Tc("네 칸을 채우세요.", "강점: 당일 출고 가능|약점: 온라인 경험 부족", "기회: 재택근무용품 수요 증가|위협: 대형 쇼핑몰의 할인 경쟁"),
        Slide(3, "제목 및 내용"), Head(3, "그래서 무엇을 할까요"), Body(3, "당일 출고를 앞세워 재택근무 묶음 상품 출시", "첫 3개월은 외부 쇼핑몰에 입점해 경험 쌓기"), Sz("그래서 무엇을 할까요", 40), Theme(), Num()),
    Form("3장 요약 발표", "제목, 근거, 요약. 세 장이면 짧은 발표에 충분합니다.",
        Cover("우리 동네 텃밭 소개", "가나동 주민 모임"), Slide(2, "제목 및 내용"), Head(2, "올해 거둔 채소"), Tb(2, 4, 2), Tc("표를 채우세요.", "채소|수확량", "상추|32kg", "고추|18kg", "토마토|25kg"), Slide(3, "제목 및 내용"), Head(3, "한눈에 보는 요약"), Body(3, "네 가족이 75kg을 거둠", "내년에는 참여 가족을 열 곳으로 늘림"),
        new Step { Q = "왼쪽 목록에서 2번째와 3번째 슬라이드의 순서를 바꾸세요.", W = "슬라이드를 끌어서 옮깁니다. 요약을 먼저 보여 주는 순서도 좋은 방법입니다.", C = X(d => On(d, 2, "한눈에 보는 요약") && On(d, 3, "올해 거둔 채소")), Do = Y(d => { var a = d.Now.Slides[1]; d.Now.Slides[1] = d.Now.Slides[2]; d.Now.Slides[2] = a; }) }, Show())
    };
}
}
