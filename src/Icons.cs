using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;

namespace OfficeCoach
{
    /// <summary>오피스가 가진 실제 단추 그림을 꺼내 주는 곳. 한글에는 이런 기능이 없어 직접 그린 그림을 쓴다</summary>
    public interface IIconSource { Bitmap Icon(string mso, int size); }

    public enum Mark { None, Tab, Key, Icon }

    /// <summary>안내에 나오는 단추 이름을 그림으로 바꾼다. 단추를 새로 쓰면 아래 표에 한 줄 더한다</summary>
    public class Icons
    {
        // 안내에 쓰는 이름 | 직접 그린 그림 | 오피스 단추 이름(엑셀, 워드, 파워포인트에서 다르면 / 로 나눈다)
        const string Table = @"
실행 취소|undo|Undo
자동 합계 Σ|sum|AutoSum
굵게|bold|Bold
진하게|bold|Bold
밑줄|under|Underline
채우기 색(페인트 통)|fill|CellFillColorPicker
채우기 색|fill|CellFillColorPicker
쉼표 스타일( , )|comma|CommaStyle
백분율 스타일( % )|percent|PercentStyle
자릿수 늘림|decimal|DecimalsIncrease
자릿수 늘림 또는 자릿수 줄임|decimal|DecimalsIncrease
테두리|grid|BordersAll
모든 테두리|grid|BordersAll
바깥쪽 테두리|outer|
찾기 및 선택|find|FindDialogExcel
바꾸기|replace|ReplaceDialog
찾아 바꾸기|replace|
필터|filter|Filter
내림차순 정렬|sort|SortDescendingExcel
숫자 내림차순 정렬|sort|SortDescendingExcel
데이터 유효성 검사|valid|DataValidation
제한 대상: 목록|list|
조건부 서식|cond|ConditionalFormattingMenu
셀 강조 규칙|cond|ConditionalFormattingHighlightCellsMenu
텍스트 포함|cond|ConditionalFormattingHighlightTextContaining
틀 고정|freeze|ViewFreezePanesGallery
첫 행 고정|freeze|
세로 또는 가로 막대형 차트 삽입|column|ChartTypeColumnInsertGallery
묶은 세로 막대형|column|ChartTypeColumnInsertGallery
원형|pie|
차트|column|ChartInsert
매크로|macro|PlayMacro
매크로 기록|rec|MacroRecord
기록 중지|stop|
매크로 지정|macro|MacroAssign
모듈|module|
도형|shapes|ShapesInsertGallery
오른쪽 클릭|rclick|
행 번호 4 오른쪽 클릭|rclick|
행 번호 6 오른쪽 클릭|rclick|
삽입|rowin|CellsInsertDialog
삭제|rowout|CellsDelete
병합하고 가운데 맞춤|merge|MergeCenter
셀 병합|merge|MergeCells
글꼴 크기|size|
글자 크기|size|
가운데 맞춤|center|AlignCenter
가운데 정렬|center|
오른쪽 맞춤|right|AlignRight
오른쪽 정렬|right|
인쇄|print|FilePrint
글머리 기호|bullets|Bullets
글머리표|bullets|
선 및 단락 간격|lines|LineSpacingGallery
줄 간격|lines|
표|table|TableInsertGallery
아래에 삽입|rowin|/TableRowsInsertBelowWord/TableInsertRowsBelow
음영|fill|ShadingColorPicker
면 색|fill|
수식|sum|TableFormulaDialog
계산식|sum|
블록 합계|sum|
페이지 나누기|break|PageBreakInsertWord
쪽 나누기|break|
페이지 번호|pageno|PageNumberFieldInsertGallery
쪽 번호 매기기|pageno|
머리글|header|HeaderInsertGallery
머리말|header|
여백|margin|PageMarginsGallery
사용자 지정 여백|margin|MarginsCustomMargins
용지 여백|margin|
용지 방향|orient|PageOrientationGallery
용지 방향: 가로|orient|
가로|orient|
새 슬라이드|slide|SlideNew
직사각형|rect|ShapeRectangle
사각형: 둥근 모서리|round|ShapeRoundedRectangle
화살표: 오각형|arrow|
도형 채우기|fill|ShapeFillColorPicker
맞춤|top|ObjectsAlignTopSmart
위쪽 맞춤|top|ObjectsAlignTopSmart
가로 간격을 동일하게|spread|AlignDistributeHorizontally
처음부터|show|SlideShowFromBeginning
테마|theme|SlideThemesGallery
슬라이드 번호|pageno|NumberInsert
슬라이드 번호 체크|check|
밝기 변화|fade|
선|line|ShapeStraightConnector
꺾인 연결선|elbow|ShapeElbowConnector
슬라이드 노트|note|ShowNotes
제목 및 내용|layout|
제목만|layout|
일반 번호 2|pageno|
비어 있음|header|
모양 없음|header|
블록|drag|";
        static readonly string[] Tabs = { "홈", "삽입", "데이터", "보기", "디자인", "전환", "슬라이드 쇼", "레이아웃", "레이아웃(표)", "테이블 디자인", "도형 서식", "파일", "홈 또는 수식", "입력", "쪽", "서식", "편집", "표 레이아웃", "서식 도구 상자", "배경 탭" };
        static readonly Dictionary<string, string[]> Map = Table.Trim().Split('\n').Select(l => l.Trim('\r').Split('|')).ToDictionary(a => a[0], a => a);
        readonly IIconSource src; readonly int app; readonly Dictionary<string, Bitmap> cache = new Dictionary<string, Bitmap>(); readonly Dictionary<string, int> fails = new Dictionary<string, int>();
        public Icons(IHost h) { src = h as IIconSource; app = h.Kind == "Excel" ? 0 : h.Kind == "Word" ? 1 : 2; }

        static string Canon(string t) { if (Regex.IsMatch(t, @"^\d x \d 표$|^줄 \d, 칸 \d$")) return "표"; if (Regex.IsMatch(t, @"^(1\.5|2\.0|\d{3}%)$")) return "줄 간격"; return t == "아래쪽" ? "일반 번호 2" : t; }
        public static Mark Of(string label, int index)
        {
            label = Canon(label);
            if (Regex.IsMatch(label, @"^((Ctrl|Alt|Shift)( \+ .+)?|F\d{1,2}|[A-Z])$")) return Mark.Key; if (label == "F5로 칸 선택") return Mark.Key;
            if (index == 0 && Tabs.Contains(label.StartsWith("또는 ") ? label.Substring(3) : label) || label == "배경 탭") return Mark.Tab; return Map.ContainsKey(label) ? Mark.Icon : Mark.None;
        }
        public static string KeyText(string label) { return label == "F5로 칸 선택" ? "F5" : label; }
        public static bool Known(string label, int i) { return Of(label, i) != Mark.None; }
        public static IEnumerable<string[]> All { get { return Map.Values; } }

        /// <summary>흰 바탕에서 보이는 그림인지. 오피스가 거의 빈 그림을 내줄 때가 있어 그때는 직접 그린 그림을 쓴다</summary>
        static bool Inked(Bitmap b)
        {
            int n = 0; for (int y = 0; y < b.Height; y++) for (int x = 0; x < b.Width; x++) { var c = b.GetPixel(x, y); int low = Math.Min(c.R, Math.Min(c.G, c.B)); if ((255 - low) * c.A / 255 > 90) n++; }
            return n * 100 >= b.Width * b.Height * 5;
        }
        /// <summary>단추 그림을 그린다. fetch 가 false 면 미리 꺼내 둔 것만 쓴다 (그리는 중에는 오피스를 부르지 않는다)</summary>
        public void Draw(Graphics g, string label, Rectangle r, bool fetch)
        {
            label = Canon(label); string[] m; if (!Map.TryGetValue(label, out m)) { if (!fetch) Glyph(g, label, r); return; }
            var names = m[2].Split('/'); var mso = names.Length == 1 ? names[0] : app < names.Length ? names[app] : ""; Bitmap b = null; var key = mso + "@" + r.Width; int n;
            if (mso != "" && src != null && !cache.TryGetValue(key, out b) && fetch && !(fails.TryGetValue(key, out n) && n > 3)) try { b = src.Icon(mso, r.Width); if (b != null && !Inked(b)) { b = null; fails[key] = 9; } if (b != null) cache[key] = b; } catch { fails.TryGetValue(key, out n); fails[key] = n + 1; }
            if (fetch) return; if (b == null) { Glyph(g, m[1], r); return; }
            var s = Math.Min((float)r.Width / b.Width, (float)r.Height / b.Height); g.InterpolationMode = InterpolationMode.HighQualityBicubic; g.DrawImage(b, r.X + (r.Width - b.Width * s) / 2, r.Y + (r.Height - b.Height * s) / 2, b.Width * s, b.Height * s);
        }

        // ---------------------------------------------------------------- 자판 모양
        public static int Keys(Graphics g, string combo, Font f, int x, int y, int h, bool paint)
        {
            int at = x; var parts = combo.Split(new[] { " + " }, StringSplitOptions.None);
            for (int i = 0; i < parts.Length; i++)
            {
                if (i > 0) { if (paint) Rich.Text(g, "+", f, at + h / 10, y + (h - f.Height) / 2, Color.FromArgb(0x55, 0x5B, 0x66)); at += Rich.W(g, "+", f) + h / 5; }
                int w = Math.Max(h, Rich.W(g, parts[i], f) + h / 2);
                if (paint)
                {
                    g.SmoothingMode = SmoothingMode.AntiAlias; using (var p = Round(at, y, w - 1, h - 1, h / 6f)) using (var b = new SolidBrush(Color.FromArgb(0x5A, 0x61, 0x6E))) g.FillPath(b, p);
                    using (var p = Round(at + 1, y + 1, w - 3, h - 2 - Math.Max(2, h / 9), h / 7f)) using (var b = new SolidBrush(Color.FromArgb(0xF6, 0xF7, 0xF9))) g.FillPath(b, p); g.SmoothingMode = SmoothingMode.Default;
                    Rich.Text(g, parts[i], f, at + (w - Rich.W(g, parts[i], f)) / 2, y + (h - Math.Max(2, h / 9) - f.Height) / 2, Color.FromArgb(17, 17, 17));
                }
                at += w;
            }
            return at - x;
        }
        static GraphicsPath Round(float x, float y, float w, float h, float r) { var p = new GraphicsPath(); r = Math.Max(1, r) * 2; p.AddArc(x, y, r, r, 180, 90); p.AddArc(x + w - r, y, r, r, 270, 90); p.AddArc(x + w - r, y + h - r, r, r, 0, 90); p.AddArc(x, y + h - r, r, r, 90, 90); p.CloseFigure(); return p; }

        // ---------------------------------------------------------------- 직접 그린 그림 (16 x 16 눈금)
        public static void Glyph(Graphics g0, string id, Rectangle r)
        {
            var st = g0.Save(); g0.SmoothingMode = SmoothingMode.AntiAlias; g0.TranslateTransform(r.X, r.Y); g0.ScaleTransform(r.Width / 16f, r.Height / 16f); var g = g0;
            Color ink = Color.FromArgb(0x33, 0x38, 0x42), blue = Color.FromArgb(0x0A, 0x5C, 0xFF), red = Color.FromArgb(0xD3, 0x20, 0x1A), pale = Color.FromArgb(0xBF, 0xD4, 0xFF), yel = Color.FromArgb(0xFF, 0xB4, 0x00);
            using (var p = new Pen(ink, 1.1f)) using (var pb = new Pen(blue, 1.4f)) using (var pr = new Pen(red, 1.5f)) using (var bi = new SolidBrush(ink)) using (var bb = new SolidBrush(blue)) using (var br = new SolidBrush(red)) using (var bp = new SolidBrush(pale)) using (var by = new SolidBrush(yel)) using (var bw = new SolidBrush(Color.White))
            {
                Action<string, float, float, float, FontStyle, Brush> T = (s, x, y, z, fs, b) => { using (var ff = new FontFamily("Malgun Gothic")) using (var gp = new GraphicsPath()) { gp.AddString(s, ff, (int)fs, z, new PointF(0, 0), StringFormat.GenericTypographic); var q = gp.GetBounds(); using (var m = new Matrix()) { m.Translate(x - q.X - q.Width / 2, y - q.Y - q.Height / 2); gp.Transform(m); } g.FillPath(b, gp); } };
                Action<Pen, float, float, float, float> L = (q, a, b, c, d) => g.DrawLine(q, a, b, c, d); Action<float[], Pen> Rows = (w, q) => { for (int i = 0; i < w.Length; i += 3) L(q, w[i], w[i + 2], w[i + 1], w[i + 2]); };
                Action page = () => { g.FillRectangle(bw, 3, 1.5f, 10, 13); g.DrawRectangle(p, 3, 1.5f, 10, 13); };
                Action<float, float, float, float, Pen> Arrow = (a, b, c, d, q) => { using (var k = (Pen)q.Clone()) using (var cap = new AdjustableArrowCap(2.4f, 2.4f)) { k.CustomEndCap = cap; g.DrawLine(k, a, b, c, d); } };
                Action<float, float, float, float, int, int> Gr = (x, y, w, h, nr, nc) => { for (int i = 0; i <= nr; i++) L(p, x, y + h * i / nr, x + w, y + h * i / nr); for (int j = 0; j <= nc; j++) L(p, x + w * j / nc, y, x + w * j / nc, y + h); };
                Action mouse = () => { using (var q = Round(4.5f, 1.5f, 7, 13, 3.4f)) { g.FillPath(bw, q); g.DrawPath(p, q); } L(p, 4.5f, 6.5f, 11.5f, 6.5f); L(p, 8, 1.5f, 8, 6.5f); };
                switch (id)
                {
                    case "undo": g.DrawArc(pb, 3.5f, 4.5f, 9, 8, 200, 220); g.FillPolygon(bb, new[] { new PointF(1.5f, 7.5f), new PointF(7, 7), new PointF(3.2f, 2.8f) }); break;
                    case "sum": T("Σ", 8, 8, 15, FontStyle.Bold, bi); break;
                    case "bold": T("가", 8, 8, 14, FontStyle.Bold, bi); break;
                    case "under": T("가", 8, 6.5f, 11, FontStyle.Regular, bi); L(pb, 2, 14, 14, 14); break;
                    case "size": T("가", 5.5f, 8.5f, 11, FontStyle.Regular, bi); Arrow(13.5f, 8, 13.5f, 2, pb); Arrow(13.5f, 8, 13.5f, 14, pb); break;
                    case "fill": { var c = g.Save(); g.TranslateTransform(7, 6); g.RotateTransform(45); g.FillRectangle(bw, -3.5f, -3, 7, 6.5f); g.FillRectangle(bp, -3.5f, 0.2f, 7, 3.3f); g.DrawRectangle(p, -3.5f, -3, 7, 6.5f); g.Restore(c); g.FillEllipse(bb, 12, 6.5f, 2.4f, 3.6f); g.FillRectangle(by, 1.5f, 12.6f, 13, 2.6f); break; }
                    case "comma": T(",", 8, 8, 24, FontStyle.Bold, bi); break;
                    case "percent": T("%", 8, 8, 14, FontStyle.Bold, bi); break;
                    case "decimal": T(".00", 9, 5, 7.5f, FontStyle.Bold, bi); Arrow(14, 11.5f, 2, 11.5f, pb); break;
                    case "grid": Gr(2, 2, 12, 12, 2, 2); break;
                    case "outer": using (var d = new Pen(Color.FromArgb(0xB0, 0xB5, 0xBE), .8f)) { L(d, 8, 2, 8, 14); L(d, 2, 8, 14, 8); } g.DrawRectangle(p, 2, 2, 12, 12); break;
                    case "table": g.FillRectangle(bb, 1.5f, 2.5f, 13, 3.4f); Gr(1.5f, 2.5f, 13, 11.5f, 4, 3); break;
                    case "find": g.DrawEllipse(pb, 2, 2, 8, 8); L(new Pen(ink, 2), 9, 9, 14, 14); break;
                    case "replace": T("가", 4, 4.2f, 7, FontStyle.Bold, bi); T("나", 12, 12, 7, FontStyle.Bold, bb); Arrow(8.5f, 4, 12.5f, 7.6f, p); Arrow(7.5f, 12, 3.5f, 8.4f, p); break;
                    case "filter": g.FillPolygon(bp, new[] { new PointF(2, 2.5f), new PointF(14, 2.5f), new PointF(9.5f, 8), new PointF(9.5f, 14), new PointF(6.5f, 12), new PointF(6.5f, 8) }); g.DrawPolygon(p, new[] { new PointF(2, 2.5f), new PointF(14, 2.5f), new PointF(9.5f, 8), new PointF(9.5f, 14), new PointF(6.5f, 12), new PointF(6.5f, 8) }); break;
                    case "sort": T("9", 4, 4.2f, 7.5f, FontStyle.Bold, bb); T("1", 4, 12, 7.5f, FontStyle.Bold, bi); Arrow(11.5f, 2, 11.5f, 14, p); break;
                    case "valid": Gr(1.5f, 2, 9, 9, 3, 1); L(new Pen(Color.FromArgb(0, 0x7F, 0x48), 2), 7.5f, 11, 10, 14); L(new Pen(Color.FromArgb(0, 0x7F, 0x48), 2), 10, 14, 14.5f, 7.5f); break;
                    case "list": g.DrawRectangle(p, 1.5f, 3, 13, 4); g.FillPolygon(bi, new[] { new PointF(10.5f, 4.2f), new PointF(13.5f, 4.2f), new PointF(12, 6.2f) }); Rows(new[] { 3, 12, 9.5f, 3, 12, 12, 3, 9, 14.3f }, pb); break;
                    case "cond": g.FillRectangle(new SolidBrush(Color.FromArgb(0xFF, 0xC7, 0xCE)), 2, 6, 12, 4); Gr(2, 2, 12, 12, 3, 2); break;
                    case "freeze": g.FillRectangle(bp, 2, 2, 12, 4); Gr(2, 2, 12, 12, 3, 3); L(pb, 2, 6, 14, 6); break;
                    case "column": g.FillRectangle(bb, 3, 8, 2.8f, 5.5f); g.FillRectangle(by, 6.8f, 3, 2.8f, 10.5f); g.FillRectangle(bb, 10.6f, 5.5f, 2.8f, 8); L(p, 1.5f, 14, 14.5f, 14); break;
                    case "pie": g.FillPie(bb, 2, 2, 12, 12, 0, 360); g.FillPie(by, 2, 2, 12, 12, -90, 110); break;
                    case "macro": page(); g.FillPolygon(bb, new[] { new PointF(6, 4.5f), new PointF(11.5f, 8), new PointF(6, 11.5f) }); break;
                    case "rec": g.DrawEllipse(p, 2, 2, 12, 12); g.FillEllipse(br, 4.5f, 4.5f, 7, 7); break;
                    case "stop": g.FillRectangle(bi, 3.5f, 3.5f, 9, 9); break;
                    case "module": page(); Rows(new[] { 5, 9, 5, 6.5f, 11, 7.5f, 6.5f, 10, 10, 5, 8.5f, 12.3f }, pb); break;
                    case "shapes": g.FillEllipse(by, 1.5f, 1.5f, 7, 7); g.FillRectangle(bb, 7, 7, 7.5f, 7.5f); break;
                    case "rect": g.FillRectangle(bp, 1.5f, 4, 13, 8); g.DrawRectangle(p, 1.5f, 4, 13, 8); break;
                    case "round": using (var q = Round(1.5f, 4, 13, 8, 2.4f)) { g.FillPath(bp, q); g.DrawPath(p, q); } break;
                    case "arrow": { var q = new[] { new PointF(1.5f, 4), new PointF(10.5f, 4), new PointF(14.5f, 8), new PointF(10.5f, 12), new PointF(1.5f, 12) }; g.FillPolygon(bp, q); g.DrawPolygon(p, q); break; }
                    case "rclick": mouse(); g.FillPie(bb, 5, 1.9f, 6.2f, 8.6f, -90, 90); break;
                    case "click": mouse(); g.FillPie(bb, 4.9f, 1.9f, 6.2f, 8.6f, 180, 90); break;
                    case "drag": g.FillRectangle(bp, 1.5f, 1.5f, 9, 9); using (var d = new Pen(blue, 1.2f) { DashStyle = DashStyle.Dash }) g.DrawRectangle(d, 1.5f, 1.5f, 9, 9); g.FillPolygon(bi, new[] { new PointF(9, 7.5f), new PointF(9, 15), new PointF(10.9f, 13.2f), new PointF(12.3f, 15.6f), new PointF(13.5f, 15), new PointF(12.2f, 12.6f), new PointF(14.6f, 12.6f) }); break;
                    case "type": using (var q = Round(.8f, 3.5f, 14.4f, 9, 1.4f)) { g.FillPath(bw, q); g.DrawPath(p, q); } for (int j = 0; j < 2; j++) for (int i = 0; i < 5; i++) g.FillRectangle(bi, 2.6f + i * 2.3f, 5.4f + j * 2.2f, 1.4f, 1.3f); g.FillRectangle(bb, 4.5f, 9.9f, 7, 1.3f); break;
                    case "rowin": Gr(1.5f, 1.5f, 9, 6, 2, 2); g.FillRectangle(bp, 1.5f, 10, 9, 3.5f); g.DrawRectangle(pb, 1.5f, 10, 9, 3.5f); Arrow(15, 11.7f, 11.6f, 11.7f, pb); break;
                    case "rowout": Gr(1.5f, 2, 9, 9, 3, 2); L(pr, 9.5f, 9.5f, 14.5f, 14.5f); L(pr, 14.5f, 9.5f, 9.5f, 14.5f); break;
                    case "merge": g.FillRectangle(bp, 1.5f, 5, 13, 6); g.DrawRectangle(p, 1.5f, 1.5f, 13, 13); L(p, 1.5f, 5, 14.5f, 5); L(p, 1.5f, 11, 14.5f, 11); L(p, 8, 1.5f, 8, 5); L(p, 8, 11, 8, 14.5f); Arrow(7, 8, 3, 8, pb); Arrow(9, 8, 13, 8, pb); break;
                    case "center": Rows(new[] { 2, 14, 3, 4.5f, 11.5f, 6.4f, 2, 14, 9.8f, 4.5f, 11.5f, 13.2f }, p); break;
                    case "right": Rows(new[] { 2, 14, 3, 6.5f, 14, 6.4f, 2, 14, 9.8f, 6.5f, 14, 13.2f }, p); break;
                    case "print": g.FillRectangle(bw, 4.5f, 1.5f, 7, 5); g.DrawRectangle(p, 4.5f, 1.5f, 7, 5); g.FillRectangle(bi, 1.5f, 6, 13, 5.5f); g.FillRectangle(bw, 4.5f, 9.5f, 7, 5); g.DrawRectangle(p, 4.5f, 9.5f, 7, 5); break;
                    case "bullets": foreach (var y in new[] { 2.4f, 6.8f, 11.2f }) { g.FillEllipse(bb, 1.8f, y, 2.4f, 2.4f); L(p, 6, y + 1.2f, 14.5f, y + 1.2f); } break;
                    case "lines": Arrow(3.2f, 8, 3.2f, 1.8f, pb); Arrow(3.2f, 8, 3.2f, 14.2f, pb); Rows(new[] { 6.5f, 14.5f, 3, 6.5f, 14.5f, 8, 6.5f, 14.5f, 13 }, p); break;
                    case "break": g.DrawLines(p, new[] { new PointF(3, 1), new PointF(3, 5.5f), new PointF(13, 5.5f), new PointF(13, 1) }); g.DrawLines(p, new[] { new PointF(3, 15), new PointF(3, 10.5f), new PointF(13, 10.5f), new PointF(13, 15) }); using (var d = new Pen(blue, 1.3f) { DashStyle = DashStyle.Dash }) L(d, 1, 8, 15, 8); break;
                    case "pageno": page(); T("1", 8, 11, 6, FontStyle.Bold, bb); Rows(new[] { 5, 11, 4.3f, 5, 11, 6.3f }, p); break;
                    case "header": page(); g.FillRectangle(bb, 4.6f, 3, 6.8f, 2); Rows(new[] { 5, 11, 7.5f, 5, 11, 9.7f, 5, 11, 11.9f }, p); break;
                    case "margin": page(); using (var d = new Pen(blue, 1)) { L(d, 5.3f, 1.5f, 5.3f, 14.5f); L(d, 10.7f, 1.5f, 10.7f, 14.5f); L(d, 3, 4, 13, 4); L(d, 3, 12, 13, 12); } break;
                    case "orient": g.DrawRectangle(p, 2, 1.5f, 7, 10); g.FillRectangle(bp, 5, 8, 9.5f, 6.5f); g.DrawRectangle(pb, 5, 8, 9.5f, 6.5f); break;
                    case "slide": g.FillRectangle(bw, 1.5f, 3.5f, 11, 8.5f); g.DrawRectangle(p, 1.5f, 3.5f, 11, 8.5f); L(p, 3.5f, 6, 10.5f, 6); g.FillEllipse(bb, 8.8f, 8.3f, 6.6f, 6.6f); using (var w = new Pen(Color.White, 1.3f)) { L(w, 12.1f, 9.8f, 12.1f, 13.4f); L(w, 10.3f, 11.6f, 13.9f, 11.6f); } break;
                    case "top": L(pb, 1, 2, 15, 2); g.FillRectangle(bp, 3, 3.8f, 4, 10); g.DrawRectangle(p, 3, 3.8f, 4, 10); g.FillRectangle(bp, 9, 3.8f, 4, 6); g.DrawRectangle(p, 9, 3.8f, 4, 6); break;
                    case "spread": L(pb, 1.5f, 2, 1.5f, 14); L(pb, 14.5f, 2, 14.5f, 14); g.FillRectangle(bp, 5.8f, 4, 4.4f, 8); g.DrawRectangle(p, 5.8f, 4, 4.4f, 8); break;
                    case "show": g.FillRectangle(bw, 1.5f, 2, 13, 9); g.DrawRectangle(p, 1.5f, 2, 13, 9); g.FillPolygon(bb, new[] { new PointF(6.3f, 4), new PointF(10.8f, 6.5f), new PointF(6.3f, 9) }); L(p, 8, 11, 5, 15); L(p, 8, 11, 11, 15); break;
                    case "theme": g.FillRectangle(bb, 1.5f, 3, 6, 5); g.FillRectangle(by, 8.5f, 3, 6, 5); g.FillRectangle(br, 1.5f, 9, 6, 5); g.FillRectangle(bi, 8.5f, 9, 6, 5); break;
                    case "check": g.DrawRectangle(p, 2, 2, 12, 12); L(new Pen(blue, 2), 4.5f, 8, 7, 11); L(new Pen(blue, 2), 7, 11, 12, 4.8f); break;
                    case "fade": using (var lg = new LinearGradientBrush(new RectangleF(1, 3, 14, 10), ink, Color.White, 0f)) g.FillRectangle(lg, 1.5f, 3.5f, 13, 9); g.DrawRectangle(p, 1.5f, 3.5f, 13, 9); break;
                    case "line": L(pb, 2, 14, 14, 2); break;
                    case "elbow": g.DrawLines(pb, new[] { new PointF(2, 3), new PointF(8, 3), new PointF(8, 13), new PointF(14, 13) }); break;
                    case "note": page(); Rows(new[] { 5, 11, 4.5f, 5, 11, 7, 5, 8, 9.5f }, p); L(new Pen(yel, 2.4f), 9, 13, 14, 7); break;
                    case "layout": g.DrawRectangle(p, 1.5f, 2.5f, 13, 11); g.FillRectangle(bb, 3.3f, 4.2f, 9.4f, 2.2f); g.FillRectangle(bp, 3.3f, 7.8f, 9.4f, 4); break;
                }
            }
            g0.Restore(st);
        }

        // ---------------------------------------------------------------- 오피스가 준 그림을 투명한 부분까지 옮긴다
        [StructLayout(LayoutKind.Sequential)] struct BIH { public int size, w, h; public short planes, bits; public int comp, img, x, y, used, imp, c0, c1, c2; }
        [StructLayout(LayoutKind.Sequential)] struct BM { public int type, w, h, wb; public short planes, bits; public IntPtr p; }
        [DllImport("gdi32.dll")] static extern int GetObject(IntPtr h, int n, out BM b);
        [DllImport("gdi32.dll")] static extern int GetDIBits(IntPtr dc, IntPtr bmp, uint s, uint n, byte[] bits, ref BIH bi, uint use);
        [DllImport("user32.dll")] static extern IntPtr GetDC(IntPtr h);
        [DllImport("user32.dll")] static extern int ReleaseDC(IntPtr h, IntPtr dc);
        public static Bitmap FromHandle(IntPtr h)
        {
            BM m; if (GetObject(h, Marshal.SizeOf(typeof(BM)), out m) == 0 || m.w <= 0 || m.h <= 0) return null; var bi = new BIH { size = 40, w = m.w, h = -m.h, planes = 1, bits = 32 }; var d = new byte[m.w * m.h * 4]; var dc = GetDC(IntPtr.Zero);
            try { if (GetDIBits(dc, h, 0, (uint)m.h, d, ref bi, 0) == 0) return null; } finally { ReleaseDC(IntPtr.Zero, dc); }
            bool alpha = false; for (int i = 3; i < d.Length; i += 4) if (d[i] != 0) { alpha = true; break; }
            if (!alpha) for (int i = 3; i < d.Length; i += 4) d[i] = 255;
            var b = new Bitmap(m.w, m.h, PixelFormat.Format32bppPArgb); var k = b.LockBits(new Rectangle(0, 0, m.w, m.h), ImageLockMode.WriteOnly, PixelFormat.Format32bppPArgb); for (int y = 0; y < m.h; y++) Marshal.Copy(d, y * m.w * 4, new IntPtr(k.Scan0.ToInt64() + (long)y * k.Stride), m.w * 4); b.UnlockBits(k); return b;
        }
        /// <summary>엑셀·워드·파워포인트 공통</summary>
        public static Bitmap FromOffice(object app, string mso, int size)
        {
            var pic = Com.Get(Com.Prop(app, "CommandBars"), "GetImageMso", mso, size, size); var h = Com.Prop(pic, "Handle"); var b = FromHandle(h is IntPtr ? (IntPtr)h : new IntPtr(Convert.ToInt64(h))); GC.KeepAlive(pic); return b;
        }
    }
}
