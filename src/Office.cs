using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;

namespace OfficeCoach
{
    // 오피스가 정해 둔 애드인 규격. 특정 버전의 오피스 라이브러리를 참조하지 않으므로 버전에 묶이지 않는다
    [ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)] void OnConnection([In, MarshalAs(UnmanagedType.IDispatch)] object app, [In] int mode, [In, MarshalAs(UnmanagedType.IDispatch)] object addin, [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection([In] int mode, [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }
    [ComImport, Guid("000C0396-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility { [DispId(1)] [return: MarshalAs(UnmanagedType.BStr)] string GetCustomUI([In, MarshalAs(UnmanagedType.BStr)] string id); }
    [ComImport, Guid("000C033E-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface ICustomTaskPaneConsumer { [DispId(1)] void CTPFactoryAvailable([In, MarshalAs(UnmanagedType.IDispatch)] object factory); }

    /// <summary>엑셀·워드·파워포인트가 시작할 때 불러오는 부분</summary>
    [ComVisible(true), Guid(Ed.Core), ProgId(Ed.Prog + ".Connect"), ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility, ICustomTaskPaneConsumer
    {
        object app, factory; string kind = "";
        class Entry { public object Ctp; public CoachView View;  public object Pres; }
        readonly Dictionary<long, Entry> panes = new Dictionary<long, Entry>();

        public void OnConnection(object a, int mode, object addin, ref Array custom)
        {
            try { app = a; var n = Com.Str(Com.Prop(a, "Name")); kind = n.Contains("Excel") ? "Excel" : n.Contains("Word") ? "Word" : "PowerPoint"; }
            catch (Exception e) { Store.Log("connect", e); }
        }
        public void OnDisconnection(int mode, ref Array custom) { foreach (var e in panes.Values) try { e.View.Dispose(); } catch { } panes.Clear(); app = factory = null; GC.Collect(); }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }
        public void CTPFactoryAvailable(object f) { factory = f; }

        public string GetCustomUI(string id)
        {
            return @"<customUI xmlns=""http://schemas.microsoft.com/office/2006/01/customui""><ribbon><tabs><tab id=""ocTab"" label=""따라하기""><group id=""ocGroup"" label=""" + Ed.Title + @""">
<button id=""ocUse"" size=""large"" label=""사용법 배우기"" imageMso=""HappyFace"" onAction=""OnUse"" screentip=""사용법 배우기"" supertip=""정보원이나 안보원이 옆에서 한 단계씩 알려 줍니다.""/>
<button id=""ocForm"" size=""large"" label=""서류 양식 만들기"" imageMso=""FileNew"" onAction=""OnForm"" screentip=""서류 양식 만들기"" supertip=""실제로 쓰는 서류를 따라 하며 만들어 봅니다. 완성본도 열어 볼 수 있습니다.""/>
<button id=""ocHide"" size=""large"" label=""안내 창 닫기"" imageMso=""WindowClose"" onAction=""OnHide""/>
</group></tab></tabs></ribbon></customUI>";
        }
        public void OnUse(object c) { Open(false); }
        public void OnForm(object c) { Open(true); }
        public void OnHide(object c) { try { foreach (var e in panes.Values) Com.Set(e.Ctp, "Visible", false); } catch (Exception e) { Store.Log("hide", e); } }

        void Open(bool form)
        {
            try { var v = PaneForActive(); v.Open(form); }
            catch (Exception e) { Store.Log("open", e); System.Windows.Forms.MessageBox.Show("안내 창을 열지 못했습니다.\n" + e.Message + "\n\n새 문서를 하나 연 뒤 다시 눌러 주세요.", Ed.Title); }
        }
        /// <summary>글자를 키우면 작업창도 넓히되 화면의 절반은 문서에 남긴다</summary>
        static void Fit(object ctp, CoachView view) { using (var g = view.CreateGraphics()) Com.Set(ctp, "Width", (int)Math.Min(370 * g.DpiX / 96 * CoachView.WideBy, Math.Max(370 * g.DpiX / 96, System.Windows.Forms.Screen.PrimaryScreen.WorkingArea.Width * 0.45))); }
        /// <summary>지금 보고 있는 문서 창의 안내 창. 없으면 만든다 (오피스 2013부터는 문서 창마다 따로 있어야 한다)</summary>
        long ids;
        public virtual CoachView PaneForActive()
        {
            object win = Com.Prop(app, "ActiveWindow"); long key = (long)Com.Num(Com.Try(() => Com.Prop(win, "Hwnd")) ?? Com.Try(() => Com.Prop(win, "HWND")));
            Entry e; object pres = null;
            // 파워포인트는 창 번호를 주지 않는다. 어느 발표 파일의 창인지로 구분한다
            if (key == 0) { pres = Com.Try(() => Com.Prop(win, "Presentation")); var name = Com.Str(Com.Try(() => Com.Prop(pres, "FullName"))); foreach (var k in panes.Keys.Where(x => x < 0).ToArray()) { var o = panes[k].Pres; var had = Com.Str(Com.Try(() => Com.Prop(o, "FullName"))); if (had == "") panes.Remove(k); else if (had == name) key = k; } if (key == 0) key = --ids; }
            if (panes.TryGetValue(key, out e)) try { Com.Set(e.Ctp, "Visible", true); return e.View; } catch { panes.Remove(key); }
            object ctp = Com.Get(factory, "CreateCTP", Ed.Prog + ".Pane", Ed.Title, win);
            var view = (CoachView)Com.Prop(ctp, "ContentControl");
            Com.Try(() => { Com.Set(ctp, "DockPosition", 2); return null; }); Com.Try(() => { Fit(ctp, view); return null; }); view.Widen = z => Com.Try(() => { Fit(ctp, view); return null; });
            Com.Set(ctp, "Visible", true); panes[key] = new Entry { Ctp = ctp, View = view, Pres = pres };
            view.Attach(kind == "Excel" ? (IHost)new ExcelHost(app, this) : kind == "Word" ? new WordHost(app, this) : (IHost)new PptHost(app, this));
            return view;
        }
    }

    // ==================================================================== 엑셀
    public class ExcelHost : IHost, IXl, IIconSource
    {
        public System.Drawing.Bitmap Icon(string mso, int size) { return Icons.FromOffice(app, mso, size); }
        readonly object app; readonly Connect con; object ws, wb; string dvRange; Lesson cur;
        public ExcelHost(object a, Connect c) { app = a; con = c; }
        public string Kind { get { return "Excel"; } }
        public string Name { get { return "엑셀"; } }
        public Lesson[] Lessons { get { return ExcelLessons.All; } }
        public bool Blank() { return Com.Str(Com.Prop(Com.Prop(app, "ActiveWorkbook"), "Path")) == ""; }
        public CoachView NewDoc(CoachView from) { Com.Get(Com.Prop(app, "Workbooks"), "Add"); return con.PaneForActive(); }
        /// <summary>입력 초점을 시트로 돌린다. 칸 안의 편집 창(EXCEL6)에 직접 주면 엑셀이 입력 상태로 굳으므로 시트 창(EXCEL7)만 고른다</summary>
        public void FocusDoc() { if (Editing || Ed.Side) return; var h = Grid(Main); if (h != IntPtr.Zero) SetFocus(h); }
        public IntPtr Main { get { return new IntPtr((long)Com.Num(Com.Try(() => Com.Prop(app, "Hwnd")))); } }
        [DllImport("user32.dll")] static extern IntPtr SetFocus(IntPtr h); [DllImport("user32.dll")] static extern IntPtr GetFocus(); [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, int m, IntPtr w, IntPtr l); [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr FindWindowEx(IntPtr p, IntPtr a, string c, string n);
        static IntPtr Grid(IntPtr main) { var d = FindWindowEx(main, IntPtr.Zero, "XLDESK", null); return d == IntPtr.Zero ? d : FindWindowEx(d, IntPtr.Zero, "EXCEL7", null); }
        /// <summary>칸을 고치는 동안에는 [새로 만들기]도 잠기는 것을 이용해 알아낸다</summary>
        public bool Editing { get { try { return !Com.Yes(Com.Prop(app, "Ready")) || !Com.Yes(Com.Get(Com.Prop(app, "CommandBars"), "GetEnabledMso", "FileNewDefault")); } catch { return true; } } }
        public void CancelEdit() { var h = Ed.Side ? Finder.FocusOf(Main) : GetFocus(); var c = Finder.Class(h); if (!c.StartsWith("EXCEL")) { h = Grid(Main); SetFocus(h); } foreach (var m in new[] { 0x100, 0x101 }) PostMessage(h, m, new IntPtr(27), new IntPtr(m == 0x100 ? 0x00010001 : unchecked((int)0xC0010001))); }
        /// <summary>같은 과정을 다시 할 때는 시트를 새로 늘리지 않고, 이 연습이 만든 시트만 비워서 다시 쓴다</summary>
        public bool Reset(Lesson l)
        {
            if (ws == null || cur != l || Com.Str(Com.Try(() => Com.Prop(Com.Prop(app, "ActiveSheet"), "Name"))) != Com.Str(Com.Try(() => Com.Prop(ws, "Name"), "?")) || Com.Str(Com.Prop(Com.Prop(app, "ActiveWorkbook"), "Name")) != Com.Str(Com.Prop(wb, "Name"))) return false;
            Com.Set(Com.Prop(app, "ActiveWindow"), "FreezePanes", false); if (Com.Yes(Com.Prop(ws, "AutoFilterMode"))) Com.Set(ws, "AutoFilterMode", false);
            var sh = Com.Prop(ws, "Shapes"); for (int i = Com.Int(Com.Prop(sh, "Count")); i > 0; i--) Com.Get(Com.Get(sh, "Item", i), "Delete");
            var all = Com.Prop(ws, "Cells"); Com.Get(all, "Clear"); Com.Set(Com.Prop(all, "EntireRow"), "Hidden", false); Com.Set(all, "UseStandardHeight", true); Fill(l); return true;
        }
        public string Here { get { return Regex.Replace(sel, @"^([A-Z]+\d+):([A-Z]+\d+)$", "$1부터 $2까지"); } }
        static readonly Regex Op = new Regex(@"^(bold|fill|center|nf|grid|outer|merge|size|cond|dv|chart|clear|sel) ([A-Z]+\d+(?::[A-Z]+\d+)?)");
        /// <summary>먼저 골라야 할 칸이 있으면 그 칸을, 이미 골랐으면 위쪽 메뉴의 단추를 알려 준다</summary>
        public Spot Where(Step s, object doc)
        {
            string now = sel, range; var ops = (s.A ?? "").Split(new[] { " ; " }, StringSplitOptions.None).Select(x => x.Trim()).ToArray(); var path = s.P;
            var form = ops.Select(x => Op.Match(x)).FirstOrDefault(x => x.Success); bool keys = Regex.IsMatch(s.Q, @"\[(Ctrl|Alt|F5)");
            foreach (var set in ops.Where(x => x.Contains(":=")))
            {
                if (path != null && !path[0].StartsWith("또는 ") && !path[0].StartsWith("Alt")) break;
                var cs = Grade.CellsOf(set.Substring(0, set.IndexOf(":=")).Trim()); var val = set.Substring(set.IndexOf(":=") + 2).Trim(); bool fx = val.StartsWith("="); int left = Array.FindIndex(cs, c => fx ? !f(c).StartsWith("=") : !Match1(v(c), val));
                if (left < 0) { if (fx && cs.Length == 1 && Grade.Check(this, set) != null) left = 0; else continue; }
                if (keys && cs.Length > 1) return Has(now, cs[0] + ":" + cs[cs.Length - 1]) ? null : Cell(cs[0] + ":" + cs[cs.Length - 1], "여기를 끌어서 선택", "[" + cs[0] + "]부터 [" + cs[cs.Length - 1] + "]까지 끌어서 선택하세요.");
                if (left > 0 && fx) { var bad = Grade.Wrong(this, set); if (bad != null) return now == bad[0] ? Cell(bad[0], "여기에 다시 입력하고 Enter", bad[0] + "에 수식을 다시 입력하고 Enter를 누르세요.") : Cell(bad[0], "여기를 누르세요", "[" + bad[0] + "] 칸의 수식을 고쳐야 합니다. 이 칸을 누르세요."); }
                if (left > 0) return Cell(cs[left - 1], "오른쪽 아래 네모를 " + cs[cs.Length - 1] + "까지 끌기", cs[left - 1] + " 오른쪽 아래의 작은 네모를 " + cs[cs.Length - 1] + "까지 끌어 주세요.");
                return now == cs[0] ? Cell(cs[0], "여기에 입력하고 Enter", cs[0] + "에 입력하고 Enter를 누르세요.") : Cell(cs[0], "여기를 누르세요", "[" + cs[0] + "] 칸을 누르세요.");
            }
            var day = ops.FirstOrDefault(x => x.StartsWith("today ")); if (day != null) { var c = day.Substring(6).Trim(); return now == c ? Cell(c, "여기에 [Ctrl + ;] 누르고 Enter", "[Ctrl + ;]을 누르고 Enter를 누르세요.") : Cell(c, "여기를 누르세요", "[" + c + "] 칸을 누르세요."); }
            if (keys && form != null && form.Groups[1].Value == "sel") return null;
            if (form != null) { range = form.Groups[2].Value; if (!Has(now, range)) return Cell(range, range.Contains(":") ? "여기를 끌어서 선택" : "여기를 누르세요", range.Contains(":") ? "[" + range.Replace(":", "]부터 [") + "]까지 끌어서 선택하세요." : "[" + range + "] 칸을 누르세요."); }
            if (path == null) return null;
            // 굵게, 채우기, 가운데처럼 나란한 단추는 아직 안 한 것을 가리킨다
            if (path.Length > 2 && path.Skip(1).All(x => x == "굵게" || x.StartsWith("채우기 색") || x == "가운데 맞춤" || x == "자릿수 늘림" || x.StartsWith("백분율"))) { int done = path[1].StartsWith("백분율") ? (Rows(form) ? 1 : 0) : ops.TakeWhile(x => Grade.Check(this, x) == null).Count(); path = new[] { path[0], path[Math.Min(path.Length - 1, 1 + done)] }; }
            // 크기를 이미 바꿨으면 굵게를, 소수 자릿수가 넘치면 줄임을 가리킨다
            if (path[path.Length - 1] == "글꼴 크기" && ops.Length > 1 && Grade.Bold(this, ops)) path = new[] { path[0], "굵게" };
            if (path[path.Length - 1] == "자릿수 늘림 또는 자릿수 줄임" && form != null) { Func<string, int> dec = x => Regex.Match(x, @"\.(0+)").Groups[1].Length; path = new[] { path[0], dec(nf(form.Groups[2].Value.Split(':')[0])) > dec(ops[0]) ? "자릿수 줄임" : "자릿수 늘림" }; }
            return new Spot { Path = path };
        }
        static bool Match1(V v, string val) { double d; if (double.TryParse(val, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out d)) return v.IsNum && Math.Abs(v.N - d) < 1e-9; return Regex.IsMatch(val, @"^\d+[-:]|%$") ? v.IsNum : Doc.Norm(v.ToString()) == Doc.Norm(val); }
        bool Rows(Match m) { return m != null && nf(m.Groups[2].Value.Split(':')[0]).Contains("%"); }
        static bool Has(string now, string want) { if (now == want) return true; if (!Regex.IsMatch(now, @"^[A-Z]+\d+(:[A-Z]+\d+)?$")) return false; return !Grade.CellsOf(want).Except(Grade.CellsOf(now)).Any(); }
        /// <summary>칸의 화면 위치. 확대 비율과 화면 배율에 따라 계산이 달라 두 가지로 재 보고, 그 자리에 정말 그 칸이 있는지 확인된 것만 쓴다</summary>
        Spot Cell(string range, string label, string text)
        {
            var none = new Spot { Text = text }; var r = R(range); if (Com.Yes(Com.Try(() => Com.Prop(r, "MergeCells")))) r = Com.Prop(r, "MergeArea"); double l = Com.Num(Com.Prop(r, "Left")), t = Com.Num(Com.Prop(r, "Top")), w = Com.Num(Com.Prop(r, "Width")), h = Com.Num(Com.Prop(r, "Height")); var win = Com.Prop(app, "ActiveWindow"); double zoom = Com.Num(Com.Prop(win, "Zoom")) / 100, dpi; using (var g = System.Drawing.Graphics.FromHwnd(IntPtr.Zero)) dpi = g.DpiX;
            var first = Grade.CellsOf(range)[0]; var one = R(first); double fw = Com.Num(Com.Prop(one, "Width")), fh = Com.Num(Com.Prop(one, "Height")); var panes = Com.Prop(win, "Panes");
            for (int i = Com.Int(Com.Prop(panes, "Count")); i > 0; i--)
            {
                var pane = Com.Get(panes, "Item", i); foreach (var k in new[] { zoom * dpi / 72, 0.0, dpi / 72 })
                    try
                    {
                        Func<double, int> X = v => k > 0 ? (int)Math.Round(Com.Num(Com.Get(pane, "PointsToScreenPixelsX", 0)) + v * k) : Com.Int(Com.Get(pane, "PointsToScreenPixelsX", (int)Math.Round(v))), Y = v => k > 0 ? (int)Math.Round(Com.Num(Com.Get(pane, "PointsToScreenPixelsY", 0)) + v * k) : Com.Int(Com.Get(pane, "PointsToScreenPixelsY", (int)Math.Round(v)));
                        var hit = Com.Get(win, "RangeFromPoint", X(l + fw / 2), Y(t + fh / 2)); if (hit == null) continue; var at = Com.Str(Com.Try(() => Com.Prop(Com.Prop(Com.Prop(hit, "Cells"), "Item", 1, 1), "Address", false, false))); if (at != first) continue;
                        int x = X(l), y = Y(t); return new Spot { Rect = System.Drawing.Rectangle.FromLTRB(x, y, X(l + w), Y(t + h)), Label = label, Text = text };
                    }
                    catch (Exception) { }
            }
            return none;
        }
        public void OpenSample(string p) { Com.Get(Com.Prop(app, "Workbooks"), "Add", p); }

        /// <summary>연습은 항상 새 시트에서 한다. 다른 시트는 읽지도 쓰지도 않는다</summary>
        public void Begin(Lesson l)
        {
            cur = l; dvRange = l.Dv; wb = Com.Prop(app, "ActiveWorkbook"); var sheets = Com.Prop(wb, "Worksheets"); var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 1, n = Com.Int(Com.Prop(sheets, "Count")); i <= n; i++) used.Add(Com.Str(Com.Prop(Com.Prop(sheets, "Item", i), "Name")));
            string baseName = "연습 " + Regex.Replace(l.N, @"[\\/?*\[\]:]", ""), name = baseName; for (int n = 2; used.Contains(name); n++) name = baseName + " (" + n + ")";
            var last = Com.Prop(sheets, "Item", Com.Prop(sheets, "Count")); ws = Com.Get(sheets, "Add", Type.Missing, last); Com.Set(ws, "Name", name); Fill(l);
        }
        void Fill(Lesson l)
        {
            var rows = (l.D ?? "").Split('\n').Select(r => r.Split('|')).ToArray(); int w = rows.Max(r => r.Length); var v = new object[rows.Length, w];
            for (int i = 0; i < rows.Length; i++) for (int j = 0; j < rows[i].Length; j++) { var t = rows[i][j].Trim(); double d; if (t == "") continue; if (Regex.IsMatch(t, @"^\d{4}-\d{3}$")) Com.Set(R(A(i, j)), "NumberFormat", "@"); v[i, j] = double.TryParse(t, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out d) ? (object)d : t; }
            var area = R("A1:" + A(rows.Length - 1, w - 1)); Com.Set(area, "Value2", v); Com.Set(area, "ColumnWidth", 13.0);
            Com.Get(ws, "Activate"); Com.Get(R("A1"), "Select");
        }
        static string A(int r, int c) { return (char)('A' + c) + (r + 1).ToString(); }
        object R(string a) { return Com.Prop(ws, "Range", a); }
        public object Read(Lesson l)
        {
            string mine;
            try { mine = Com.Str(Com.Prop(ws, "Name")); }
            catch (COMException e) { uint c = (uint)e.ErrorCode; if (c == 0x800AC472 || c == 0x80010001 || c == 0x8001010A) throw; return "연습하던 시트가 없습니다. [처음부터]를 눌러 다시 시작해 주세요."; }
            if (Com.Str(Com.Prop(Com.Prop(app, "ActiveWorkbook"), "Name")) != Com.Str(Com.Prop(wb, "Name"))) return null;
            if (Com.Str(Com.Prop(Com.Prop(app, "ActiveSheet"), "Name")) != mine) return "아래쪽 시트 탭에서 [" + mine + "]" + H.Eul(mine, "을", "를") + " 눌러 주세요. 연습하던 시트로 돌아갑니다.";
            return this;
        }
        static readonly Dictionary<int, string> Err = new Dictionary<int, string> { { 2000, "#NULL!" }, { 2007, "#DIV/0!" }, { 2015, "#VALUE!" }, { 2023, "#REF!" }, { 2029, "#NAME?" }, { 2036, "#NUM!" }, { 2042, "#N/A" } };
        public static V Val(object o)
        {
            if (o is int) { string s; return new V(Err.TryGetValue((int)o & 0xFFFF, out s) ? s : "#오류"); }
            if (o == null || o is DBNull) return new V(""); if (o is string || o is double) return new V(o); if (o is bool) return new V((bool)o ? "TRUE" : "FALSE"); return new V(Com.Num(o));
        }
        public V v(string a) { return Val(Com.Prop(R(a), "Value2")); }
        public string f(string a) { return Regex.Replace(Com.Str(Com.Prop(R(a), "Formula")), @"\s", ""); }
        public string nf(string a) { return Com.Str(Com.Prop(R(a), "NumberFormat")); }
        public bool bold(string a) { return Com.Yes(Com.Path(R(a), "Font.Bold")); }
        public bool fill(string a) { var i = Com.Prop(R(a), "Interior"); return Com.Int(Com.Prop(i, "ColorIndex")) != -4142 && Com.Int(Com.Prop(i, "Color")) != 0xFFFFFF; }
        public double size(string a) { return Com.Num(Com.Path(R(a), "Font.Size")); }
        public bool line(string a, string side) { return Com.Int(Com.Prop(Com.Prop(Com.Prop(R(a), "Borders"), "Item", side == "top" ? 8 : side == "bottom" ? 9 : side == "left" ? 7 : 10), "LineStyle"), -4142) != -4142; }
        public bool merged(string a) { var c = R(a.Split(':')[0]); return Com.Yes(Com.Prop(c, "MergeCells")) && Com.Str(Com.Prop(Com.Prop(c, "MergeArea"), "Address", false, false)) == a; }
        public bool center(string a) { return Com.Int(Com.Prop(R(a), "HorizontalAlignment")) == -4108; }
        public bool freeze { get { return Com.Yes(Com.Path(app, "ActiveWindow.FreezePanes")); } }
        public bool cond { get { return Com.Int(Com.Path(ws, "Cells.FormatConditions.Count")) > 0; } }
        public string dv { get { return dvRange != null && Com.Int(Com.Try(() => Com.Path(R(dvRange), "Validation.Type"))) == 3 ? "List" : ""; } }
        public string sel { get { return Com.Str(Com.Try(() => Com.Prop(Com.Prop(app, "Selection"), "Address", false, false))); } }
        public bool filter { get { return Com.Yes(Com.Prop(ws, "AutoFilterMode")); } }
        public bool hidden(int r) { return Com.Yes(Com.Path(R(r + ":" + r), "EntireRow.Hidden")); }
        public static string ChartName(int t) { return t >= 51 && t <= 56 || t == -4100 ? "Column" : t == 5 || t == -4102 || t == 69 || t == 70 || t == 68 || t == 71 || t == -4120 ? "Pie" : "Other"; }
        public string[] charts { get { var c = Com.Get(ws, "ChartObjects"); return Enumerable.Range(1, Com.Int(Com.Prop(c, "Count"))).Select(i => ChartName(Com.Int(Com.Path(Com.Get(c, "Item", i), "Chart.ChartType")))).ToArray(); } }
        /// <summary>요구한 칸 전체에 요구한 글자를 강조하는 규칙이 있는지</summary>
        public bool condOn(string range, string text)
        {
            var fs = Com.Path(R(range), "FormatConditions"); var want = Grade.CellsOf(range); var col = Regex.Replace(want[0], @"\d", "");
            for (int i = 1, n = Com.Int(Com.Prop(fs, "Count")); i <= n; i++)
            {
                int k = i; var c = Com.Get(fs, "Item", k); var area = Com.Str(Com.Try(() => Com.Prop(Com.Prop(c, "AppliesTo"), "Address", false, false))); if (!Covers(area, want)) continue;
                int t = Com.Int(Com.Prop(c, "Type")); string f = Com.Str(Com.Try(() => Com.Prop(c, "Formula1")));
                if (t == 9 && Com.Str(Com.Try(() => Com.Prop(c, "Text"))) == text && Com.Int(Com.Try(() => Com.Prop(c, "TextOperator"))) != 1) return true;
                if (t == 1 && Com.Int(Com.Try(() => Com.Prop(c, "Operator"))) == 3 && f.Trim('=').Trim('"') == text) return true;
                if (t == 2 && f.Contains("\"" + text + "\"") && f.Contains(col)) return true;
            }
            return false;
        }
        static bool Covers(string area, string[] want)
        {
            var have = new HashSet<string>(); foreach (var p in area.Split(',')) { if (Regex.IsMatch(p, @"^[A-Z]+\d+(:[A-Z]+\d+)?$")) { var c = Regex.Matches(p, @"\d+"); if (int.Parse(c[c.Count - 1].Value) > 5000) { foreach (var w in want) have.Add(w); continue; } foreach (var x in Grade.CellsOf(p)) have.Add(x); } else if (Regex.IsMatch(p, @"^[A-Z]+:[A-Z]+$")) { var q = p.Split(':'); foreach (var w in want) { int n = Grade.Col(Regex.Replace(w, @"\d", "")); if (n >= Grade.Col(q[0]) && n <= Grade.Col(q[1])) have.Add(w); } } }
            return want.All(have.Contains);
        }
        public string dvList(string range) { var v = Com.Prop(R(range), "Validation"); return Com.Int(Com.Try(() => Com.Prop(v, "Type"))) == 3 ? Com.Str(Com.Try(() => Com.Prop(v, "Formula1"))) : null; }
        public bool freezeTop { get { var w = Com.Prop(app, "ActiveWindow"); return Com.Yes(Com.Prop(w, "FreezePanes")) && Com.Int(Com.Prop(w, "SplitRow")) == 1 && Com.Int(Com.Prop(w, "SplitColumn")) == 0; } }
        /// <summary>차트가 요구한 표로 만들어졌는지. 왼쪽 위 빈 모서리는 빼고 비교한다</summary>
        public bool chartOn(string range)
        {
            var want = new HashSet<string>(Grade.CellsOf(range).Skip(1)); var c = Com.Get(ws, "ChartObjects");
            for (int i = 1, n = Com.Int(Com.Prop(c, "Count")); i <= n; i++)
            {
                var ss = Com.Get(Com.Prop(Com.Get(c, "Item", i), "Chart"), "SeriesCollection"); var have = new HashSet<string>(); for (int j = 1, m = Com.Int(Com.Prop(ss, "Count")); j <= m; j++) foreach (Match a in Regex.Matches(Com.Str(Com.Prop(Com.Get(ss, "Item", j), "Formula")), @"!(\$[A-Z]+\$\d+(?::\$[A-Z]+\$\d+)?)")) foreach (var x in Grade.CellsOf(a.Groups[1].Value.Replace("$", ""))) have.Add(x);
                have.Remove(range.Split(':')[0]); if (have.SetEquals(want)) return true;
            }
            return false;
        }
        /// <summary>도형에 연결된 매크로 이름. 파일 이름과 모듈 이름은 뺀다</summary>
        public string macro { get { var s = Com.Prop(ws, "Shapes"); var last = ""; for (int i = 1, n = Com.Int(Com.Prop(s, "Count")); i <= n; i++) { int k = i; var a = Com.Str(Com.Try(() => Com.Prop(Com.Get(s, "Item", k), "OnAction"))); if (a == "") continue; last = a.Substring(a.LastIndexOf('!') + 1); last = last.Substring(last.LastIndexOf('.') + 1).Trim('\''); if (last == "합계넣기") return last; } return last; } }
        public bool macroButton { get { var s = Com.Prop(ws, "Shapes"); for (int i = 1, n = Com.Int(Com.Prop(s, "Count")); i <= n; i++) { int k = i; if (Com.Str(Com.Try(() => Com.Prop(Com.Get(s, "Item", k), "OnAction"))) != "") return true; } return false; } }
    }

    // ==================================================================== 워드
    public class WordHost : IHost, IIconSource
    {
        public System.Drawing.Bitmap Icon(string mso, int size) { return Icons.FromOffice(app, mso, size); }
        readonly object app; readonly Connect con; object doc;
        public WordHost(object a, Connect c) { app = a; con = c; }
        public string Kind { get { return "Word"; } }
        public string Name { get { return "워드"; } }
        public Lesson[] Lessons { get { return WordLessons.All; } }
        object Active { get { return Com.Prop(app, "ActiveDocument"); } }
        public bool Blank() { var d = Active; return Com.Str(Com.Prop(d, "Path")) == "" && Com.Int(Com.Path(d, "Characters.Count")) <= 1 && Com.Int(Com.Path(d, "Tables.Count")) == 0 && Com.Int(Com.Path(d, "Shapes.Count")) == 0; }
        public CoachView NewDoc(CoachView from) { Com.Get(Com.Prop(app, "Documents"), "Add"); return con.PaneForActive(); }
        public void Begin(Lesson l) { doc = Active; }
        public void FocusDoc() { }
        public bool Editing { get { return false; } } public void CancelEdit() { } public bool Reset(Lesson l) { return false; } public string Here { get { return ""; } }
        public IntPtr Main { get { return new IntPtr((long)Com.Num(Com.Try(() => Com.Path(app, "ActiveWindow.Hwnd")))); } }
        /// <summary>표의 칸을 먼저 골라야 하는 단계에서, 아직 고르지 않았으면 그 칸을 가리킨다</summary>
        Spot InTable(Step s)
        {
            var ts = Com.Prop(doc, "Tables"); int n = Com.Int(Com.Prop(ts, "Count")); if (n == 0) return null; var pick = Com.Prop(app, "Selection"); bool inside = Com.Yes(Com.Prop(pick, "Information", 12)); int a = Com.Int(Com.Prop(pick, "Start")), b = Com.Int(Com.Prop(pick, "End")); object from = null, to = null; bool many;
            if (s.CellAt != null)
            {
                object t = null; for (int i = n; i > 0 && t == null; i--) { var x = Com.Get(ts, "Item", i); if (Com.Int(Com.Path(x, "Rows.Count")) > s.CellAt[0] && Com.Int(Com.Path(x, "Columns.Count")) > s.CellAt[2]) t = x; } if (t == null) return null; many = s.CellAt[2] > s.CellAt[1];
                from = Com.Prop(Com.Get(t, "Cell", s.CellAt[0] + 1, s.CellAt[1] + 1), "Range"); to = Com.Prop(Com.Get(t, "Cell", s.CellAt[0] + 1, s.CellAt[2] + 1), "Range");
            }
            else
            {
                many = false; bool fill = s.P != null && s.P[s.P.Length - 1] == "음영";
                for (int i = 1; i <= n && from == null; i++) { var cs = Com.Path(Com.Get(ts, "Item", i), "Range.Cells"); for (int j = 1, m = Math.Min(120, Com.Int(Com.Prop(cs, "Count"))); j <= m && from == null; j++) { var c = Com.Get(cs, "Item", j); var r = Com.Prop(c, "Range"); if (!s.CellText.Contains(Com.Str(Com.Prop(r, "Text")).TrimEnd('\r', '\a').Trim())) continue; int bg = Com.Int(Com.Path(c, "Shading.BackgroundPatternColor"), -16777216); if (fill ? bg != -16777216 && bg != 0xFFFFFF : Com.Int(Com.Path(r, "Font.Bold")) == -1 && Com.Int(Com.Path(r, "ParagraphFormat.Alignment")) == 1) continue; from = to = r; } }
                if (from == null) return null;
            }
            int s0 = Com.Int(Com.Prop(from, "Start")), e0 = Com.Int(Com.Prop(to, "End")); if (inside && (many ? a <= s0 && b >= e0 - 1 : a < e0 && b >= s0 && (s.CellAt != null || b > a))) return null;
            var label = many ? "여기서부터 " + (s.CellAt[2] - s.CellAt[1] + 1) + "칸을 끌어서 선택" : s.CellAt != null ? "이 칸을 누르세요" : "이 칸부터 제목 칸을 끌어서 선택"; var word = label == "이 칸을 누르세요" ? "표시된 칸을 누르세요." : many ? "표시된 칸부터 오른쪽으로 " + (s.CellAt[2] - s.CellAt[1] + 1) + "칸을 끌어서 선택하세요." : "표시된 칸부터 제목 칸을 끌어서 선택하세요.";
            var one = Com.Prop(Com.Get(Com.Prop(from, "Characters"), "Item", 1), "Duplicate"); var at = Place(one); if (at.IsEmpty) return new Spot { Text = word }; var w = Com.Num(Com.Try(() => Com.Path(Com.Get(Com.Prop(from, "Cells"), "Item", 1), "Width"))); double zoom = Com.Num(Com.Try(() => Com.Path(app, "ActiveWindow.View.Zoom.Percentage"))) / 100; using (var g = System.Drawing.Graphics.FromHwnd(IntPtr.Zero)) at.Width = w > 0 && w < 2000 && zoom > 0 ? Math.Max(at.Width, (int)((w - 12) * zoom * g.DpiX / 72)) : Math.Max(at.Width, 60);
            return new Spot { Rect = at, Label = label, Text = word };
        }
        System.Drawing.Rectangle Place(object r)
        {
            var v = new object[] { 0, 0, 0, 0, r }; var by = new System.Reflection.ParameterModifier(5); for (int i = 0; i < 4; i++) by[i] = true; var win = Com.Prop(app, "ActiveWindow");
            try { win.GetType().InvokeMember("GetPoint", System.Reflection.BindingFlags.InvokeMethod, null, win, v, new[] { by }, null, null); return new System.Drawing.Rectangle(Convert.ToInt32(v[0]), Convert.ToInt32(v[1]), Convert.ToInt32(v[2]), Convert.ToInt32(v[3])); } catch (Exception) { return System.Drawing.Rectangle.Empty; }
        }
        /// <summary>안내에 따옴표로 적힌 줄을 문서에서 찾아 가리키고, 그 줄에 커서가 가 있으면 위쪽 단추를 가리킨다</summary>
        public Spot Where(Step s, object doc0)
        {
            var m = Regex.Matches(s.Q, "\"([^\"]+)\""); var path = s.P == null || s.P[0].StartsWith("Ctrl") ? null : s.P; if (m.Count > 0 && !s.Q.Contains("칸"))
            {
                // 이미 된 줄은 빼고 남은 첫 줄을 본다. 글자 모양은 줄을 선택해야 바뀌고, 정렬이나 줄 간격은 커서만 두면 된다
                var last = path == null ? "" : path[path.Length - 1]; bool whole = last == "굵게" || last == "밑줄" || last == "글꼴 크기"; double n = 0; var num = Regex.Match(s.Q, @"\[(\d+)\]"); if (num.Success) n = double.Parse(num.Groups[1].Value);
                Func<object, bool> did = r => last == "굵게" ? Com.Int(Com.Path(r, "Font.Bold")) == -1 : last == "밑줄" ? IsUnder(Com.Int(Com.Path(r, "Font.Underline"))) : last == "글꼴 크기" ? n > 0 && Math.Abs(Com.Num(Com.Path(r, "Font.Size")) - n) < 0.1 : last == "가운데 맞춤" ? Com.Int(Com.Path(r, "ParagraphFormat.Alignment")) == 1 : last == "오른쪽 맞춤" ? Com.Int(Com.Path(r, "ParagraphFormat.Alignment")) == 2 : last == "글머리 기호" && Com.Int(Com.Path(r, "ListFormat.ListType")) != 0;
                var pick = Com.Prop(app, "Selection"); int a = Com.Int(Com.Prop(pick, "Start")), b = Com.Int(Com.Prop(pick, "End")), guard = 0; for (object p = Com.Prop(Com.Prop(doc, "Paragraphs"), "First"); p != null && guard++ < 200; p = Com.Get(p, "Next"))
                {
                    var r = Com.Prop(p, "Range"); var t = Com.Str(Com.Prop(r, "Text")).TrimEnd('\r', '\a'); if (!m.Cast<Match>().Any(x => t.StartsWith(x.Groups[1].Value.TrimEnd('…')))) continue; int ps = Com.Int(Com.Prop(r, "Start")), pe = Com.Int(Com.Prop(r, "End")); Com.Get(r, "MoveEnd", 1, -1); if (did(r)) continue;
                    if (whole ? a <= ps && b >= pe - 1 : a < pe && b >= ps) break;
                    var tell = whole ? "이 줄을 세 번 이어 눌러 선택" : "이 줄을 누르세요"; var word = whole ? "표시된 줄을 세 번 이어 눌러 선택하세요." : "표시된 줄을 누르세요.";
                    var at = Place(r); return at.IsEmpty ? new Spot { Text = word.Replace("표시된", "안내에 적힌") } : new Spot { Rect = at, Label = tell, Text = word };
                }
            }
            if (s.CellAt != null || s.CellText != null) { var c = InTable(s); if (c != null) return c; }
            return path == null ? null : new Spot { Path = path };
        }
        public void OpenSample(string p) { Com.Get(Com.Prop(app, "Documents"), "Add", p); }
        public object Read(Lesson l)
        {
            if (Com.Str(Com.Prop(Active, "FullName")) != Com.Str(Com.Prop(doc, "FullName"))) return null;
            var d = new Doc(); bool brk = false; int guard = 0;
            for (object p = Com.Prop(Com.Prop(doc, "Paragraphs"), "First"); p != null && guard++ < 400; p = Com.Get(p, "Next"))
            {
                var r = Com.Prop(p, "Range"); if (Com.Yes(Com.Prop(r, "Information", 12))) { brk = false; continue; }
                var raw = Com.Str(Com.Prop(r, "Text")).TrimEnd('\r', '\a'); int cut = raw.LastIndexOf('\f'); if (cut >= 0) brk = true;
                var text = cut >= 0 ? raw.Substring(cut + 1) : raw; if (text.Trim() == "") continue;
                Com.Get(r, "MoveEnd", 1, -1); int al = Com.Int(Com.Prop(p, "Alignment")), rule = Com.Int(Com.Prop(p, "LineSpacingRule")); var font = Com.Prop(r, "Font");
                d.Paras.Add(new Para { Text = text, Align = al == 1 ? "Center" : al == 2 ? "Right" : al == 3 ? "Justify" : "Left", Size = Com.Num(Com.Prop(font, "Size")), Bold = Com.Int(Com.Prop(font, "Bold")) == -1, Under = IsUnder(Com.Int(Com.Prop(font, "Underline"))),
                    Line = rule == 0 ? 100 : rule == 1 ? 150 : rule == 2 ? 200 : rule == 5 ? Com.Num(Com.Prop(p, "LineSpacing")) / 12 * 100 : 0, List = Com.Int(Com.Path(Com.Prop(p, "Range"), "ListFormat.ListType")) != 0, Break = brk || Com.Yes(Com.Prop(p, "PageBreakBefore")) });
                brk = false;
            }
            var ts = Com.Prop(doc, "Tables");
            for (int i = 1, n = Math.Min(8, Com.Int(Com.Prop(ts, "Count"))); i <= n; i++)
            {
                var t = Com.Get(ts, "Item", i); var x = new Tbl { Rows = Com.Int(Com.Path(t, "Rows.Count")), Cols = Com.Int(Com.Path(t, "Columns.Count")) }; var cs = Com.Path(t, "Range.Cells");
                for (int j = 1, m = Math.Min(120, Com.Int(Com.Prop(cs, "Count"))); j <= m; j++)
                {
                    var c = Com.Get(cs, "Item", j); var r = Com.Prop(c, "Range"); var cell = new Cell { R = Com.Int(Com.Prop(c, "RowIndex")) - 1, C = Com.Int(Com.Prop(c, "ColumnIndex")) - 1, Text = Com.Str(Com.Prop(r, "Text")).TrimEnd('\r', '\a') };
                    if (cell.Text != "") { cell.Bold = Com.Int(Com.Path(r, "Font.Bold")) == -1; cell.Align = Com.Int(Com.Path(r, "ParagraphFormat.Alignment")) == 1 ? "Center" : "Left"; int bg = Com.Int(Com.Path(c, "Shading.BackgroundPatternColor"), -16777216); cell.Fill = bg != -16777216 && bg != 0xFFFFFF; }
                    if (Regex.IsMatch(cell.Text, @"\d")) { var fs = Com.Prop(r, "Fields"); for (int q = 1, z = Com.Int(Com.Prop(fs, "Count")); q <= z; q++) { int k = q; if (Com.Str(Com.Try(() => Com.Path(Com.Get(fs, "Item", k), "Code.Text"))).Contains("SUM")) cell.Calc = true; } }
                    x.Cells.Add(cell);
                }
                d.Tables.Add(x);
            }
            if (Com.Str(Com.Prop(doc, "Path")) != "") d.File = Com.Str(Com.Prop(doc, "Name"));
            var ps = Com.Prop(doc, "PageSetup"); d.Landscape = Com.Int(Com.Prop(ps, "Orientation")) == 1; d.MarginL = Com.Num(Com.Prop(ps, "LeftMargin")) / 72 * 25.4;
            d.HeaderF = () => string.Join("\n", Parts("Headers").Select(r => Com.Str(Com.Prop(r, "Text"))).ToArray());
            d.PageNumF = () => Parts("Footers").Concat(Parts("Headers")).Any(r => { var f = Com.Prop(r, "Fields"); for (int i = 1, n = Com.Int(Com.Prop(f, "Count")); i <= n; i++) if (Com.Int(Com.Prop(Com.Get(f, "Item", i), "Type")) == 33) return true; return false; });
            return d;
        }
        static bool IsUnder(int u) { return u != 0 && u != 9999999; }
        IEnumerable<object> Parts(string which) { var s = Com.Prop(Com.Get(Com.Prop(doc, "Sections"), "Item", 1), which); foreach (int k in new[] { 1, 2 }) { var h = Com.Get(s, "Item", k); if (Com.Yes(Com.Prop(h, "Exists"))) yield return Com.Prop(h, "Range"); } }
    }

    // ==================================================================== 파워포인트 (문서를 읽기만 한다)
    public class PptHost : IHost, IIconSource
    {
        public System.Drawing.Bitmap Icon(string mso, int size) { return Icons.FromOffice(app, mso, size); }
        readonly object app; readonly Connect con; object pres; Deck start;
        public PptHost(object a, Connect c) { app = a; con = c; }
        public string Kind { get { return "PowerPoint"; } }
        public string Name { get { return "파워포인트"; } }
        public Lesson[] Lessons { get { return PptLessons.All; } }
        object Active { get { return Com.Prop(app, "ActivePresentation"); } }
        public bool Blank() { var p = Active; if (Com.Str(Com.Prop(p, "Path")) != "") return false; var d = Scan(p); return d.Slides.Count == 1 && d.Slides[0].Shapes.All(s => s.Kind == "Placeholder" && s.Text.Trim() == ""); }
        public CoachView NewDoc(CoachView from) { var p = Com.Get(Com.Prop(app, "Presentations"), "Add", -1); Com.Get(Com.Prop(p, "Slides"), "AddSlide", 1, Com.Get(Com.Path(p, "SlideMaster.CustomLayouts"), "Item", 1)); return con.PaneForActive(); }
        public void Begin(Lesson l) { pres = Active; start = Scan(pres); }
        public void FocusDoc() { }
        public bool Editing { get { return false; } } public void CancelEdit() { } public bool Reset(Lesson l) { return false; } public string Here { get { return ""; } }
        public IntPtr Main { get { if (Ed.Side) return Finder.Top("PPTFrameClass"); return new IntPtr((long)Com.Num(Com.Try(() => Com.Path(app, "ActiveWindow.HWND")) ?? Com.Try(() => Com.Prop(app, "HWND")))); } }
        /// <summary>글을 넣거나 고를 도형이 정해진 단계에서는 슬라이드 위의 그 자리를 먼저 가리킨다</summary>
        public Spot Where(Step s, object doc) { var path = s.P == null ? null : new Spot { Path = s.P }; try { return OnSlide(s) ?? path; } catch (Exception) { return path; } }
        Spot OnSlide(Step s)
        {
            var win = Com.Prop(app, "ActiveWindow"); var slide = Com.Path(win, "View.Slide"); if (slide == null) return null; int now = Com.Int(Com.Prop(slide, "SlideIndex")); var at = s.At ?? "";
            var no = Regex.Match(s.Q, @"^(\d+)번째 슬라이드 "); int need = no.Success ? int.Parse(no.Groups[1].Value) : s.Q.StartsWith("첫 슬라이드") ? 1 : 0; if (need > 0 && need != now && at != "") return new Spot { Text = "왼쪽 목록에서 " + need + "번째 슬라이드를 누르세요." };
            var sel = Com.Prop(win, "Selection"); int kind = Com.Int(Com.Prop(sel, "Type")); var picked = new List<int>(); if (kind == 2 || kind == 3) { var sr = Com.Prop(sel, "ShapeRange"); for (int i = 1, n = Com.Int(Com.Prop(sr, "Count")); i <= n; i++) picked.Add(Com.Int(Com.Prop(Com.Get(sr, "Item", i), "Id"))); }
            var all = new List<object>(); var sh = Com.Prop(slide, "Shapes"); for (int i = 1, n = Com.Int(Com.Prop(sh, "Count")); i <= n; i++) all.Add(Com.Get(sh, "Item", i));
            Func<object, int> type = x => Com.Int(Com.Prop(x, "Type")), hold = x => type(x) == 14 ? Com.Int(Com.Try(() => Com.Path(x, "PlaceholderFormat.Type"))) : 0; Func<object, string> text = x => Com.Yes(Com.Prop(x, "HasTextFrame")) ? Com.Str(Com.Path(x, "TextFrame.TextRange.Text")).Trim() : "";
            object to = null; string label = "여기를 누르세요", word = "표시된 자리를 누르세요."; bool typing = at != ""; var quote = Regex.Match(s.Q, "^\"([^\"]+)\"");
            if (at.StartsWith("제목")) { to = all.FirstOrDefault(x => (hold(x) == 1 || hold(x) == 3) && text(x) == "") ?? (at.Contains("부제목") ? all.FirstOrDefault(x => hold(x) == 4 && text(x) == "") : null) ?? all.FirstOrDefault(x => picked.Contains(Com.Int(Com.Prop(x, "Id")))); }
            else if (at == "내용 칸") to = all.FirstOrDefault(x => (hold(x) == 2 || hold(x) == 7) && !Com.Yes(Com.Prop(x, "HasTable")));
            else if (at == "표") to = all.LastOrDefault(x => Com.Yes(Com.Prop(x, "HasTable")));
            else if (at == "도형 안") to = all.FirstOrDefault(x => type(x) == 1 && text(x) == "");
            else if (quote.Success) { to = all.FirstOrDefault(x => Doc.Norm(text(x)).Contains(Doc.Norm(quote.Groups[1].Value))); label = "세 번 이어 눌러 글자를 선택"; word = "표시된 글자를 세 번 이어 눌러 선택하세요."; }
            else if (s.P != null && s.P[0] == "도형 서식") { bool pair = s.Q.Contains("함께") || s.Q.Contains("맞추") && s.P.Contains("맞춤"); if (picked.Count > (pair ? 1 : 0)) return null; if (pair && picked.Count == 1) { to = all.FirstOrDefault(x => type(x) == 1 && !picked.Contains(Com.Int(Com.Prop(x, "Id")))); if (to == null) return null; label = "Shift를 누른 채 이 도형도 누르세요"; word = "Shift를 누른 채 표시된 도형도 누르세요."; } else { to = all.LastOrDefault(x => type(x) == 1); label = "도형을 누르세요"; word = "표시된 도형을 누르세요."; } }
            if (to == null) return null;
            if (picked.Contains(Com.Int(Com.Prop(to, "Id")))) { if (typing) { label = "여기에 입력하세요"; word = "표시된 자리에 입력하세요."; } else if (!quote.Success || kind == 2 || Com.Int(Com.Path(sel, "TextRange.Length")) > 0) return null; }
            Func<string, double, int> px = (f, v) => Com.Int(Com.Get(win, f, (float)v)); double l = Com.Num(Com.Prop(to, "Left")), t = Com.Num(Com.Prop(to, "Top")), w = Com.Num(Com.Prop(to, "Width")), h = Com.Num(Com.Prop(to, "Height")); int x0 = px("PointsToScreenPixelsX", l), y0 = px("PointsToScreenPixelsY", t), x1 = px("PointsToScreenPixelsX", l + w), y1 = px("PointsToScreenPixelsY", t + h);
            return x1 - x0 < 4 || y1 - y0 < 4 ? new Spot { Text = word } : new Spot { Rect = System.Drawing.Rectangle.FromLTRB(x0, y0, x1, y1), Label = label, Text = word };
        }
        public void OpenSample(string p) { Com.Get(Com.Prop(app, "Presentations"), "Open", p, 0, -1, -1); }
        public object Read(Lesson l) { if (Com.Str(Com.Prop(Active, "FullName")) != Com.Str(Com.Prop(pres, "FullName"))) return null; return new Ppt { Base = start, Now = Scan(pres) }; }
        static Deck Scan(object p)
        {
            var d = new Deck(); var ss = Com.Prop(p, "Slides");
            for (int i = 1, n = Com.Int(Com.Prop(ss, "Count")); i <= n; i++)
            {
                var s = Com.Get(ss, "Item", i); var x = new Sld { Id = Com.Str(Com.Prop(s, "SlideID")), Layout = Com.Int(Com.Try(() => Com.Prop(s, "Layout"))), Trans = Com.Int(Com.Try(() => Com.Path(s, "SlideShowTransition.EntryEffect"))) };
                x.Num = Com.Yes(Com.Try(() => Com.Path(s, "HeadersFooters.SlideNumber.Visible"))); var sh = Com.Prop(s, "Shapes");
                if (Com.Yes(Com.Try(() => Com.Prop(s, "HasNotesPage")))) x.Notes = Com.Str(Com.Try(() => Com.Path(Com.Get(Com.Path(s, "NotesPage.Shapes.Placeholders"), "Item", 2), "TextFrame.TextRange.Text")));
                for (int j = 1, m = Com.Int(Com.Prop(sh, "Count")); j <= m; j++) x.Shapes.Add(Shape(Com.Get(sh, "Item", j), x.Id));
                d.Slides.Add(x);
            }
            d.Theme = Com.Str(Com.Try(() => Com.Path(p, "SlideMaster.Design.Name"))); for (int i = 1; i <= 6; i++) { int k = i; d.Theme += "/" + Com.Str(Com.Try(() => Com.Prop(Com.Get(Com.Path(p, "SlideMaster.Theme.ThemeColorScheme"), "Colors", k), "RGB"))); }
            return d;
        }
        static Shp Shape(object h, string slide)
        {
            var o = new Shp { Id = slide + "/" + Com.Str(Com.Prop(h, "Id")), L = Com.Num(Com.Prop(h, "Left")), T = Com.Num(Com.Prop(h, "Top")), W = Com.Num(Com.Prop(h, "Width")), H = Com.Num(Com.Prop(h, "Height")) }; int t = Com.Int(Com.Prop(h, "Type"));
            if (Com.Yes(Com.Try(() => Com.Prop(h, "HasTable"))))
            {
                o.Kind = "Table"; var b = Com.Prop(h, "Table"); o.Rows = Com.Int(Com.Path(b, "Rows.Count")); o.Cols = Com.Int(Com.Path(b, "Columns.Count"));
                for (int r = 1; r <= Math.Min(o.Rows, 12); r++) for (int c = 1; c <= Math.Min(o.Cols, 8); c++) o.Cells.Add(Com.Str(Com.Path(Com.Get(b, "Cell", r, c), "Shape.TextFrame.TextRange.Text")));
                return o;
            }
            if (Com.Yes(Com.Try(() => Com.Prop(h, "HasChart")))) { o.Kind = "Chart"; o.ChartKind = ExcelHost.ChartName(Com.Int(Com.Try(() => Com.Path(h, "Chart.ChartType")))); return o; }
            o.Kind = t == 9 || Com.Yes(Com.Try(() => Com.Prop(h, "Connector"))) ? "Line" : t == 14 ? "Placeholder" : t == 17 ? "TextBox" : t == 1 ? "Shape" : "Other";
            if (o.Kind != "Line" && o.Kind != "Other" && Com.Yes(Com.Try(() => Com.Prop(h, "HasTextFrame")))) { var r = Com.Path(h, "TextFrame.TextRange"); o.Text = Com.Str(Com.Prop(r, "Text")); var f = Com.Prop(r, "Font"); o.Size = Com.Num(Com.Prop(f, "Size")); o.Bold = Com.Int(Com.Prop(f, "Bold")) == -1; }
            if (o.Kind == "Shape") { o.Auto = Com.Int(Com.Prop(h, "AutoShapeType")); o.Color = Com.Str(Com.Try(() => Com.Path(h, "Fill.Visible"))) + "/" + Com.Str(Com.Try(() => Com.Path(h, "Fill.ForeColor.RGB"))); }
            return o;
        }
    }
}
