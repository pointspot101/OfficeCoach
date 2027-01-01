using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Threading;
using System.Windows.Forms;
using System.Xml;

namespace OfficeCoach
{
    /// <summary>한글 문서(HWPML)를 과정에서 쓰는 모양으로 바꾼다</summary>
    public static class Hwpml
    {
        class CS { public double Size; public bool Bold, Under; }
        class PS { public string Align = "Justify"; public double Line; public bool List; }
        static string At(XmlElement e, string n, string or = "") { var v = e == null ? "" : e.GetAttribute(n); return v == "" ? or : v; }
        static double Nm(XmlElement e, string n, double or) { double d; return double.TryParse(At(e, n), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out d) ? d : or; }
        static IEnumerable<XmlElement> Kids(XmlNode n, string name) { if (n != null) foreach (XmlNode c in n.ChildNodes) if (c is XmlElement && c.LocalName == name) yield return (XmlElement)c; }
        static bool True(string s) { return s == "true" || s == "1"; }
        public static Doc Parse(string xml)
        {
            var x = new XmlDocument { XmlResolver = null }; int s0 = xml.IndexOf('<'); if (s0 > 0) xml = xml.Substring(s0);
            using (var r = XmlReader.Create(new StringReader(xml), new XmlReaderSettings { CheckCharacters = false, DtdProcessing = DtdProcessing.Ignore, XmlResolver = null })) x.Load(r);
            var cs = new Dictionary<string, CS>(); var ps = new Dictionary<string, PS>(); var fill = new HashSet<string>(); var d = new Doc();
            foreach (XmlElement e in x.GetElementsByTagName("CHARSHAPE")) cs[At(e, "Id")] = new CS { Size = Nm(e, "Height", 1000) / 100, Bold = Kids(e, "BOLD").Any(), Under = Kids(e, "UNDERLINE").Any(u => At(u, "Type", "Bottom") != "None") };
            foreach (XmlElement e in x.GetElementsByTagName("PARASHAPE")) { var m = Kids(e, "PARAMARGIN").FirstOrDefault(); ps[At(e, "Id")] = new PS { Align = At(e, "Align", "Justify"), List = At(e, "HeadingType", "None") != "None", Line = At(m, "LineSpacingType", "Percent") == "Percent" ? Nm(m, "LineSpacing", 160) : 0 }; }
            foreach (XmlElement e in x.GetElementsByTagName("BORDERFILL")) foreach (XmlElement b in e.GetElementsByTagName("WINDOWBRUSH")) { var c = At(b, "FaceColor"); if (c != "" && c != "4294967295" && c != "-1" && c != "16777215") fill.Add(At(e, "Id")); }
            foreach (XmlElement e in x.GetElementsByTagName("PAGEDEF")) { d.Landscape = At(e, "Landscape", "0") == "1"; var m = Kids(e, "PAGEMARGIN").FirstOrDefault(); d.MarginL = Nm(m, "Left", 8504) / 283.465; break; }
            d.PageNum = x.GetElementsByTagName("PAGENUM").Count > 0 || x.GetElementsByTagName("AUTONUM").Cast<XmlElement>().Any(a => At(a, "NumberType", "Page") == "Page" && Up(a, "HEADER", "FOOTER"));
            d.Header = string.Join("\n", x.GetElementsByTagName("HEADER").Cast<XmlElement>().SelectMany(h => h.GetElementsByTagName("CHAR").Cast<XmlElement>()).Select(c => c.InnerText).ToArray());
            foreach (XmlElement sec in x.GetElementsByTagName("SECTION")) foreach (var p in Kids(sec, "P")) Para(p, d, cs, ps, fill);
            return d;
        }
        static bool Up(XmlNode n, params string[] names) { for (n = n.ParentNode; n != null; n = n.ParentNode) if (names.Contains(n.LocalName)) return true; return false; }
        static string Own(XmlElement p) { return string.Concat(Kids(p, "TEXT").SelectMany(t => Kids(t, "CHAR")).Select(c => c.InnerText).ToArray()); }
        static void Shape(XmlElement p, Dictionary<string, CS> cs, out double size, out bool bold, out bool under)
        {
            var used = Kids(p, "TEXT").Where(t => Kids(t, "CHAR").Any(c => c.InnerText.Trim() != "")).Select(t => At(t, "CharShape")).Distinct().Where(cs.ContainsKey).Select(i => cs[i]).ToArray();
            size = used.Length == 0 ? 0 : used.All(c => c.Size == used[0].Size) ? used[0].Size : 0; bold = used.Length > 0 && used.All(c => c.Bold); under = used.Length > 0 && used.All(c => c.Under);
        }
        static void Para(XmlElement p, Doc d, Dictionary<string, CS> cs, Dictionary<string, PS> ps, HashSet<string> fill)
        {
            foreach (var tx in Kids(p, "TEXT")) foreach (var t in Kids(tx, "TABLE")) d.Tables.Add(Table(t, cs, ps, fill));
            var text = Own(p); if (text.Trim() == "") return; double size; bool bold, under; Shape(p, cs, out size, out bold, out under); PS q; if (!ps.TryGetValue(At(p, "ParaShape"), out q)) q = new PS();
            d.Paras.Add(new Para { Text = text, Align = q.Align, Size = size, Bold = bold, Under = under, List = q.List, Line = q.Line, Break = True(At(p, "PageBreak")) });
        }
        static Tbl Table(XmlElement t, Dictionary<string, CS> cs, Dictionary<string, PS> ps, HashSet<string> fill)
        {
            var r = new Tbl { Rows = (int)Nm(t, "RowCount", 0), Cols = (int)Nm(t, "ColCount", 0) };
            foreach (var row in Kids(t, "ROW")) foreach (var c in Kids(row, "CELL"))
            {
                var list = Kids(c, "PARALIST").SelectMany(l => Kids(l, "P")).ToArray(); var k = new Cell { R = (int)Nm(c, "RowAddr", 0), C = (int)Nm(c, "ColAddr", 0), CS = (int)Nm(c, "ColSpan", 1), RS = (int)Nm(c, "RowSpan", 1), Text = string.Join("\n", list.Select(Own).ToArray()).Trim(), Fill = fill.Contains(At(c, "BorderFill")), Calc = c.GetElementsByTagName("FIELDBEGIN").Cast<XmlElement>().Any(f => At(f, "Type") == "Formula") };
                var main = list.FirstOrDefault(p => Own(p).Trim() != ""); if (main != null) { double z; bool b, u; Shape(main, cs, out z, out b, out u); PS q; k.Bold = b; k.Align = ps.TryGetValue(At(main, "ParaShape"), out q) ? q.Align : "Justify"; }
                r.Cells.Add(k);
            }
            return r;
        }
    }

    public class HwpHost : IHost
    {
        public object Hwp; int id = -1;
        public HwpHost(object h) { Hwp = h; }
        public string Kind { get { return "Hwp"; } }
        public string Name { get { return "한글"; } }
        public Lesson[] Lessons { get { return HwpLessons.All; } }
        object Active { get { return Com.Path(Hwp, "XHwpDocuments.Active_XHwpDocument"); } }
        public IntPtr Window { get { return new IntPtr((long)Com.Num(Com.Try(() => Com.Path(Hwp, "XHwpWindows.Active_XHwpWindow.WindowHandle")))); } }
        public bool Blank() { return Com.Yes(Com.Prop(Hwp, "IsEmpty")) && Com.Str(Com.Try(() => Com.Prop(Active, "FullName"))) == ""; }
        public CoachView NewDoc(CoachView from) { Com.Get(Com.Prop(Hwp, "XHwpDocuments"), "Add", 1); return from; }   // 1은 새 탭
        public void Begin(Lesson l) { id = Com.Int(Com.Prop(Active, "DocumentID"), -1); }
        public object Read(Lesson l)
        {
            var w = Window; if (w != IntPtr.Zero && !IsWindowEnabled(w)) return null;      // 대화 상자가 열려 있는 동안에는 기다린다
            if (Com.Int(Com.Prop(Active, "DocumentID"), -1) != id) return "연습하던 문서가 뒤에 있습니다. 한글 화면 위쪽에서 문서 이름을 눌러 주세요.";
            var d = Hwpml.Parse(Com.Str(Com.Get(Hwp, "GetTextFile", "HWPML2X", ""))); var full = Com.Str(Com.Try(() => Com.Prop(Active, "FullName"))); if (full != "") d.File = Path.GetFileName(full); return d;
        }
        /// <summary>완성본은 문서 폴더에 복사해서 연다. 원본은 그대로 둔다</summary>
        public void OpenSample(string p)
        {
            if (Ed.Side) { Process.Start(p); return; }      // 이미 문서 폴더에 복사된 것이다
            var dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), Store.Mine); Directory.CreateDirectory(dir);
            string n = Path.GetFileNameWithoutExtension(p), to = Path.Combine(dir, n + ".hwpx"); for (int i = 2; File.Exists(to); i++) to = Path.Combine(dir, n + " (" + i + ").hwpx");
            File.Copy(p, to); Process.Start(to);
        }
        public IntPtr Main { get { return Window; } }
        public Spot Where(Step s, object doc) { return s.P == null || Icons.Of(s.P[0], 0) != Mark.Tab ? null : new Spot { Path = s.P }; }
        public bool Editing { get { return false; } } public void CancelEdit() { } public bool Reset(Lesson l) { return false; } public string Here { get { return ""; } }
        public void FocusDoc() { var w = Window; if (w != IntPtr.Zero) SetForegroundWindow(w); }

        [DllImport("user32.dll")] static extern bool IsWindowEnabled(IntPtr h);
        [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr h);
        [DllImport("ole32.dll")] static extern int GetRunningObjectTable(int r, out IRunningObjectTable t);
        [DllImport("ole32.dll")] static extern int CreateBindCtx(int r, out IBindCtx c);
        /// <summary>이미 열려 있는 한글을 찾는다</summary>
        public static object Find()
        {
            IRunningObjectTable rot; IBindCtx ctx; if (GetRunningObjectTable(0, out rot) != 0 || CreateBindCtx(0, out ctx) != 0) return null;
            IEnumMoniker en; rot.EnumRunning(out en); var m = new IMoniker[1]; object any = null;
            while (en.Next(1, m, IntPtr.Zero) == 0)
            {
                try
                {
                    string n; m[0].GetDisplayName(ctx, null, out n); if (!n.StartsWith("!HwpObject.")) continue; object o; if (rot.GetObject(m[0], out o) != 0) continue;
                    if (Com.Yes(Com.Try(() => Com.Path(o, "XHwpWindows.Active_XHwpWindow.Visible")))) { any = o; if (new HwpHost(o).Window == GetForegroundWindow()) return o; }
                }
                catch { }
            }
            return any;
        }
        [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
        public static object Launch()
        {
            var t = Type.GetTypeFromProgID("HWPFrame.HwpObject"); if (t == null) throw new Exception("이 컴퓨터에서 한글을 찾지 못했습니다.");
            var h = Activator.CreateInstance(t); Com.Set(Com.Path(h, "XHwpWindows.Active_XHwpWindow"), "Visible", true); return h;
        }
    }

    /// <summary>한글 창 오른쪽에 붙어 함께 움직이는 안내 창</summary>
    public class DockForm : Form
    {
        [StructLayout(LayoutKind.Sequential)] struct RECT { public int L, T, R, B; }
        [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out RECT r);
        [DllImport("user32.dll")] static extern bool IsWindow(IntPtr h);
        [DllImport("user32.dll")] static extern bool IsIconic(IntPtr h);
        [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
        [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr h, int c);
        [DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int w, int hh, uint f);
        [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
        readonly CoachView view = new CoachView(); readonly IHost host; readonly System.Windows.Forms.Timer follow = new System.Windows.Forms.Timer(); IntPtr hwnd; int wide; bool snapped, top, seen; int lost; float k;
        public EventWaitHandle SigUse, SigForm;
        public CoachView View { get { return view; } }
        public DockForm(object hwp, bool form) : this(new HwpHost(hwp), form) { }
        public DockForm(IHost h, bool form)
        {
            using (var g = Graphics.FromHwnd(IntPtr.Zero)) k = g.DpiX / 96f; wide = (int)(390 * k);
            host = h; Text = h.Name + " 따라하기"; FormBorderStyle = FormBorderStyle.SizableToolWindow; ShowInTaskbar = false; StartPosition = FormStartPosition.Manual; BackColor = Color.White; Size = new Size(wide, 700);
            view.Dock = DockStyle.Fill; Controls.Add(view); view.Attach(host); view.Open(form); view.Widen = z => Fit(); Fit(); follow.Interval = 200; follow.Tick += (s, e) => Follow(); Load += (s, e) => { Follow(); follow.Start(); };
        }
        /// <summary>글자를 키우면 안내 창도 넓히되 화면의 절반은 문서에 남긴다</summary>
        void Fit() { int w = (int)Math.Min(390 * k * CoachView.WideBy, Math.Max(390 * k, Screen.PrimaryScreen.WorkingArea.Width * 0.45)); if (w == wide) return; wide = w; Width = w; snapped = false; }
        void Follow()
        {
            if (IsDisposed || Disposing) { follow.Stop(); return; }
            if (SigUse != null && SigUse.WaitOne(0)) { Show(); view.Open(false); Activate(); } if (SigForm != null && SigForm.WaitOne(0)) { Show(); view.Open(true); Activate(); }
            if (hwnd == IntPtr.Zero || !IsWindow(hwnd) || lost > 0) hwnd = host.Main;
            if (hwnd == IntPtr.Zero || !IsWindow(hwnd) || !IsWindowVisible(hwnd)) { if (seen && Ed.Side) Opacity = 0; if (++lost > (seen ? Ed.Side ? 5 : 15 : 60)) { follow.Stop(); Close(); } return; }
            // 새 통합 문서처럼 창이 따로 뜨면 그 창으로 옮겨 붙는다
            if (Ed.Side && !(host is HwpHost)) { var f = GetForegroundWindow(); if (f != hwnd && Finder.Pid(f) == Finder.Pid(hwnd) && Finder.Class(f) == Finder.Class(hwnd) && IsWindowVisible(f)) { hwnd = f; snapped = false; } }
            lost = 0; seen = true; if (IsIconic(hwnd)) { if (Visible && Opacity > 0) Opacity = 0; return; }
            if (Opacity < 1) Opacity = 1;
            RECT r; GetWindowRect(hwnd, out r);
            if (!snapped)
            {
                // 처음 한 번만 한글 창을 왼쪽으로 줄여 나란히 놓는다
                snapped = true; Remember(r); var a = Screen.FromHandle(hwnd).WorkingArea; ShowWindow(hwnd, 9); SetWindowPos(hwnd, IntPtr.Zero, a.Left, a.Top, a.Width - wide, a.Height, 0x0014); GetWindowRect(hwnd, out r); Store.Set("hwp.snap", r.L + "," + r.T + "," + r.R + "," + r.B); if (Ed.Side) SetForegroundWindow(hwnd);
            }
            var area = Screen.FromHandle(hwnd).WorkingArea; int x = Math.Min(r.R, area.Right - Width), y = Math.Max(area.Top, r.T), hh = Math.Min(r.B, area.Bottom) - y;
            if (Left != x || Top != y || Height != hh) SetBounds(x, y, Width, Math.Max((int)(420 * k), hh));
            var fg = GetForegroundWindow(); uint p1, p2; GetWindowThreadProcessId(fg, out p1); GetWindowThreadProcessId(hwnd, out p2); bool want = p1 == p2 || fg == Handle;
            if (want != top) { top = want; SetWindowPos(Handle, new IntPtr(want ? -1 : -2), 0, 0, 0, 0, 0x0013); }
        }
        /// <summary>줄이기 전 한글 창의 크기. 지난번에 되돌리지 못하고 끝났으면 그때 적어 둔 값을 그대로 쓴다</summary>
        void Remember(RECT r) { if (Store.Get("hwp.was") != "" && Store.Get("hwp.snap") == r.L + "," + r.T + "," + r.R + "," + r.B) return; if (snappedOnce) return; snappedOnce = true; Store.Set("hwp.was", (IsZoomed(hwnd) ? "1" : "0") + "," + r.L + "," + r.T + "," + (r.R - r.L) + "," + (r.B - r.T)); }
        [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr h); bool snappedOnce; [DllImport("user32.dll")] static extern bool IsZoomed(IntPtr h);
        /// <summary>안내 창을 닫으면 한글 창을 원래 크기로 돌려놓는다. 그사이 사용자가 크기를 바꿨으면 건드리지 않는다</summary>
        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            base.OnFormClosing(e); try { RECT r; var w = Store.Get("hwp.was").Split(','); if (w.Length != 5 || !IsWindow(hwnd) || !IsWindowVisible(hwnd) || !GetWindowRect(hwnd, out r) || Store.Get("hwp.snap") != r.L + "," + r.T + "," + r.R + "," + r.B) return; if (w[0] == "1") ShowWindow(hwnd, 3); else SetWindowPos(hwnd, IntPtr.Zero, int.Parse(w[1]), int.Parse(w[2]), int.Parse(w[3]), int.Parse(w[4]), 0x0014); Store.Set("hwp.was", ""); Store.Set("hwp.snap", ""); } catch (Exception x) { Store.Log("restore", x); }
        }
        // 창이 활성이 아닐 때도 닫기 단추가 한 번에 듣게 한다
        protected override void WndProc(ref Message m) { if (m.Msg == 0xA1 && m.WParam.ToInt64() == 20) { BeginInvoke(new Action(Close)); return; } base.WndProc(ref m); }
        protected override bool ShowWithoutActivation { get { return true; } }
    }

#if !STORE
    public static class Program
    {
        [DllImport("user32.dll")] static extern bool SetProcessDPIAware();
        [STAThread]
        public static int Main(string[] args)
        {
            bool form = args.Contains("form"); try { SetProcessDPIAware(); } catch { }
            Application.EnableVisualStyles(); Application.SetCompatibleTextRenderingDefault(true);      // 오피스 안에서와 같은 글자 폭
            bool first; using (var one = new Mutex(true, "OfficeCoach.Hwp.One", out first)) using (var a = new EventWaitHandle(false, EventResetMode.AutoReset, "OfficeCoach.Hwp.Use")) using (var b = new EventWaitHandle(false, EventResetMode.AutoReset, "OfficeCoach.Hwp.Form"))
            {
                if (!first) { (form ? b : a).Set(); return 0; }
                Application.ThreadException += (s, e) => Store.Log("hwp", e.Exception);
                try { var h = HwpHost.Find() ?? HwpHost.Launch(); Application.Run(new DockForm(h, form) { SigUse = a, SigForm = b }); }
                catch (Exception e) { Store.Log("hwp-start", e); MessageBox.Show("한글에 연결하지 못했습니다.\n" + e.Message + "\n\n한글을 모두 닫고 HwpCoach.exe를 다시 눌러 주세요.", "한글 따라하기"); return 1; }
            }
            return 0;
        }
    }
#endif
}
