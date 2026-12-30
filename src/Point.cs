using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;

namespace OfficeCoach
{
    /// <summary>다음에 눌러야 할 곳. 문서 안의 자리(Rect)이거나 위쪽 메뉴의 단추(Path)</summary>
    public class Spot { public Rectangle Rect; public string Label = "여기를 누르세요", Text; public string[] Path; }

    // ---- 화면에서 단추를 찾는 윈도우 기능(UI Automation). 필요한 것만 순서대로 적었다
    [StructLayout(LayoutKind.Sequential)] public struct PT { public int X, Y; }
    [ComImport, Guid("30cbe57d-d9d0-452a-ab13-7ac5ac4825ee"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IUia
    {
        void a1(); void a2(); IUiaElement GetRootElement(); IUiaElement ElementFromHandle(IntPtr h); IUiaElement ElementFromPoint(PT p); void a6(); void a7(); void a8(); void a9(); void a10(); void a11(); void a12(); void a13(); void a14(); void a15(); void a16(); void a17(); void a18(); void a19(); void a20();
        [return: MarshalAs(UnmanagedType.IUnknown)] object CreatePropertyCondition(int id, [In, MarshalAs(UnmanagedType.Struct)] object value);
    }
    [ComImport, Guid("d22108aa-8ac5-49a5-837b-37bbb3d7591e"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IUiaElement { void b1(); void b2(); void b3(); IUiaArray FindAll(int scope, [MarshalAs(UnmanagedType.IUnknown)] object cond); void b5(); void b6(); void b7(); [return: MarshalAs(UnmanagedType.Struct)] object GetCurrentPropertyValue(int id); }
    [ComImport, Guid("14314595-b4bc-4055-95f2-58f2e42c9855"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IUiaArray { int Length(); IUiaElement GetElement(int i); }

    /// <summary>눌러야 할 단추를 화면에서 찾고, 방금 누른 단추의 이름을 알아낸다. 화면 스레드를 막지 않도록 따로 돈다</summary>
    public class Finder
    {
        public class Hit { public bool Open; public Rectangle R; public int Index; public string Name, Next; public int Ver; }
        public class Press { public Point At; public string Name; }
        readonly AutoResetEvent wake = new AutoResetEvent(false); volatile bool stop; string[] want; IntPtr root; int ver; readonly Queue<Point> clicks = new Queue<Point>(); readonly object gate = new object();
        public volatile Hit Found; public volatile Press Last; public static Func<IntPtr, IEnumerable<IntPtr>> Areas = Ribbon; public string Error;
        public Finder() { var t = new Thread(Loop) { IsBackground = true, Name = "OfficeCoach.Finder" }; t.SetApartmentState(ApartmentState.MTA); t.Start(); }
        public int Look(IntPtr hwnd, string[] path) { lock (gate) { root = hwnd; want = path; ver++; if (path == null) Found = null; } wake.Set(); return ver; }
        public void Clicked(Point p) { lock (gate) clicks.Enqueue(p); wake.Set(); }
        public void Stop() { stop = true; wake.Set(); }
        void Loop()
        {
            IUia u; try { u = (IUia)Activator.CreateInstance(Type.GetTypeFromCLSID(new Guid("ff48dba4-60ef-4201-aa87-54103eef594e"))); } catch (Exception e) { Error = e.Message; return; }
            try { while (!stop)
            {
                wake.WaitOne(); if (stop) return;
                while (true) { Point p; lock (gate) { if (clicks.Count == 0) break; p = clicks.Dequeue(); } try { var e = Keep(u.ElementFromPoint(new PT { X = p.X, Y = p.Y })); int t = Com.Int(e.GetCurrentPropertyValue(30003)); var n = Com.Str(e.GetCurrentPropertyValue(30005)); Last = new Press { At = p, Name = Kinds.Contains(t) ? Regex.Replace(n, @"\s*RGB\([^)]*\)", "") : "" }; } catch { } Free(); }
                string[] w; IntPtr h; int v; lock (gate) { w = want; h = root; v = ver; } if (w == null) continue;
                try { var f = Search(u, h, w); if (f != null) f.Ver = v; lock (gate) if (ver == v) Found = f; } catch (Exception e) { Error = e.Message; } Free();
            } } finally { Free(); try { Marshal.ReleaseComObject(u); } catch { } }
        }
        // 화면 요소는 쓰고 나면 이 스레드에서 바로 돌려준다. 나중에 정리 스레드가 돌려주게 두면 멈출 수 있다
        [ThreadStatic] static List<object> held;
        static T Keep<T>(T o) where T : class { if (o != null) (held ?? (held = new List<object>())).Add(o); return o; }
        static void Free() { if (held == null) return; foreach (var o in held) try { Marshal.ReleaseComObject(o); } catch { } held.Clear(); }
        // 단추, 확인란, 콤보, 목록 항목, 메뉴 항목, 탭, 나눈 단추
        static readonly int[] Kinds = { 50000, 50002, 50003, 50007, 50011, 50019, 50031 };
        /// <summary>메뉴를 연 만큼 뒤쪽 단추가 보이므로, 뒤에서부터 찾아 지금 보이는 가장 깊은 것을 고른다</summary>
        static Hit Search(IUia u, IntPtr hwnd, string[] path)
        {
            var areas = Areas(hwnd).Select(x => { try { return Keep(u.ElementFromHandle(x)); } catch { return null; } }).Where(x => x != null).ToArray();
            for (int i = path.Length - 1; i >= 0; i--) foreach (var name in Names(path[i])) foreach (var a in areas)
                    {
                        var all = Keep(a.FindAll(4, Keep(u.CreatePropertyCondition(30005, name)))); for (int k = all.Length() - 1; k >= 0; k--)
                        {
                            var e = Keep(all.GetElement(k)); if (!Kinds.Contains(Com.Int(e.GetCurrentPropertyValue(30003))) || Com.Yes(e.GetCurrentPropertyValue(30022)) || i > 0 && !Com.Yes(e.GetCurrentPropertyValue(30010))) continue; var r = Box(e.GetCurrentPropertyValue(30001)); if (r.Width < 4 || r.Height < 4) continue;
                            if (i == 0 && path.Length > 1 && Com.Yes(e.GetCurrentPropertyValue(30079))) return null;      // 탭은 맞게 열려 있는데 단추가 접혀 안 보이는 때
                            return new Hit { R = r, Index = i, Name = name, Next = i + 1 < path.Length ? path[i + 1] : null, Open = i > 0 && Com.Int(e.GetCurrentPropertyValue(30070)) == 1 };
                        }
                    }
            return null;
        }
        static Rectangle Box(object o) { var d = o as double[]; return d == null || d.Length < 4 ? Rectangle.Empty : new Rectangle((int)d[0], (int)d[1], (int)d[2], (int)d[3]); }
        /// <summary>안내에 쓰는 이름을 화면에 실제로 적힌 이름으로 바꾼다</summary>
        public static string[] Names(string p)
        {
            if (p.StartsWith("또는 ")) p = p.Substring(3); if (p == "레이아웃(표)") return new[] { "표 레이아웃", "테이블 레이아웃", "레이아웃" }; if (p == "아래에 삽입") return new[] { "아래에 행 삽입", "아래 행 삽입", "아래에 삽입" }; if (p == "수식") return new[] { "수식", "수식...", "수식…" }; if (p == "테이블 디자인") return new[] { "테이블 디자인", "디자인" }; if (p == "홈 또는 수식") return new[] { "홈" }; if (p == "자동 합계 Σ") return new[] { "합계", "자동 합계" }; if (p.StartsWith("자릿수 늘림")) return new[] { "자릿수 늘림" };
            if (p.EndsWith("내림차순 정렬")) return new[] { "내림차순 정렬", "숫자 내림차순 정렬", "텍스트 내림차순 정렬" }; if (p == "세로 또는 가로 막대형 차트 삽입") return new[] { p, "세로 막대형 또는 가로 막대형 차트 삽입" }; if (p == "글꼴 크기" || p == "글자 크기") return new[] { "글꼴 크기", "글꼴 크기:", "글자 크기", "크기" };
            var s = Regex.Replace(p, @"\s*\([^)]*\)", "").Trim(); return s == p ? new[] { p } : new[] { s, p };
        }
        public static bool Same(string a, string b) { return Names(a).Any(x => b == x || b.StartsWith(x + " ") || b.StartsWith(x + "(") || b.TrimEnd('.', '…') == x); }

        // ---- 찾을 곳을 위쪽 메뉴와 열린 메뉴 창으로 좁힌다. 문서 내용은 보지 않는다
        delegate bool Enum(IntPtr h, IntPtr l); [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr p, Enum e, IntPtr l); [DllImport("user32.dll")] static extern bool EnumWindows(Enum e, IntPtr l); [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h); [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder b, int n); [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint p); [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out RC r); [StructLayout(LayoutKind.Sequential)] struct RC { public int L, T, R, B; }
        [StructLayout(LayoutKind.Sequential)] struct GTI { public int cb, flags; public IntPtr active, focus, capture, menu, move, caret; public RC rc; }
        [DllImport("user32.dll")] static extern bool GetGUIThreadInfo(uint t, ref GTI g);
        /// <summary>다른 프로그램 창에서 지금 입력을 받는 곳</summary>
        public static IntPtr FocusOf(IntPtr main) { if (main == IntPtr.Zero) return main; uint p; var g = new GTI(); g.cb = Marshal.SizeOf(typeof(GTI)); return GetGUIThreadInfo(GetWindowThreadProcessId(main, out p), ref g) ? g.focus : IntPtr.Zero; }
        public static string Class(IntPtr h) { var b = new StringBuilder(64); GetClassName(h, b, 64); return b.ToString(); }
        /// <summary>이 종류의 보이는 창 가운데 가장 앞에 있는 것</summary>
        public static IntPtr Top(string cls) { var r = IntPtr.Zero; EnumWindows((h, l) => { if (!IsWindowVisible(h) || Class(h) != cls) return true; r = h; return false; }, IntPtr.Zero); return r; }
        public static uint Pid(IntPtr h) { uint p; GetWindowThreadProcessId(h, out p); return p; }
        static IEnumerable<IntPtr> Ribbon(IntPtr main)
        {
            var l = new List<IntPtr>(); RC m; GetWindowRect(main, out m); uint pid = Pid(main);
            EnumWindows((h, x) => { if (h != main && IsWindowVisible(h) && Pid(h) == pid && Class(h).StartsWith("Net UI")) l.Add(h); return true; }, IntPtr.Zero);
            EnumChildWindows(main, (h, x) => { RC r; if (IsWindowVisible(h) && Class(h) == "NetUIHWND" && GetWindowRect(h, out r) && r.T - m.T < (m.B - m.T) / 3 && r.R - r.L > (m.R - m.L) / 2) l.Add(h); return true; }, IntPtr.Zero);
            if (l.Count == 0) l.Add(main); return l;
        }
        /// <summary>한글: 창 전체와 열린 메뉴에서 찾는다</summary>
        public static IEnumerable<IntPtr> Whole(IntPtr main) { var l = new List<IntPtr>(); uint pid = Pid(main); EnumWindows((h, x) => { if (h != main && IsWindowVisible(h) && Pid(h) == pid) l.Add(h); return true; }, IntPtr.Zero); l.Add(main); return l; }
    }

    /// <summary>화면 위에 테두리와 짧은 말을 띄운다. 마우스와 자판은 그대로 아래 프로그램으로 간다</summary>
    class Mark2 : Form
    {
        readonly Color color; string label = ""; readonly float k; Rectangle target; int blink; readonly bool dot;
        public Mark2(Color c, bool dot) { color = c; this.dot = dot; FormBorderStyle = FormBorderStyle.None; ShowInTaskbar = false; StartPosition = FormStartPosition.Manual; AutoScaleMode = AutoScaleMode.None; BackColor = Color.Fuchsia; TransparencyKey = Color.Fuchsia; DoubleBuffered = true; using (var g = Graphics.FromHwnd(IntPtr.Zero)) k = g.DpiX / 96f; }
        protected override bool ShowWithoutActivation { get { return true; } }
        protected override CreateParams CreateParams { get { var p = base.CreateParams; p.ExStyle |= 0x20 | 0x80 | 0x8 | 0x08000000 | 0x80000; return p; } }      // 통과, 도구 창, 맨 위, 활성화 안 함, 투명
        protected override void WndProc(ref Message m) { if (m.Msg == 0x84) { m.Result = new IntPtr(-1); return; } base.WndProc(ref m); }
        public Rectangle Target { get { return Visible ? target : Rectangle.Empty; } }
        public string Label { get { return label; } }
        int S(double v) { return (int)Math.Round(v * k); }
        public Rectangle Avoid;      // 안내 창 자리. 이름표가 덮지 않게 한다
        bool side; [DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int w, int t, uint f);
        /// <summary>beside 면 이름표를 오른쪽에 붙인다. 표의 다른 칸을 가리지 않게 하려는 것이다</summary>
        public void Point(Rectangle r, string text, bool beside = false)
        {
            if (Visible) SetWindowPos(Handle, new IntPtr(-1), 0, 0, 0, 0, 0x13);      // 나중에 펼친 메뉴보다 위로
            if (Visible && r == target && text == label) { if (++blink % 2 == 0) Invalidate(); return; }
            target = r; label = text; using (var f = new Font("Malgun Gothic", 10.5f, FontStyle.Bold)) using (var g = CreateGraphics())
            {
                int p = S(5), tw = Rich.W(g, text, f) + S(16), th = f.Height + S(8); var scr = Screen.FromRectangle(r).Bounds; side = beside && r.Right + p + S(4) + tw < scr.Right && !Avoid.IntersectsWith(new Rectangle(r.Right + p, r.Y - p, tw + S(4), th)); if (side) { int hh = Math.Max(r.Height + p * 2, th); Bounds = new Rectangle(r.X - p, r.Y - p, r.Width + p * 2 + S(2) + tw, hh); if (!Visible) Show(); Invalidate(); return; } bool above = r.Bottom + p + th + S(4) > scr.Bottom; int w = Math.Max(r.Width + p * 2, tw), x = Math.Min(r.X - p, scr.Right - w), y = above ? r.Y - p - th - S(4) : r.Y - p; x = Math.Max(scr.X, x);
                Bounds = new Rectangle(x, y, w, r.Height + p * 2 + th + S(4));
            }
            if (!Visible) Show(); Invalidate();
        }
        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics; g.Clear(Color.Fuchsia); var r = new Rectangle(target.X - Left, target.Y - Top, target.Width, target.Height); int p = S(3), t = S(blink % 4 < 2 ? 4 : 3);
            using (var pen = new Pen(color, t)) if (dot) g.DrawEllipse(pen, r.X, r.Y, r.Width - 1, r.Height - 1); else g.DrawRectangle(pen, r.X - p, r.Y - p, r.Width + p * 2 - 1, r.Height + p * 2 - 1);
            using (var f = new Font("Malgun Gothic", 10.5f, FontStyle.Bold)) { int th = f.Height + S(8), tw = Rich.W(g, label, f) + S(16); bool above = r.Y > th; var b = side ? new Rectangle(Width - tw, 0, tw, th) : new Rectangle(Math.Max(0, Math.Min(r.X - p, Width - tw)), above ? 0 : Height - th, tw, th); using (var br = new SolidBrush(color)) g.FillRectangle(br, b); Rich.Text(g, label, f, b.X + S(8), b.Y + S(4), Color.White); }
        }
    }
}
