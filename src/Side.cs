#if STORE
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace OfficeCoach
{
    /// <summary>스토어판. 레지스트리에 아무것도 등록하지 않고, 열려 있는 프로그램에 밖에서 연결한다</summary>
    public class Side : Connect
    {
        CoachView view; public readonly IHost Host; readonly object app;
        public Side(string kind, object a) { app = a; Host = kind == "Excel" ? (IHost)new ExcelHost(a, this) : kind == "Word" ? new WordHost(a, this) : (IHost)new PptHost(a, this); }
        public void Use(CoachView v) { view = v; }
        public override CoachView PaneForActive() { return view; }

        delegate bool Enum(IntPtr h, IntPtr l);
        [DllImport("user32.dll")] static extern bool EnumWindows(Enum e, IntPtr l);
        [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr p, Enum e, IntPtr l);
        [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
        [DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr h, uint id, ref Guid iid, [MarshalAs(UnmanagedType.IDispatch)] out object o);
        static readonly Dictionary<string, string[]> Win = new Dictionary<string, string[]> { { "Excel", new[] { "XLMAIN", "EXCEL7" } }, { "Word", new[] { "OpusApp", "_WwG" } }, { "PowerPoint", new[] { "PPTFrameClass", "paneClassDC", "mdiClass" } } };

        /// <summary>열려 있는 프로그램을 찾는다. 가장 앞에 있는 문서 창부터 본다</summary>
        public static object Find(string kind)
        {
            var w = Win[kind]; var tops = new List<IntPtr>(); EnumWindows((h, l) => { if (IsWindowVisible(h) && Finder.Class(h) == w[0]) tops.Add(h); return true; }, IntPtr.Zero);
            foreach (var t in tops)
            {
                var kids = new List<IntPtr>(); EnumChildWindows(t, (h, l) => { if (w.Skip(1).Contains(Finder.Class(h))) kids.Add(h); return true; }, IntPtr.Zero);
                foreach (var k in kids) try { var iid = new Guid("00020400-0000-0000-C000-000000000046"); object o; if (AccessibleObjectFromWindow(k, 0xFFFFFFF0, ref iid, out o) == 0 && o != null) { var a = Com.Prop(o, "Application"); if (a != null) return a; } } catch { }
            }
            try { return Marshal.GetActiveObject(kind + ".Application"); } catch { return null; }
        }
        public static Func<string, bool> Has = kind => Type.GetTypeFromProgID(kind == "Hwp" ? "HWPFrame.HwpObject" : kind + ".Application") != null;
        public static bool Installed(string kind) { return Has(kind); }
        /// <summary>열려 있으면 그것에, 아니면 새로 열어 연결한다. 열린 문서가 없으면 빈 문서를 하나 만든다</summary>
        public static object Open(string kind)
        {
            var a = Find(kind); if (a == null) { var t = Type.GetTypeFromProgID(kind + ".Application"); if (t == null) throw new Exception("이 컴퓨터에서 " + Chooser.Label(kind) + H.Eul(Chooser.Label(kind), "을", "를") + " 찾지 못했습니다."); a = Activator.CreateInstance(t); }
            Com.Set(a, "Visible", kind == "PowerPoint" ? (object)-1 : true); if (kind == "Excel") Com.Try(() => { Com.Set(a, "UserControl", true); return null; });
            if (kind == "Excel" && Com.Int(Com.Path(a, "Workbooks.Count")) == 0) Com.Get(Com.Prop(a, "Workbooks"), "Add");
            if (kind == "Word" && Com.Int(Com.Path(a, "Documents.Count")) == 0) Com.Get(Com.Prop(a, "Documents"), "Add");
            if (kind == "PowerPoint" && Com.Int(Com.Path(a, "Presentations.Count")) == 0) { var p = Com.Get(Com.Prop(a, "Presentations"), "Add", -1); Com.Get(Com.Prop(p, "Slides"), "AddSlide", 1, Com.Get(Com.Path(p, "SlideMaster.CustomLayouts"), "Item", 1)); }
            return a;
        }
        public static DockForm Dock(string kind)
        {
            if (kind == "Hwp") return new DockForm(HwpHost.Find() ?? HwpHost.Launch(), false);
            var s = new Side(kind, Open(kind)); var f = new DockForm(s.Host, false); s.Use(f.View); return f;
        }
    }

    /// <summary>처음 화면: 어떤 프로그램을 배울지 고른다</summary>
    public class Chooser : Form
    {
        public static readonly string[] Kinds = { "Excel", "Word", "PowerPoint", "Hwp" };
        static readonly string[] Labels = { "엑셀", "워드", "파워포인트", "한글" }, What = { "표와 계산", "보고서와 이력서", "발표 자료", "공문과 안내문" };
        public static string Label(string k) { return Labels[Array.IndexOf(Kinds, k)]; }
        /// <summary>개인정보처리방침 주소. 스토어 제출 양식에 적는 주소와 같아야 한다</summary>
        const string Privacy = "https://github.com/pointspot101/OfficeCoach/blob/main/PRIVACY.md";
        readonly List<Button> buttons = new List<Button>(); readonly Label note = new Label(); DockForm dock;
        public Chooser()
        {
            float k; using (var g = Graphics.FromHwnd(IntPtr.Zero)) k = g.DpiX / 96f; Func<int, int> S = x => (int)(x * k);
            Text = Ed.Title; Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); BackColor = Color.White; ForeColor = Color.Black; FormBorderStyle = FormBorderStyle.FixedSingle; MaximizeBox = false; StartPosition = FormStartPosition.CenterScreen; ClientSize = new Size(S(440), S(520)); Font = new Font("Malgun Gothic", 10.5f);
            Controls.Add(new Label { Text = "무엇을 배울까요?", Font = new Font("Malgun Gothic", 17f, FontStyle.Bold), Location = new Point(S(28), S(40)), Size = new Size(S(384), S(36)) });
            Controls.Add(new Label { Text = "고른 프로그램이 열리고, 그 옆에 안내 창이 붙습니다.", Location = new Point(S(30), S(77)), Size = new Size(S(384), S(26)) });
            Tongues(S);
            for (int i = 0; i < 4; i++)
            {
                var kind = Kinds[i]; bool has = Side.Installed(kind); var b = new Button { Text = Labels[i] + "\n" + (has ? What[i] : "이 컴퓨터에 없습니다"), Enabled = has, FlatStyle = FlatStyle.Flat, Location = new Point(S(28 + i % 2 * 196), S(112 + i / 2 * 116)), Size = new Size(S(188), S(108)), Font = new Font("Malgun Gothic", 12f), BackColor = Color.White };
                b.FlatAppearance.BorderColor = Color.Black; b.FlatAppearance.BorderSize = 2; b.Click += (s, e) => Start(kind); buttons.Add(b); Controls.Add(b);
            }
            note.Text = Kinds.Any(Side.Installed) ? "연습하는 문서의 내용은 이 컴퓨터 안에서만 확인하며 밖으로 보내지 않습니다." : "이 앱을 쓰려면 엑셀, 워드, 파워포인트, 한글 가운데 하나가 컴퓨터에 설치되어 있어야 합니다."; note.Location = new Point(S(30), S(352)); note.Size = new Size(S(384), S(72)); Controls.Add(note);
            var small = new Font("Malgun Gothic", 9f); var link = new LinkLabel { Text = "개인정보처리방침", Font = small, LinkColor = Color.FromArgb(0x0A, 0x48, 0xC8), Location = new Point(S(28), S(430)), Size = new Size(S(384), S(22)) }; link.LinkClicked += (s, e) => { try { System.Diagnostics.Process.Start(Privacy); } catch (Exception x) { Store.Log("link", x); note.Text = "주소를 열지 못했습니다. " + Privacy; } }; Controls.Add(link);
            Controls.Add(new Label { Text = "판 1.1.0. 정보원, 안보원 캐릭터와 그림 © 2026 Pointspot101\nMicrosoft, 한글과컴퓨터와 관련 없는 별도의 앱입니다. 제품 이름은 각 회사의 상표입니다.", Font = small, ForeColor = Color.FromArgb(0x50, 0x50, 0x50), Location = new Point(S(28), S(456)), Size = new Size(S(404), S(54)) });
        }
        /// <summary>화면 언어 단추. 누르면 기억해 두고 그 언어판으로 다시 연다</summary>
        void Tongues(Func<int, int> S)
        {
            int x = 222; foreach (var l in new[] { new[] { "ko", "한국어" }, new[] { "en", "English" }, new[] { "ja", "日本語" } })
            {
                var id = l[0]; if (!System.IO.File.Exists(Program.Exe(id))) continue; var b = new Button { Text = l[1], AccessibleName = l[1], FlatStyle = FlatStyle.Flat, Font = new Font("Malgun Gothic", 8.5f, id == Ed.Lang ? FontStyle.Bold : FontStyle.Regular), BackColor = id == Ed.Lang ? Color.FromArgb(0xE8, 0xEF, 0xFF) : Color.White, Location = new Point(S(x), S(6)), Size = new Size(S(66), S(26)) };
                b.Click += (s, e) => { if (id == Ed.Lang) return; Store.Set("lang", id); Program.Next = Program.Exe(id); Close(); }; Controls.Add(b); x += 69;
            }
        }
        void Start(string kind)
        {
            var was = note.Text; note.Text = Label(kind) + H.Eul(Label(kind), "을", "를") + " 여는 중입니다."; note.Refresh(); UseWaitCursor = true;
            try { dock = Side.Dock(kind); dock.FormClosed += (s, e) => { dock = null; Show(); TopMost = true; Activate(); TopMost = false; GC.Collect(); }; dock.Show(); Hide(); note.Text = was; }
            catch (Exception e) { Store.Log("side-" + kind, e); note.Text = Label(kind) + "에 연결하지 못했습니다. 열려 있는 대화 상자나 입력 중인 칸이 있으면 닫고 다시 눌러 주세요.\n(" + e.Message + ")"; }
            finally { UseWaitCursor = false; }
        }
    }

    public static class Program
    {
        [DllImport("user32.dll")] static extern bool SetProcessDPIAware();
        [STAThread]
        public static int Main(string[] args)
        {
            try { SetProcessDPIAware(); } catch { }
            Application.EnableVisualStyles(); Application.SetCompatibleTextRenderingDefault(true);
            // 고른 언어가 없으면 윈도우 표시 언어를 따른다. 그 언어판이 들어 있지 않으면 지금 것을 그대로 연다
            var want = Store.Get("lang"); if (want == "") { var c = System.Globalization.CultureInfo.CurrentUICulture.TwoLetterISOLanguageName; want = c == "ko" || c == "ja" ? c : "en"; }
            if (want != Ed.Lang && System.IO.File.Exists(Exe(want))) { Run(Exe(want)); return 0; }
            bool first; using (new Mutex(true, "OfficeCoach.Store.One", out first)) { if (!first) return 0; Application.ThreadException += (s, e) => Store.Log("side", e.Exception); Application.Run(new Chooser()); }
            if (Next != null) Run(Next); return 0;
        }
        /// <summary>창을 닫은 뒤 이어서 열 언어판</summary>
        public static string Next;
        static void Run(string p) { System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(p) { UseShellExecute = false }); }
        public static string Exe(string lang) { var root = Ed.Lang == "ko" ? Store.AppDir : System.IO.Path.GetDirectoryName(Store.AppDir); return System.IO.Path.Combine(lang == "ko" ? root : System.IO.Path.Combine(root, lang), "OfficeCoach.exe"); }
    }
}
#endif
