using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace OfficeCoach
{
    /// <summary>안내 캐릭터. 말투와 대사는 여기서 바꾼다. 그림은 가로 8칸, 세로 2줄이고 동작 번호는 왼쪽 위부터 0</summary>
    public class Guide
    {
        public string Id, Name, Intro, Img;
        public int Pitch, Hello, End, Cheer, Slow, Wrong, Error, Watch, Lost, Menu, Type;
        public string SHello, SMenu, SWatch, SSlow, SWrong, SLost, SEnd, STypeAt, SType;
        public string[] SCheer;
        Bitmap pic;
#if STORE
        // 스토어판은 세 언어가 그림 하나를 같이 쓴다
        static System.IO.Stream Open(string n) { return System.IO.File.OpenRead(System.IO.Path.Combine(System.IO.Path.Combine(System.IO.Path.GetDirectoryName(Program.Exe("ko")), "Assets"), n)); }
#else
        static System.IO.Stream Open(string n) { return Assembly.GetExecutingAssembly().GetManifestResourceStream(n); }
#endif
        public Bitmap Pic { get { if (pic == null) using (var s = Open(Img)) using (var b = new Bitmap(s)) pic = new Bitmap(b); return pic; } }
        public static readonly Guide[] All = {
            new Guide { Id = "jung", Name = "정보원", Img = "guide-jung.png", Intro = "친절하게 알려드려요.",
                Pitch = 1, Hello = 1, End = 3, Cheer = 4, Slow = 5, Wrong = 6, Error = 7, Watch = 8, Lost = 9, Menu = 10, Type = 11,
                SHello = "안녕하세요. 제가 옆에서 안내할게요.", STypeAt = "{0}에 이렇게 따라 입력해 주세요.", SType = "이렇게 따라 입력해 주세요.", SMenu = "이 순서로 눌러 보세요.", SWatch = "하시는 동안 보고 있을게요.", SSlow = "천천히 하셔도 괜찮아요.", SWrong = "괜찮아요. 다시 해 봐요.", SLost = "아까 연습하던 문서로 돌아가 볼까요?", SEnd = "끝까지 해냈어요!", SCheer = new[] { "잘하셨어요!", "맞았어요!", "좋아요, 다음이에요." } },
            new Guide { Id = "an", Name = "안보원", Img = "guide-an.png", Intro = "짧고 정확합니다.",
                Pitch = -7, Hello = 1, End = 4, Cheer = 11, Slow = 7, Wrong = 3, Error = 2, Watch = 6, Lost = 0, Menu = 5, Type = 5,
                SHello = "안보원입니다. 기초부터 차근차근 갑시다.", STypeAt = "{0}에 그대로 입력하십시오.", SType = "그대로 입력하십시오.", SMenu = "이 순서로 누르면 됩니다.", SWatch = "지켜보고 있습니다. 진행하십시오.", SSlow = "급할 것 없습니다. 한 단계씩 갑시다.", SWrong = "괜찮습니다. 확인하고 다시 갑시다.", SLost = "아까 연습하던 문서로 돌아가 볼까요?", SEnd = "임무 완료입니다. 수고했습니다.", SCheer = new[] { "정확합니다.", "확인했습니다.", "좋습니다. 다음으로 갑시다." } } };
    }

    /// <summary>[ ] 로 감싼 글자를 흰 상자로 강조하며 줄을 바꿔 그린다</summary>
    static class Rich
    {
        const TextFormatFlags F = TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine;
        public static int W(Graphics g, string s, Font f) { return TextRenderer.MeasureText(g, s, f, new Size(99999, 999), F).Width; }
        public static void Text(Graphics g, string s, Font f, int x, int y, Color c) { TextRenderer.DrawText(g, s, f, new Point(x, y), c, F); }
        public static int Draw(Graphics g, string text, Font font, Font chip, Color color, int x0, int y0, int width, double lead, bool paint)
        {
            if (string.IsNullOrEmpty(text)) return 0;
            int lh = (int)(font.GetHeight(g) * lead), x = x0, y = y0, pad = Math.Max(2, lh / 8);
            foreach (var line in text.Split('\n'))
            {
                if (x != x0) { x = x0; y += lh; }
                foreach (Match m in Regex.Matches(line, @"\[([^\[\]]+)\]([^\s\[]*)|[^\s\[]+|\s+|\["))
                {
                    if (m.Groups[1].Success)
                    {
                        var s = m.Groups[1].Value; var tail = m.Groups[2].Value; int w = W(g, s, chip) + pad * 2, tw = tail == "" ? 0 : W(g, tail, font);
                        if (x > x0 && x + w + Math.Min(tw, width / 3) > x0 + width) { x = x0; y += lh; }
                        while (s != "")
                        {
                            int n = s.Length; while (n > 1 && W(g, s.Substring(0, n), chip) + pad * 2 > x0 + width - x) n--;
                            var part = s.Substring(0, n); w = W(g, part, chip) + pad * 2;
                            if (paint) { var r = new Rectangle(x, y + 1, w, lh - 3); using (var b = new SolidBrush(Color.White)) g.FillRectangle(b, r); using (var p = new Pen(Color.FromArgb(0xB4, 0xBA, 0xC4))) g.DrawRectangle(p, r); Text(g, part, chip, x + pad, y + (lh - chip.Height) / 2, Color.FromArgb(17, 17, 17)); }
                            x += w; s = s.Substring(n); if (s != "") { x = x0; y += lh; }
                        }
                        if (tail != "") { if (x + tw > x0 + width) { x = x0; y += lh; } if (paint) Text(g, tail, font, x + 1, y + (lh - font.Height) / 2, color); x += tw + 1; }
                    }
                    else if (m.Value.Trim() == "") { if (x > x0) x += W(g, "a a", font) - W(g, "aa", font); }
                    else
                    {
                        var s = m.Value; int w = W(g, s, font);
                        if (x > x0 && x + w > x0 + width) { x = x0; y += lh; }
                        while (s != "")
                        {
                            int n = s.Length; while (n > 1 && W(g, s.Substring(0, n), font) > x0 + width - x) n--;
                            if (paint) Text(g, s.Substring(0, n), font, x, y + (lh - font.Height) / 2, color);
                            x += W(g, s.Substring(0, n), font); s = s.Substring(n); if (s != "") { x = x0; y += lh; }
                        }
                    }
                }
            }
            return y + lh - y0;
        }
    }

    class Canvas : Control
    {
        public Action<Graphics> OnDraw;
        public Canvas() { SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true); SetStyle(ControlStyles.Selectable, false); TabStop = false; }
        protected override void OnPaint(PaintEventArgs e) { e.Graphics.Clear(BackColor); if (OnDraw != null) OnDraw(e.Graphics); }
    }

    class Btn : Button
    {
        bool down;
        public void PerformAct() { OnClick(EventArgs.Empty); }
        public Btn(string t, Action a) { Text = t; FlatStyle = FlatStyle.Flat; UseMnemonic = false; Cursor = Cursors.Hand; AutoSize = false; Click += (s, e) => a(); }
        /// <summary>마우스로 누를 때 입력 초점을 가져오지 않는다. 초점이 오가면 칸에 입력 중이던 엑셀이 굳을 수 있다. 자판으로 누르는 것은 그대로 된다</summary>
        protected override void WndProc(ref Message m)
        {
            if (m.Msg == 0x21) { m.Result = new IntPtr(3); return; }
            if (m.Msg == 0x201 || m.Msg == 0x203) { down = true; Capture = true; Invalidate(); return; }
            if (m.Msg == 0x202) { bool was = down; down = false; Capture = false; long l = m.LParam.ToInt64(); if (was && ClientRectangle.Contains((short)(l & 0xFFFF), (short)(l >> 16 & 0xFFFF)) && IsHandleCreated) BeginInvoke(new Action(() => { if (!IsDisposed) OnClick(EventArgs.Empty); })); return; }
            if (m.Msg == 0x215) down = false; base.WndProc(ref m);
        }
        public void Paint2(Color bg, Color fg, Color line) { BackColor = bg; ForeColor = fg; FlatAppearance.BorderColor = line; FlatAppearance.BorderSize = 2; }
    }

    /// <summary>네 프로그램이 함께 쓰는 안내 창. 오피스에서는 작업창 안에, 한글에서는 옆에 붙은 창 안에 들어간다</summary>
    [ComVisible(true), Guid(Ed.Pane), ProgId(Ed.Prog + ".Pane"), ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class CoachView : UserControl
    {
        static readonly Color[][] Colors = {
            new[] { Color.FromArgb(0x0A, 0x5C, 0xFF), Color.White }, new[] { Color.FromArgb(0xFF, 0xB4, 0x00), Color.FromArgb(17, 17, 17) }, new[] { Color.FromArgb(0x00, 0x7F, 0x48), Color.White },
            new[] { Color.FromArgb(0xD3, 0x20, 0x1A), Color.White }, new[] { Color.FromArgb(17, 17, 17), Color.White } };
        static readonly Color Dark = Color.FromArgb(17, 17, 17); static readonly Color[] High = { Color.Black, Color.FromArgb(0xFF, 0xE8, 0x00) };
        /// <summary>큰 글자, 고대비, 큰 단추. 네 프로그램이 같은 설정을 쓴다</summary>
        static bool HC, Big; static double Zoom = 1; public static readonly int[] Sizes = { 100, 125, 150, 200 };
        static Color Ink { get { return HC ? Color.White : Dark; } } static Color Soft { get { return HC ? Color.White : Color.FromArgb(0x55, 0x5B, 0x66); } } static Color Paper { get { return HC ? Color.Black : Color.White; } } static Color Thin { get { return HC ? Color.FromArgb(0x80, 0x80, 0x80) : Color.FromArgb(0xDD, 0xE0, 0xE5); } } static Color Edge { get { return HC ? High[1] : Color.FromArgb(0x8A, 0x90, 0x9A); } } static Color Accent { get { return HC ? High[1] : Color.FromArgb(0x0A, 0x5C, 0xFF); } } static Color Okay { get { return HC ? High[1] : Color.FromArgb(0, 0x7F, 0x48); } }
        /// <summary>글자를 키우면 창도 넓혀 달라고 알린다. 값은 100% 때의 몇 배인지</summary>
        public Action<double> Widen; public static double WideBy { get { return 1 + (Zoom - 1) * 0.7; } }

        IHost host; Icons icons; Lesson[] LS = new Lesson[0];
        Guide me; string page = "";                      // choose, list, lesson, keys
        int L, step; bool on, busy, formTab, course, hint, soft; char[] log = new char[0]; string calm = null; bool redo; string good = "", bad = "", seen = "", typed = "", cap = ""; object mark; string last = ""; int fails, pose, pos;
        DateTime cheerUntil = DateTime.MinValue, since = DateTime.Now; HashSet<string> done = new HashSet<string>();
        IntPtr lastFocus;
        readonly Panel body = new Panel(); readonly Timer tick = new Timer(), anim = new Timer();
        readonly Label title = new Label(); readonly Btn swap, tabUse, tabForm, tabCourse, recBtn, sample, keys, voice, again, speed; string told = "", heard = "";
        readonly Canvas card = new Canvas(), figure = new Canvas(), type = new Canvas(), path = new Canvas(), capView = new Canvas(), foot = new Canvas();
        readonly ListBox list = new ListBox(); readonly List<Btn> acts = new List<Btn>(), cast = new List<Btn>();
        Font fSay, fWhy, fB, fT, fChip, fSayChip, fMono; float dpi = 1;
        float k = 1;
        int S(double v) { return (int)Math.Round(v * k); }
        /// <summary>누르는 단추의 높이</summary>
        int BH(double v) { return S(v * (Big ? 1.35 : 1)); }
        static Font F(double pt, bool bold, string name = "Malgun Gothic") { return new Font(name, (float)(pt * Zoom), bold ? FontStyle.Bold : FontStyle.Regular); }
        void Looks()
        {
            int z; Zoom = int.TryParse(Store.Get("zoom"), out z) && Sizes.Contains(z) ? z / 100.0 : 1; HC = Store.Get("contrast") == "on"; Big = Store.Get("bigbtn") == "on"; k = (float)(dpi * Zoom);
            fSay = F(13.5, true); fWhy = F(10, false); fB = F(10, true); fT = F(13, true); fChip = F(9.5, true); fSayChip = F(12.5, true); fMono = F(12, true, "Consolas"); title.Font = fT; title.ForeColor = Ink;
            foreach (var c in new Control[] { this, body, list, title, figure, type, path, capView, foot }) c.BackColor = Paper; foreach (var b in new[] { swap, sample, keys, voice, again, speed, recBtn }) b.Paint2(Paper, Ink, Edge); foreach (var b in cast) b.Paint2(Paper, Ink, Edge); type.BackColor = Color.White;
        }
        void Look(string key, string value) { Store.Set(key, value); Looks(); if (Widen != null) Widen(WideBy); Go("set"); }

        public CoachView()
        {
            DoubleBuffered = true; AutoScaleMode = AutoScaleMode.None; Size = new Size(360, 700);
            using (var g = Graphics.FromHwnd(IntPtr.Zero)) dpi = g.DpiX / 96f;
            swap = new Btn("설정", () => { if (page == "set") Go(on ? "lesson" : "list"); else Go("set"); }); tabUse = new Btn("사용법", () => Tab(false)); tabForm = new Btn("서류 양식", () => Tab(true)); tabCourse = new Btn("8주 과정", () => { course = true; Go("list"); }); recBtn = new Btn("학습 기록", () => Go("rec"));
            sample = new Btn("완성본 열기", OpenSample); keys = new Btn("단축키 모음", () => Go("keys"));
            voice = new Btn("음성 끄기", ToggleVoice); again = new Btn("다시 듣기", () => { Read(true); Back(); }); speed = new Btn("속도", () => { Speech.Speed = Speech.Speed + 1; Read(true); Arrange(); Back(); });
            title.TextAlign = ContentAlignment.MiddleLeft; title.UseMnemonic = false; title.AutoEllipsis = true;
            body.Dock = DockStyle.Fill; body.HorizontalScroll.Maximum = 0; body.HorizontalScroll.Visible = false; body.AutoScroll = true;      // 가로 막대는 쓰지 않는다
            Controls.Add(body);
            figure.OnDraw = DrawFigure; type.OnDraw = g => DrawType(g, true); path.OnDraw = g => DrawPath(g, true); card.OnDraw = g => DrawCard(g, true); capView.OnDraw = g => Rich.Draw(g, CapText, fB, fChip, Ink, 0, 0, capView.Width, 1.3, true); foot.OnDraw = g => Rich.Draw(g, Foot, fWhy, fChip, Soft, 0, 0, foot.Width, 1.45, true);
            list.DrawMode = DrawMode.OwnerDrawVariable; list.BorderStyle = BorderStyle.None; list.IntegralHeight = false; list.DrawItem += DrawItem; list.MeasureItem += (s, e) => e.ItemHeight = Math.Min(250, Tall(e.Graphics, list.Items[e.Index]));
            list.MouseDown += (s, e) => { int i = e.Button == MouseButtons.Left ? list.IndexFromPoint(e.Location) : -1; if (i >= 0) { var it = list.Items[i]; BeginInvoke(new Action(() => Choose(it))); } };      // 창이 활성이 아닐 때의 첫 클릭도 받도록 누르는 순간에 연다 list.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter && list.SelectedItem != null) Choose(list.SelectedItem); };
            foreach (var w in Guide.All)
            {
                var g2 = w; var b = new Btn("", () => Meet(g2)); b.AccessibleName = w.Name + " 선택"; 
                b.Paint += (s, e) => DrawCast(e.Graphics, b, g2); cast.Add(b);
            }
            Looks();
            body.Controls.AddRange(new Control[] { title, swap, tabUse, tabForm, tabCourse, recBtn, card, figure, capView, type, path, sample, keys, voice, again, speed, list, foot }); body.Controls.AddRange(cast.ToArray());
            body.Resize += (s, e) => Arrange();
            later.Tick += (s, e) => Later2(); tick.Interval = 700; tick.Tick += (s, e) => Tick(); anim.Interval = 140; anim.Tick += (s, e) => Animate();
        }

        // ------------------------------------------------ 시작
        public void Attach(IHost h)
        {
            host = h; icons = new Icons(h); LS = h.Lessons;
            foreach (var n in Store.Get("done." + h.Kind).Split('|')) if (n != "") done.Add(n);
            L = Math.Max(0, Array.FindIndex(LS, x => x.N == Store.Get("last." + h.Kind))); formTab = LS[L].Form;
            var g = Guide.All.FirstOrDefault(x => x.Id == Store.Get("guide")); page = "";
            if (g != null) { me = g; Go("list"); } else Go("choose");
            tick.Start(); anim.Start(); StartPointing();
        }
        public IHost Host { get { return host; } }
        public void Go(string p)
        {
            page = p; if (p == "lesson") { formTab = LS[L].Form; Act(); } foreach (var x in sets) x.Visible = false;
            if (p == "set") MakeSet(); if (p == "list" || p == "keys" || p == "rec") Fill();
            GuideNow(); Arrange(); body.AutoScrollPosition = Point.Empty; Invalidate(true); Read(false);
        }
        public void Tab(bool form) { if (me == null) { formTab = form; return; } formTab = form; course = false; Go("list"); }
        /// <summary>위쪽 [따라하기] 탭의 단추를 눌렀을 때. [사용법 배우기]는 늘 안내자를 먼저 고르고 시작한다</summary>
        public void Open(bool form) { formTab = form; course = false; toList = true; Go(!form || me == null ? "choose" : "list"); }
        bool toList;      // 안내자를 고른 뒤 과정 목록으로 갈지. 연습하다가 설정에서 바꿀 때는 하던 과정으로 돌아간다
        void Meet(Guide g) { me = g; Store.Set("guide", g.Id); Go(on && !toList ? "lesson" : "list"); Back(); }
        void Fill()
        {
            list.BeginUpdate(); list.Items.Clear();
            wasW = list.Width;
            if (page == "keys") foreach (var x in KeyTable) list.Items.Add(x);
            else if (page == "rec") FillRec();
            else if (course)
            {
                list.Items.Add(new Note("한 주에 한 번, 90분입니다. " + Course.Time + "."));
                if (Ed.Kind != "") list.Items.Add(new Note("이 프로그램을 쓰는 주만 보여 줍니다."));
                foreach (var w in Course.Weeks) { if (Ed.Kind != "" && w.For(host.Kind).Length == 0) continue; list.Items.Add(new Head(w.No + "주. " + w.Title)); AddFor(w.For); if (w.With != null) list.Items.Add(new Note("함께 하기: " + w.With + ".")); list.Items.Add(new Note("혼자 해 보기: " + w.Home)); }
                foreach (var t in Course.Tracks) { list.Items.Add(new Head(t.Title)); AddFor(t.For); }
            }
            else { string u = null; for (int i = 0; i < LS.Length; i++) if (LS[i].Form == formTab) { if (LS[i].U != u) { u = LS[i].U; list.Items.Add(new Head(u)); } list.Items.Add(i); } }
            list.EndUpdate();
        }
        int wasW; class Head { public string T; public Head(string t) { T = t; } } class Note { public string T; public Note(string t) { T = t; } } class Other { public string Kind, App, N; } class Check { public int I; public string T; } class Deed { public string T; public Action Do; }
        void AddFor(Func<string, string[]> of)
        {
            foreach (var n in of(host.Kind)) { int i = Array.FindIndex(LS, x => x.N == n); if (i >= 0) list.Items.Add(i); }
            foreach (var a in Course.Apps) if (a[0] != host.Kind) foreach (var n in of(a[0])) list.Items.Add(new Other { Kind = a[0], App = a[1], N = n });
        }
        static readonly string[] Results = { "아직", "독립 수행", "힌트 후 수행", "추가 연습" }, Finals = { "문서 작성", "계산", "수정", "저장과 다시 열기" };
        void FillRec()
        {
            int n = 0; foreach (var a in Course.Apps) { var r = Rec.All(a[0]); if (r.Count == 0) continue; list.Items.Add(new Head(a[1])); foreach (var x in r) { n++; list.Items.Add(new Note(x.Name + "  (" + x.Date + ")\n" + x.Sum)); } }
            if (n == 0) list.Items.Add(new Note("아직 기록이 없습니다. 과정을 하나 시작하면 여기에 남습니다."));
            list.Items.Add(new Head("8주 과정의 마지막 확인")); list.Items.Add(new Note("누를 때마다 결과가 바뀝니다. 본인이나 강사가 직접 고릅니다.")); for (int i = 0; i < Finals.Length; i++) list.Items.Add(new Check { I = i, T = Finals[i] });
            list.Items.Add(new Head("파일로 남기기")); list.Items.Add(new Deed { T = "표 파일로 저장", Do = Export }); if (told2 != "") list.Items.Add(new Note(told2));
        }
        string told2 = "";
        void Export()
        {
            try { var dir = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), Store.Mine); System.IO.Directory.CreateDirectory(dir); var p = System.IO.Path.Combine(dir, "학습 기록 " + DateTime.Now.ToString("yyyy-MM-dd HHmm") + ".csv"); System.IO.File.WriteAllText(p, Rec.Csv(Finals, Results), new System.Text.UTF8Encoding(true)); told2 = "문서 폴더의 [오피스 따라하기]에 [" + System.IO.Path.GetFileName(p) + "]" + "로 저장했습니다. 이름이나 문서 내용은 들어 있지 않습니다."; }
            catch (Exception e) { Store.Log("export", e); told2 = "저장하지 못했습니다. " + e.Message; }
            int top = list.TopIndex; Fill(); list.TopIndex = Math.Max(top, list.Items.Count - 1);
        }
        void Choose(object it)
        {
            if (it is Deed) { ((Deed)it).Do(); return; }
            if (it is Check) { var c = (Check)it; int v; int.TryParse(Store.Get("final." + c.I), out v); Store.Set("final." + c.I, ((v + 1) % Results.Length).ToString()); list.Invalidate(); return; }
            if (it is int) { Pick((int)it); Back(); }
        }

        // ------------------------------------------------ 설정
        readonly List<Control> sets = new List<Control>(); readonly List<KeyValuePair<Label, Btn[]>> rows = new List<KeyValuePair<Label, Btn[]>>();
        void MakeSet()
        {
            foreach (var c in sets) { body.Controls.Remove(c); c.Dispose(); } sets.Clear(); rows.Clear();
            Row("글자 크기", Sizes.Select(z => Opt(z + "%", (int)Math.Round(Zoom * 100) == z, () => Look("zoom", z.ToString()))).ToArray());
            Row("색", Opt("보통", !HC, () => Look("contrast", "off")), Opt("고대비", HC, () => Look("contrast", "on")));
            Row("단추 크기", Opt("보통", !Big, () => Look("bigbtn", "off")), Opt("크게", Big, () => Look("bigbtn", "on")));
            Row("연습 방법", Opt("안내 보며 하기", !Alone, () => Look("alone", "off")), Opt("힌트 없이 하기", Alone, () => Look("alone", "on")));
            Row("누를 곳 표시", Opt("켜기", Pointing, () => { Store.Set("point", "on"); Go("set"); }), Opt("끄기", !Pointing, () => { Store.Set("point", "off"); Go("set"); }));
            Row("음성", Opt("켜기", Speech.On && Speech.Ready, () => { if (!(Speech.On && Speech.Ready)) ToggleVoice(); Go("set"); }), Opt("끄기", !(Speech.On && Speech.Ready), () => { if (Speech.On) Speech.On = false; Go("set"); }));
            if (Speech.On && Speech.Ready) Row("읽는 속도", Speech.Speeds.Select((t, i) => Opt(t, Speech.Speed == i, () => { Speech.Speed = i; Speech.Say(me == null ? "jung" : me.Id, me == null ? 0 : me.Pitch, "이 속도로 읽습니다."); Go("set"); })).ToArray());
            Row("안내자", Opt("바꾸기", false, () => { toList = false; Go("choose"); })); Row("더 보기", Opt("단축키 모음", false, () => Go("keys")), Opt("학습 기록", false, () => Go("rec")));
        }
        Btn Opt(string t, bool sel, Action a) { var b = new Btn(t, () => BeginInvoke(a)) { Font = fB }; b.Paint2(sel ? Accent : Paper, sel ? HC ? Color.Black : Color.White : Ink, sel ? Accent : Edge); b.AccessibleName = t + (sel ? ", 선택됨" : ""); return b; }
        void Row(string t, params Btn[] b) { var l = new Label { Text = t, Font = fB, ForeColor = Ink, BackColor = Paper, AutoSize = false, UseMnemonic = false }; rows.Add(new KeyValuePair<Label, Btn[]>(l, b)); sets.Add(l); sets.AddRange(b); body.Controls.Add(l); body.Controls.AddRange(b); }
        static bool Alone { get { return Store.Get("alone") == "on"; } }
        public void Pick(int i) { L = i; on = false; redo = false; hint = false; good = bad = ""; Store.Set("last." + host.Kind, LS[L].N); Go("lesson"); }
        void OpenSample()
        {
            var p = Store.Sample(host.Kind, LS[L]);
            try { if (!System.IO.File.Exists(p)) throw new Exception("완성본 파일이 없습니다. 압축을 다시 풀어 주세요."); host.OpenSample(Store.Lend(p, LS[L])); }
            catch (Exception e) { Store.Log("sample", e); bad = "완성본을 열지 못했습니다. " + e.Message; Act(); Arrange(); Invalidate(true); }
        }

        // ------------------------------------------------ 진행
        Step Cur { get { return step < LS[L].S.Length ? LS[L].S[step] : null; } }
        /// <summary>과정을 시작한다. 쓰던 문서에는 손대지 않고, 내용이 있으면 새 문서에서 시작한다</summary>
        public void Start() { ver++; tries = 0; if (host.Editing) { if (!on) { bad = "칸에 입력하는 중입니다. [Enter]를 누른 뒤 [시작하기]를 다시 눌러 주세요."; Refresh2(); return; } host.CancelEdit(); Later(); return; } Go2(); }
        int tries; readonly Timer later = new Timer();
        /// <summary>입력 상태가 풀릴 때까지 조금씩 기다렸다가 다시 시작한다</summary>
        void Later() { later.Interval = 150; later.Start(); }
        void Later2() { later.Stop(); if (host == null || IsDisposed) return; if (!host.Editing) { Go2(); return; } if (++tries < 14) { if (tries % 4 == 0) host.CancelEdit(); later.Start(); return; } bad = "엑셀이 칸 입력 상태입니다. 시트의 빈 칸을 한 번 누르고 [Esc]를 누른 뒤 [처음부터]를 다시 눌러 주세요."; Refresh2(); }
        void Go2()
        {
            busy = true;
            try
            {
                if (!(on && host.Reset(LS[L])) )
                {
                    if (!host.Blank())
                    {
                        var v = host.NewDoc(this);
                        if (v != null && v != this) { on = false; good = bad = ""; v.me = me; v.done = done; v.L = L; v.Begin(); busy = false; Go("lesson"); return; }
                    }
                    Begin();
                }
                else Begin(true);
            }
            catch (Exception e) { Store.Log("start", e); on = false; bad = "시작하지 못했습니다. 셀이나 글을 편집 중이면 Esc를 누르고, 위쪽에 [편집 사용]이 보이면 누른 뒤 다시 해 주세요. (" + e.Message + ")"; }
            busy = false; Go("lesson"); Back();
        }
        void Begin(bool same = false) { hold = false; fresh = false; helped = false; log = new string('.', LS[L].S.Length).ToCharArray(); redo = false; step = 0; good = bad = ""; last = ""; fails = 0; tap = ""; hereWas = null; if (!same) host.Begin(LS[L]); on = true; Enter(host.Read(LS[L])); Store.Set("last." + host.Kind, LS[L].N); page = "lesson"; formTab = LS[L].Form; heard = ""; Act(); GuideNow(); Arrange(); Invalidate(true); Read(false); }
        new void Enter(object d) { var s = Cur; mark = null; hint = soft = false; calm = null; if (s != null && s.Hint != null && d != null && !(d is string)) calm = Tip(s, d); if (s != null && s.Start != null && d != null && !(d is string)) mark = s.Start(d); }
        static string Tip(Step s, object d) { try { return s.Hint == null ? null : s.Hint(d); } catch (COMException) { throw; } catch (Exception) { return null; } }
        /// <summary>메뉴 순서와 설명을 숨기고 스스로 해 보게 하는지</summary>
        bool Solo { get { return LS[L].Solo || Alone; } }
        new bool Hide { get { return on && Cur != null && Solo && !hint; } }
        int Skipped { get { return log.Count(c => c == 'X'); } }
        /// <summary>단계 결과를 남긴다. 이미 해낸 단계의 기록은 바꾸지 않는다</summary>
        void Log(char c) { if (step >= log.Length || log[step] != '.' && log[step] != 'X') return; log[step] = c; Rec.Save(host.Kind, LS[L].N, new string(log)); }
        void Next() { step++; if (redo) { while (step < log.Length && log[step] != 'X') step++; } }
        void Pass(object d, char how = ' ')
        {
            Log(how != ' ' ? how : Solo ? hint || helped ? 'H' : 'S' : 'G'); helped = false;
            tap = ""; hold = false; good = string.IsNullOrEmpty(Cur.O) ? "잘했습니다." : Cur.O; bad = ""; cheerUntil = DateTime.Now.AddSeconds(1.8); Next(); if (d == null) mark = null; Enter(d);
            // 건너뛴 단계가 있으면 완료로 치지 않는다
            if (Cur == null && !log.Contains('X') && !log.Contains('.') && done.Add(LS[L].N)) Store.Set("done." + host.Kind, string.Join("|", done.ToArray()));
        }
        bool helped;
        // 아래 단추들은 문서를 읽지 않고 바로 움직인다. 엑셀이 바빠도 멈추지 않게 하려는 것이다. 문서 확인은 다음 차례의 Tick 이 한다
        int ver; bool fresh, hold;
        void Moved(string t) { ver++; busy = false; good = t; bad = ""; last = null; hint = soft = false; calm = null; mark = null; fresh = true; Refresh2(); Back(); }
        void Manual() { if (Cur == null) return; ver++; busy = false; hold = false; Pass(null, 'C'); fresh = true; Refresh2(); Back(); }
        void ShowHint() { hint = true; Refresh2(); Back(); }
        void Skip() { if (Cur == null) return; if (log[step] == '.') Log('X'); helped = hold = false; Next(); Moved("이 단계는 건너뛰었습니다. 나중에 다시 할 수 있습니다."); }
        /// <summary>앞 단계로 간다. 이미 되어 있어도 저절로 넘어가지 않고, 다시 해 보거나 [다음]을 누를 때까지 기다린다</summary>
        void Prev() { if (step == 0) return; redo = false; step--; hold = true; Moved("앞 단계로 왔습니다. 다시 해 보거나, 그대로 두려면 [다음]을 누르세요."); }
        void Forward() { if (Cur == null) return; hold = false; step++; hold = Cur != null && log[step] != '.' && log[step] != 'X'; Moved(hold ? "이미 한 단계입니다." : ""); }
        void Again() { int i = Array.IndexOf(log, 'X'); if (i < 0) return; redo = true; hold = false; step = i; Moved("건너뛰었던 단계입니다."); }
        void Refresh2() { Act(); GuideNow(); Arrange(); Invalidate(true); Read(false); }

        // ------------------------------------------------ 음성
        void ToggleVoice()
        {
            if (!Speech.Ready) { Speech.Recheck(); if (!Speech.Ready) { bad = "이 컴퓨터에 한국어 음성이 없습니다. 윈도우 [설정], [시간 및 언어], [음성]에서 한국어 음성을 추가한 뒤 다시 눌러 주세요."; Refresh2(); Back(); return; } Speech.On = true; bad = ""; Refresh2(); }
            else Speech.On = !Speech.On;
            heard = ""; if (Speech.On) Read(true); Arrange(); Back();
        }
        /// <summary>단계나 안내문이 바뀌었을 때 한 번만 읽는다. again 이면 지금 안내를 다시 읽는다</summary>
        void Read(bool again)
        {
            if (me == null || host == null || !Speech.On) return; if (page != "lesson" || !on) { if (heard != "") { heard = ""; Speech.Stop(); } if (!again || page != "lesson") return; }
            var s = Cur; var key = L + "|" + step + "|" + on + "|" + bad + hint; if (!again && key == heard) return; bool moved = heard != "" && !heard.StartsWith(L + "|" + step + "|"); heard = key; string t;
            var p = new List<string>();
            if (bad != "") { bool lost = bad.StartsWith("아래쪽 시트") || bad.StartsWith("연습하던"); p.Add(lost ? me.SLost : me.SWrong); if (!System.IO.File.Exists(Speech.Clip(me.Id, p[0]))) p.Add(bad); }      // 오류 글은 그때그때 달라 캐릭터 목소리로는 다독이는 말만 하고, 고칠 곳은 화면에서 읽게 한다
            else if (!on) { p.Add(LS[L].N + "."); p.Add(StartNote); }
            else if (s == null) p.Add(Skipped > 0 ? "끝까지 왔습니다. 건너뛴 단계가 있습니다." : me.SEnd);
            else { if (moved && !again && DateTime.Now < cheerUntil) { p.Add(me.SCheer[step % me.SCheer.Length]); if (good != "" && good != "잘했습니다.") p.Add(good); } p.Add(s.Q); if (Hide) p.Add("막히면 힌트 보기를 누르세요."); else if (!string.IsNullOrEmpty(s.W)) p.Add(s.W); }
            t = string.Join(" ", p.ToArray()); Speech.Say(me.Id, me.Pitch, p.ToArray()); told = t;
        }

        static bool Holds(Func<object, object, bool> c, object d, object m) { try { return c(d, m); } catch (COMException) { throw; } catch (Exception) { return false; } }
        public void Tick()
        {
            if (host == null || IsDisposed) return;
            var f = GetFocus(); if (f != IntPtr.Zero && !Mine(f)) lastFocus = f;
            if (!Shown && heard != "") { heard = ""; Speech.Stop(); }
            if (page != "lesson" || !on || busy || Cur == null || !Shown || MouseButtons != MouseButtons.None || InMenu()) return;
            if (host.Kind != "Excel" && IdleMs() < 450) return;      // 글자를 치는 동안에는 문서를 읽지 않는다
            if (host.Editing) { if (++typing % 8 != 0) { Wait(typing > 11); return; } } else { typing = 0; Wait(false); }
            busy = true; int mine = ver; var was = step + "|" + bad + soft + hold;
            try
            {
                if (Far && host.Kind != "Excel" && !stir[0] && (DateTime.Now - readAt).TotalSeconds < 4) return;      // 손댄 것이 없으면 다시 읽지 않는다
                stir[0] = false; readAt = DateTime.Now; object x; bool cut; x = Look2(() => host.Read(LS[L]), out cut); if (cut) { stir[0] = true; return; }
                if (x == null || mine != ver) return;
                if (fresh && !(x is string)) { fresh = false; Enter(x); }
                doc = x; if (hold && Cur != null && !Cur.Manual && !(x is string) && !Holds(Cur.C, x, mark)) hold = false;      // 되돌리거나 고치기 시작하면 다시 확인한다
                fails = 0;
                if (x is string) bad = (string)x;
                else
                {
                    if (bad.StartsWith("아래쪽 시트") || bad.StartsWith("연습하던") || bad.StartsWith("문서를 읽지")) bad = "";
                    bool moved = false;
                    while (Cur != null && !hold && !Cur.Manual && Holds(Cur.C, x, mark)) { Pass(x); moved = true; }
                    var s = Cur; var xl = x as IXl; var now = s != null && s.K != null && xl != null ? xl.f(s.K) : "";
                    if (s != null && s.K != null && xl != null && !moved && last != null && now != last) bad = now == "" ? "" : Why(s, now, xl.v(s.K), Tip(s, x));
                    last = now;
                    if (s != null && !moved)
                    {
                        // 수식은 Enter 를 누르면 바로, 나머지는 손을 멈추고 잠시 지났을 때 다시 볼 곳을 알려 준다
                        var tip = Tip(s, x); if (tip == null) { if (bad == calm && calm != null || bad != "" && bad == shown) bad = ""; calm = null; } else if (tip != calm && (s.A != null && s.A.Contains(":= =") || IdleMs() > 6000)) { bad = tip; calm = tip; }
                        if (tip != null && bad == tip) { shown = tip; helped = true; } soft = s.Soft != null && Holds((a, b) => s.Soft(a), x, null);
                    }
                }
            }
            catch (Exception e) { if (++fails == 15) { Store.Log("read", e); bad = "문서를 읽지 못하고 있습니다. 입력 중이면 Enter를 누르고, 열린 창이 있으면 닫아 주세요."; } }
            finally { if (mine == ver) busy = false; if (mine == ver) { if (was != step + "|" + bad + soft + hold) Refresh2(); else GuideNow(); } }
        }
        // ---- 옆에 붙는 방식(스토어판): 손댄 때를 알아내고, 누르는 순간 읽기를 끊는다
        bool Far { get { return Ed.Side && host != null && host.Kind != "Hwp"; } }
        readonly bool[] stir = { true, true }; DateTime readAt, stirAt; uint lastIn; Point lastPos;
        void Watch(bool click) { var i = new LII { cb = 8 }; GetLastInputInfo(ref i); var p = MousePosition; if (click || i.t != lastIn && p == lastPos) { stir[0] = stir[1] = true; stirAt = DateTime.Now; } lastIn = i.t; lastPos = p; }
        object Look2(Func<object> f, out bool cut)
        {
            cut = false; if (!Far) return f(); Com.Cut = false; Com.Guard = () => GetAsyncKeyState(1) < 0 || InMenu();
            try { var r = f(); cut = Com.Cut; return r; } catch (Exception) { if (!Com.Cut) throw; cut = true; return null; } finally { Com.Guard = null; Com.Cut = false; }
        }
        string shown = ""; int typing; object doc;
        /// <summary>칸에 오래 머물러 있으면 Enter 를 눌러야 확인된다고 알려 준다</summary>
        void Wait(bool show) { const string T = "칸에 입력하는 중입니다. 다 썼으면 [Enter]를 누르세요. 잘못 들어갔으면 [Esc]를 누르세요."; if (show && bad == "") { bad = T; Refresh2(); } else if (!show && bad == T) { bad = ""; Refresh2(); } }
        static string Why(Step s, string f, V v, string tip)
        {
            if (v.IsText && v.ToString().StartsWith("#")) return v + " 오류입니다. 함수 이름, 괄호, 쉼표, 큰따옴표를 확인하세요.";
            if (H.Rx(@"^\(*([A-Z]+\(|[A-I]\d+[-*+/&])", f.ToUpperInvariant())) return "수식은 맨 앞에 = 가 있어야 합니다.";
            return tip ?? s.M ?? s.K + "의 내용이 안내와 다릅니다. 다시 확인해 보세요.";
        }

        // ------------------------------------------------ 캐릭터
        static string Typing(Step s)
        {
            if (s == null) return ""; if (s.T != null) return s.T; if (s.K == null) return "";
            var m = Regex.Matches(s.Q, @"\[([^\]]+)\]"); if (m.Count == 0) return "";
            var t = m[m.Count - 1].Groups[1].Value; return Regex.IsMatch(t, @"^[A-I]\d+$") ? "" : t;
        }
        void GuideNow()
        {
            if (me == null || host == null) return;
            var s = on ? Cur : null; var key = L + "|" + step + "|" + on + "|" + bad; if (key != seen) { seen = key; since = DateTime.Now; }
            bool cheer = DateTime.Now < cheerUntil, slow = on && s != null && (DateTime.Now - since).TotalSeconds > 40; var t = page == "lesson" ? Typing(s) : ""; if (Hide && t.StartsWith("=")) t = "";
            int n = me.Hello; var c = me.SHello;
            if (page == "lesson")
            {
                if (bad != "") { bool lost = bad.StartsWith("아래쪽 시트") || bad.StartsWith("연습하던"); n = lost ? me.Lost : bad.Contains("오류") ? me.Error : me.Wrong; c = lost ? me.SLost : me.SWrong; }
                else if (on && s == null) { n = Skipped > 0 ? me.Watch : me.End; c = Skipped > 0 ? "건너뛴 단계만 더 하면 완료예요." : me.SEnd; }
                else if (s != null)
                {
                    if (t != "") { n = me.Type; var at = s.At ?? s.K; c = at != null ? string.Format(me.STypeAt, at) : me.SType; }
                    else if (Hide) { n = me.Watch; c = "혼자 해 보세요. 막히면 [힌트 보기]를 누르세요."; }
                    else if (s.P != null) { n = me.Menu; c = me.SMenu; }
                    else { n = me.Watch; c = me.SWatch; }
                    if (slow) { n = me.Slow; if (t == "" && s.P == null) c = me.SSlow; }
                    if (cheer) { n = me.Cheer; c = me.SCheer[step % me.SCheer.Length]; }
                }
            }
            if (n != pose) { pose = n; figure.AccessibleName = "안내하는 " + me.Name; figure.Invalidate(); }
            if (c != cap) { cap = c; capView.AccessibleName = c; if (page == "lesson") Arrange(); capView.Invalidate(); }
            if (t != typed) { typed = t; pos = 0; type.AccessibleName = t; Arrange(); type.Invalidate(); }
        }
        void Animate()
        {
            if (typed == "" || page != "lesson" || !Visible) return;
            if (!SystemInformation.UIEffectsEnabled) { if (pos != typed.Length) { pos = typed.Length; type.Invalidate(); } return; }
            pos = pos > typed.Length + 18 ? 0 : pos + 1; if (pos <= typed.Length) type.Invalidate();
        }

        // ------------------------------------------------ 화면 배치
        public const string NoteExcel = "시작하면 연습용 새 시트가 생깁니다. 저장된 파일이 열려 있으면 새 통합 문서에서 시작합니다. 쓰던 내용은 건드리지 않습니다.", NoteOther = "빈 문서면 여기서 바로 시작하고, 내용이 있으면 새 문서를 만들어 시작합니다. 쓰던 문서는 건드리지 않습니다.";
        string StartNote
        {
            get
            {
                if (host.Kind == "Excel") return NoteExcel;
                return NoteOther;
            }
        }
        string Foot { get { return page == "set" ? "안내 목소리는 AI로 만든 음성입니다." : page == "choose" ? "안내자는 언제든 바꿀 수 있고 진도는 그대로 이어집니다." : "직접 하면 자동으로 확인하고 다음으로 넘어갑니다. " + (host != null && host.Kind == "Excel" ? "셀 입력은 Enter를 눌러야 확인됩니다. " : "입력을 잠깐 멈추면 확인합니다. ") + "문서 내용은 이 컴퓨터 안에서만 확인합니다."; } }
        void Act()
        {
            foreach (var b in acts) { card.Controls.Remove(b); b.Dispose(); } acts.Clear();
            var l = LS[L]; var s = on ? Cur : null; bool end = on && s == null;
            if (end) { if (Skipped > 0) Add("건너뛴 단계 하기", Again, true); if (L < LS.Length - 1) Add("다음 과정", () => { Pick(L + 1); Start(); }, Skipped == 0); if (l.Form) Add("완성본과 비교", OpenSample, false); Add("다시 하기", Start, false); }
            else if (s != null) { /* 저절로 생겼다 사라지는 단추는 뒤에 둔다. 앞에 두면 누르려던 단추가 밀려 빗나간다 */ if (s.Manual) Add("해 봤어요", Manual, true); Add("건너뛰기", Skip, false); if (step > 0) Add("이전", Prev, false); Add("처음부터", Start, false); if (!s.Manual && soft) Add(s.SoftText, Manual, true); if (hold) Add("다음", Forward, true); if (Hide && (s.P != null || s.W != null || s.T != null)) Add("힌트 보기", ShowHint, true); }
            else { Add("시작하기", Start, true); if (l.Form) Add("완성본 먼저 보기", OpenSample, false); }
            sample.Visible = false;
        }
        void Add(string t, Action a, bool main)
        {
            var c = Tone; var b = new Btn(t, a) { Font = fB }; b.Paint2(main ? HC ? c[1] : Color.White : c[0], main ? Dark : c[1], main && !HC ? Color.White : c[1]); acts.Add(b); card.Controls.Add(b);
        }
        Color[] Tone { get { if (HC) return High; var units = LS.Select(x => x.U).Distinct().ToList(); return Colors[LS[L].Form ? 4 : units.IndexOf(LS[L].U) % 4]; } }
        bool arranging;
        void Arrange() { if (Arrange(false)) Arrange(true); }
        /// <summary>내용이 길어 세로 막대가 필요하면 true. 그때는 막대 너비만큼 좁혀 다시 놓는다</summary>
        bool Arrange(bool narrow)
        {
            if (arranging || host == null && page == "" || IsDisposed) return false; arranging = true; bool more = false; body.SuspendLayout();
            try
            {
                bool lesson = page == "lesson", ch = page == "choose", li = page == "list" || page == "keys" || page == "rec", st = page == "set"; int m = S(12), w = Math.Max(S(200), narrow ? Math.Min(body.ClientSize.Width, body.Width - SystemInformation.VerticalScrollBarWidth) - S(2) : body.Width), iw = w - m * 2, y = S(10) + body.AutoScrollPosition.Y;
                title.Text = ch ? "누구와 배울까요?" : page == "keys" ? "단축키 모음" : page == "rec" ? "학습 기록" : st ? "설정" : me == null ? "" : me.Name + (H.Eul(me.Name, "과 ", "와 ")) + host.Name;
                int sw = ch ? 0 : S(64); swap.Text = st ? "닫기" : "설정"; swap.Font = fWhy; title.SetBounds(m, y, iw - sw, BH(34)); swap.Visible = !ch; swap.SetBounds(w - m - sw, y, sw, BH(34)); y += BH(34) + S(8);
                tabUse.Visible = tabForm.Visible = tabCourse.Visible = !ch && !st;
                if (!ch && !st) { int tw = (iw - S(8)) / 3, q = 0; foreach (var b in new[] { tabUse, tabForm, tabCourse }) { b.SetBounds(m + q++ * (tw + S(4)), y, tw, BH(38)); bool sel = page != "keys" && page != "rec" && (b == tabCourse ? course && page == "list" : !(course && page == "list") && b == tabForm == formTab); b.Font = fB; b.Paint2(sel ? HC ? High[1] : Dark : Paper, sel ? HC ? Color.Black : Color.White : Ink, HC ? High[1] : Dark); } y += BH(38) + S(8); }
                if (st) using (var g = CreateGraphics()) foreach (var row in rows)
                { row.Key.Visible = true; row.Key.SetBounds(m, y, iw, fB.Height + S(4)); y += fB.Height + S(6); int x = m; foreach (var b in row.Value) { b.Visible = true; int bw = Rich.W(g, b.Text, fB) + S(22); if (x > m && x + bw > w - m) { x = m; y += BH(36) + S(6); } b.SetBounds(x, y, Math.Min(bw, iw), BH(36)); x += bw + S(6); } y += BH(36) + S(12); }
                foreach (var b in cast) b.Visible = ch;
                if (ch) { int cw = (iw - S(10)) / 2; for (int i = 0; i < cast.Count; i++) cast[i].SetBounds(m + i * (cw + S(10)), y, cw, S(262)); y += S(276); }
                card.Visible = figure.Visible = capView.Visible = lesson; type.Visible = lesson && typed != ""; path.Visible = lesson && on && Cur != null && Cur.P != null && !Hide; keys.Visible = voice.Visible = lesson; recBtn.Visible = page == "list"; foot.Visible = !st || Speech.Pack; again.Visible = speed.Visible = lesson && Speech.On && Speech.Ready; list.Visible = li; sample.Visible = false;
                using (var g = CreateGraphics())
                {
                    if (li) { int foth = Rich.Draw(g, Foot, fWhy, fChip, Soft, 0, 0, iw, 1.45, false); int rb = page == "list" ? BH(34) + S(8) : 0; list.SetBounds(m, y, iw, Math.Max(S(160), body.Height - y - foth - rb - S(24))); if (Math.Abs(wasW - list.Width) > 1) { int top = list.TopIndex; Fill(); if (top >= 0 && top < list.Items.Count) list.TopIndex = top; } y = list.Bottom + S(10); if (rb > 0) { recBtn.Font = fWhy; recBtn.SetBounds(m, y, Rich.W(g, recBtn.Text, fWhy) + S(24), BH(34)); y += rb; } }
                    if (lesson)
                    {
                        card.BackColor = Tone[0]; card.Width = w; int h = DrawCard(g, false), bx = S(14), by = h;
                        foreach (var b in acts) { int bw = Rich.W(g, b.Text, fB) + S(28); if (bx > S(14) && bx + bw > w - S(12)) { bx = S(14); by += BH(38) + S(6); } b.SetBounds(bx, by, bw, BH(38)); bx += bw + S(8); }
                        badY = by + BH(38) + S(12); card.SetBounds(0, y, w, bad == "" ? badY + S(2) : badY + Rich.Draw(g, bad, fB, fChip, Dark, 0, 0, w - S(48), 1.4, false) + S(26)); y = card.Bottom;
                        int fx = S(4), fw = S(120), fh = S(170), sx = fx + fw + S(6), side = w - sx - m, sy = y + S(20);
                        figure.SetBounds(0, y, fx + fw, fh + S(18)); capView.SetBounds(sx, sy, side, Rich.Draw(g, CapText, fB, fChip, Ink, 0, 0, side, 1.3, false)); sy = capView.Bottom + S(8);
                        // 입력할 글이 길면 캐릭터 아래로 내려 넓게 보여 준다
                        bool wide = typed.Length > 60 || typed.Contains("\n") && typed.Split('\n').Max(x => x.Length) > 13; int below = Math.Max(figure.Bottom, sy) + S(8);
                        if (type.Visible && !wide) { type.Width = side; type.SetBounds(sx, sy, side, DrawType(g, false)); sy = type.Bottom + S(8); }
                        if (path.Visible) { path.Width = side; path.SetBounds(sx, sy, side, DrawPath(g, false)); sy = path.Bottom + S(8); }
                        below = Math.Max(figure.Bottom + S(6), sy);
                        if (type.Visible && wide) { type.Width = iw; type.SetBounds(m, below, iw, DrawType(g, false)); below = type.Bottom + S(10); }
                        y = below; voice.Text = !Speech.Ready ? "음성 켜기" : Speech.On ? "음성 끄기" : "음성 켜기"; speed.Text = "속도: " + Speech.Speeds[Speech.Speed]; int kx = m;
                        foreach (var b in new[] { voice, again, speed, keys }) { if (!b.Visible && b != voice && b != keys && !(Speech.On && Speech.Ready)) continue; b.Font = fWhy; int bw = Rich.W(g, b.Text, fWhy) + S(18); if (kx > m && kx + bw > w - m) { kx = m; y += BH(34) + S(6); } b.SetBounds(kx, y, bw, BH(34)); kx += bw + S(6); }
                        y += BH(34) + S(10);
                    }
                    if (st && !Speech.Pack) foot.SetBounds(m, y, iw, S(4)); else foot.SetBounds(m, y, iw, Rich.Draw(g, Foot, fWhy, fChip, Soft, 0, 0, iw, 1.45, false) + S(6));
                }
                more = foot.Bottom - body.AutoScrollPosition.Y > body.Height;
            }
            finally { body.ResumeLayout(narrow || !more); arranging = false; }
            return more;
        }

        // ------------------------------------------------ 그리기
        int badY;
        int DrawCard(Graphics g, bool paint)
        {
            var l = LS[L]; var s = on ? Cur : null; bool end = on && s == null; var c = Tone; int m = S(14), w = card.Width - m * 2, y = S(14), n = l.S.Length;
            if (paint) for (int i = 0; i < n; i++) { float bw = (w - (n - 1) * S(3)) / (float)n; using (var b = new SolidBrush(on && i < step && !(i < log.Length && log[i] == 'X') ? c[1] : Color.FromArgb(85, c[1]))) g.FillRectangle(b, m + i * (bw + S(3)), y, bw, S(6)); }
            y += S(16);
            if (on && good != "") { y += Rich.Draw(g, good, fWhy, fChip, c[1], m, y, w, 1.4, paint) + S(6); if (paint) using (var p = new Pen(Color.FromArgb(150, c[1]))) g.DrawLine(p, m, y, m + w, y); y += S(8); }
            var say = end ? Skipped > 0 ? l.N + ", 일부 완료. 건너뛴 단계 " + Skipped + "개" : l.N + " 완료!" : s != null ? s.Q : l.N; 
            int lead = s == null || Hide ? 0 : Lead(g, s, m, y, paint), sayH = Rich.Draw(g, say, fSay, fSayChip, c[1], m + lead, y, w - lead, 1.42, paint); y += Math.Max(sayH, lead == 0 ? 0 : S(46)) + S(8);
            var why = end ? l.E : s != null ? Hide ? null : s.W : l.Solo ? "힌트 없이 혼자 만들어 보는 과제입니다. 막히면 언제든 [힌트 보기]를 누르세요. " + StartNote : StartNote; if (!string.IsNullOrEmpty(why)) y += Rich.Draw(g, why, fWhy, fChip, c[1], m, y, w, 1.5, paint) + S(6);
            // 안내는 단추 아래에 둔다. 위에 끼워 넣으면 단추가 갑자기 밀려난다
            if (bad != "" && paint) { int h = Rich.Draw(g, bad, fB, fChip, Dark, 0, 0, w - S(20), 1.4, false); using (var b = new SolidBrush(Color.White)) g.FillRectangle(b, m, badY, w, h + S(12)); Rich.Draw(g, bad, fB, fChip, Color.FromArgb(0xA8, 0x13, 0x0D), m + S(10), badY + S(6), w - S(20), 1.4, true); }
            return y + S(4);
        }
        /// <summary>지금 눌러야 할 것을 지시문 앞에 크게 보여 준다. 차지한 너비를 돌려준다</summary>
        int Lead(Graphics g, Step s, int x, int y, bool paint)
        {
            string id = null, key = null;
            if (s.P != null) for (int i = 0; i < s.P.Length && id == null && key == null; i++) { var k = Icons.Of(s.P[i], i); if (k == Mark.Icon) id = s.P[i]; else if (k == Mark.Key) key = Icons.KeyText(s.P[i]); }
            if (id == null && key == null) { var m = Regex.Match(s.Q, @"\[((?:Ctrl|Alt|Shift)(?: \+ [^\]]+)+|F\d{1,2})\]"); if (m.Success) key = m.Groups[1].Value; }
            if (id == null && key == null) id = Typing(s) != "" ? "type" : Regex.IsMatch(s.Q, "끌|선택|채우") ? "drag" : "click";
            int side = S(46); if (paint) using (var b = new SolidBrush(Color.White)) g.FillRectangle(b, x, y, side, side);
            if (id != null) { icons.Draw(g, id, new Rectangle(x + S(7), y + S(7), S(32), S(32)), !paint); return side + S(10); }
            // 자판은 한 줄에 하나씩, 세 개까지
            if (paint) { var ks = key.Split(new[] { " + " }, StringSplitOptions.None); int h = ks.Length == 1 ? S(26) : ks.Length == 2 ? S(20) : S(14), at = y + (side - ks.Length * h - (ks.Length - 1)) / 2; using (var f = new Font("Malgun Gothic", ks.Length == 1 ? 10f : ks.Length == 2 ? 8.5f : 6.5f, FontStyle.Bold)) foreach (var q in ks) { int kw = Icons.Keys(g, q, f, 0, 0, h, false); Icons.Keys(g, q, f, x + (side - kw) / 2, at, h, true); at += h + 1; } }
            return side + S(10);
        }
        void Sprite(Graphics g, Guide w, int n, Rectangle to)
        {
            var p = w.Pic; int cw = p.Width / 8, ch = p.Height / 2; g.InterpolationMode = InterpolationMode.HighQualityBicubic; g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.DrawImage(p, to, new Rectangle(n % 8 * cw, n / 8 * ch, cw, ch), GraphicsUnit.Pixel);
        }
        void DrawFigure(Graphics g)
        {
            if (me == null || LS.Length == 0) return; g.SmoothingMode = SmoothingMode.AntiAlias; int x = S(50);
            using (var b = new SolidBrush(Tone[0])) g.FillPolygon(b, new[] { new Point(x, 0), new Point(x + S(18), 0), new Point(x, S(15)) });
            if (HC) g.FillEllipse(Brushes.White, S(2), S(24), S(124), S(158)); Sprite(g, me, pose, new Rectangle(S(4), S(18), S(120), S(170)));
        }
        void DrawCast(Graphics g, Control b, Guide w)
        {
            int cw = Math.Min(S(120), b.Width - S(12)), ch = cw * 170 / 120; if (HC) g.FillEllipse(Brushes.White, (b.Width - cw) / 2, S(12), cw, ch - S(8)); Sprite(g, w, w.Hello, new Rectangle((b.Width - cw) / 2, S(8), cw, ch)); int y = S(12) + ch;
            Rich.Text(g, w.Name, fT, (b.Width - Rich.W(g, w.Name, fT)) / 2, y, Ink); y += fT.Height + S(2);
            TextRenderer.DrawText(g, w.Intro, fWhy, new Rectangle(S(6), y, b.Width - S(12), b.Height - y - S(4)), Soft, TextFormatFlags.WordBreak | TextFormatFlags.HorizontalCenter | TextFormatFlags.NoPrefix);
        }
        int DrawType(Graphics g, bool paint)
        {
            int pad = S(9), w = type.Width - pad * 2, x = pad, y = S(8), lh = (int)(fMono.GetHeight(g) * 1.3);
            for (int i = 0; i < typed.Length; i++)
            {
                if (typed[i] == '\n') { x = pad; y += lh; continue; }
                var ch = typed[i].ToString(); int cw = ch == " " ? Rich.W(g, "0", fMono) : Rich.W(g, ch, fMono); if (x + cw > pad + w) { x = pad; y += lh; }
                if (paint) { Rich.Text(g, ch, fMono, x, y, i < pos ? Dark : Color.FromArgb(0x76, 0x7C, 0x86)); if (i == pos - 1) using (var b = new SolidBrush(Color.FromArgb(0xE6, 0x26, 0x1F))) g.FillRectangle(b, x + cw, y + S(2), S(2), lh - S(5)); }
                x += cw;
            }
            if (paint) using (var p = new Pen(HC ? High[1] : Dark, S(2))) g.DrawRectangle(p, 1, 1, type.Width - S(2), type.Height - S(2));
            return y + lh + S(9);
        }
        int DrawPath(Graphics g, bool paint)
        {
            var p = Cur == null ? null : Cur.P; if (p == null) return 0; int x = 0, y = 0, h = S(32), ic = S(20), w = path.Width, rowH = h;
            for (int i = 0; i < p.Length; i++)
            {
                var k = Icons.Of(p[i], i); int aw = i > 0 ? S(20) : 0; var t = p[i]; bool extra = t == "F5로 칸 선택"; int kw = k == Mark.Key ? Icons.Keys(g, Icons.KeyText(t), fChip, 0, 0, S(26), false) : 0, pre = k == Mark.Icon ? ic + S(6) : 0;
                if (extra) t = "로 칸 선택"; int tw = k == Mark.Key ? kw + (extra ? Rich.W(g, t, fChip) + S(6) : 0) : Math.Min(w - aw, pre + Rich.W(g, t, fChip) + S(16));
                if (x > 0 && x + aw + tw > w) { x = 0; y += rowH + S(6); rowH = h; }
                if (i > 0) { if (paint) using (var ap = new Pen(Ink, S(1.6)) { EndCap = LineCap.ArrowAnchor }) g.DrawLine(ap, x + S(4), y + h / 2, x + aw - S(5), y + h / 2); x += aw; }
                if (k == Mark.Key) { if (paint) { Icons.Keys(g, Icons.KeyText(p[i]), fChip, x, y + (h - S(26)) / 2, S(26), true); if (extra) Rich.Text(g, t, fChip, x + kw + S(4), y + (h - fChip.Height) / 2, Ink); } x += tw; continue; }
                int lw = Math.Max(S(20), tw - S(14) - pre), th = Rich.Draw(g, t, fChip, fChip, Ink, 0, 0, lw, 1.25, false), bh = Math.Max(h, th + S(8)); rowH = Math.Max(rowH, bh);
                if (paint) using (var wb = new SolidBrush(Color.White)) g.FillRectangle(wb, x, y, tw, bh);
                if (k == Mark.Icon) icons.Draw(g, t, new Rectangle(x + S(6), y + (bh - ic) / 2, ic, ic), !paint);
                if (paint)
                {
                    // 위쪽 메뉴의 탭은 밑줄로, 눌러야 할 단추는 상자로 구분한다
                    if (k == Mark.Tab) using (var b = new SolidBrush(Color.FromArgb(0x0A, 0x5C, 0xFF))) g.FillRectangle(b, x + S(6), y + bh - S(4), tw - S(12), S(3)); else using (var pen = new Pen(Dark, S(2))) g.DrawRectangle(pen, x + 1, y + 1, tw - S(2) - 1, bh - S(2) - 1);
                    Rich.Draw(g, t, fChip, fChip, Dark, x + S(8) + pre, y + (bh - th) / 2, lw, 1.25, true);
                }
                x += tw;
            }
            return y + rowH + 1;
        }
        /// <summary>목록 한 칸의 높이. 글이 길면 두 줄로 놓는다</summary>
        int Tall(Graphics g, object it)
        {
            int w = Math.Max(S(120), list.ClientSize.Width - S(8)); if (it is Note) return Rich.Draw(g, ((Note)it).T, fWhy, fChip, Soft, 0, 0, w, 1.35, false) + S(12); if (it is Head) return Rich.Draw(g, ((Head)it).T, fB, fB, Ink, 0, 0, w, 1.3, false) + S(18);
            if (it is int) return Two(g, LS[(int)it].N, State((int)it), S(30), w) ? BH(58) : BH(38); if (it is Other) { var o = (Other)it; return Two(g, o.N, o.App + "에서", S(30), w) ? BH(58) : BH(38); } if (it is string[]) { var a = (string[])it; return Two(g, a[0], a[1], 0, w) ? S(54) : S(36); } return BH(40);
        }
        bool Two(Graphics g, string a, string b, int x, int w) { return x + Rich.W(g, a, fB) + S(12) + Rich.W(g, b, fWhy) > w; }
        string State(int i) { var r = Rec.Get(host.Kind, LS[i].N); if (done.Contains(LS[i].N)) return "완료 ✓"; if (r == null) return ""; return r.Skip > 0 && r.Left == 0 ? "일부 완료, 건너뜀 " + r.Skip : r.Did + "/" + r.Log.Length; }
        void DrawItem(object s, DrawItemEventArgs e)
        {
            if (e.Index < 0) return; var it = list.Items[e.Index]; var r = e.Bounds; var g = e.Graphics; bool hot = (e.State & DrawItemState.Selected) != 0 && it is int;
            using (var b = new SolidBrush(hot ? HC ? Color.FromArgb(0x33, 0x33, 0x33) : Color.FromArgb(0xE8, 0xEF, 0xFF) : Paper)) g.FillRectangle(b, r);
            if (it is Note) { Rich.Draw(g, ((Note)it).T, fWhy, fChip, Soft, r.X + S(2), r.Y + S(6), Math.Max(S(120), r.Width - S(8)), 1.35, true); return; }
            if (it is Head) { Rich.Draw(g, ((Head)it).T, fB, fB, Accent, r.X + S(2), r.Y + S(13), Math.Max(S(120), r.Width - S(8)), 1.3, true); return; }
            string no = "", a = "", c = ""; int x = 0; Color cc = Soft;
            if (it is int) { int i = (int)it; no = course ? "▸" : (i + 1 - (LS[i].Form ? LS.Count(q => !q.Form) : 0)).ToString(); a = LS[i].N; c = State(i); x = S(30); if (done.Contains(LS[i].N)) cc = Okay; }
            else if (it is Other) { var o = (Other)it; a = o.N; c = Store.Get("done." + o.Kind).Split('|').Contains(o.N) ? "완료 ✓" : o.App + "에서"; if (c[0] == '완') cc = Okay; x = S(30); }
            else if (it is string[]) { a = ((string[])it)[0]; c = ((string[])it)[1]; }
            else if (it is Check) { var q = (Check)it; int v; int.TryParse(Store.Get("final." + q.I), out v); a = q.T; c = Results[v % Results.Length]; cc = Accent; }
            else if (it is Deed) { a = ((Deed)it).T; c = "저장하기"; cc = Accent; }
            using (var p = new Pen(Thin)) g.DrawLine(p, r.X, r.Bottom - 1, r.Right, r.Bottom - 1); bool two = Two(g, a, c, x, r.Width - S(8)); int lh = fB.Height, y1 = two ? r.Y + (r.Height - lh * 2) / 2 : r.Y + (r.Height - lh) / 2;
            if (no != "") Rich.Text(g, no, fWhy, r.X + S(4), y1, Soft); TextRenderer.DrawText(g, a, it is Other ? fWhy : fB, new Rectangle(r.X + x + S(2), y1, r.Width - x - S(4), lh + 2), it is Other ? Soft : Ink, TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine);
            if (c != "") Rich.Text(g, c, fWhy, r.Right - Rich.W(g, c, fWhy) - S(4), two ? y1 + lh : y1, cc);
        }

        string[][] KeyTable
        {
            get
            {
                var a = new List<string>();
                if (host.Kind == "Excel") a.AddRange(new[] { "Ctrl + 방향키|데이터 끝으로 이동", "Ctrl + Shift + 방향키|끝까지 선택", "Ctrl + Home|첫 칸으로", "F2|셀 내용 고치기", "F4|셀 고정 $ (수식 입력 중)", "Ctrl + D|아래로 채우기", "Alt + =|자동 합계", "Ctrl + ;|오늘 날짜", "Alt + Enter|칸 안에서 줄 바꿈", "Ctrl + 1|셀 서식", "Ctrl + Shift + 1|천 단위 쉼표", "Ctrl + Shift + 5|백분율", "Ctrl + Shift + 7|바깥쪽 테두리", "Ctrl + Shift + L|필터 켜기, 끄기", "Alt + F8|매크로 목록", "Alt + F11|매크로 편집기" });
                if (host.Kind == "Word") a.AddRange(new[] { "Ctrl + E|가운데 맞춤", "Ctrl + L|왼쪽 맞춤", "Ctrl + R|오른쪽 맞춤", "Ctrl + J|양쪽 맞춤", "Ctrl + 1 / 5 / 2|줄 간격 1 / 1.5 / 2", "Ctrl + ] / [|글자 크게 / 작게", "Ctrl + Enter|새 쪽", "Ctrl + End|문서 끝으로", "F4|방금 한 일 반복", "F9|표 수식 다시 계산", "Ctrl + Alt + 1|제목 1 스타일" });
                if (host.Kind == "PowerPoint") a.AddRange(new[] { "Ctrl + M|새 슬라이드", "Ctrl + D|복제", "Ctrl + G|그룹으로 묶기", "Shift + 끌기|똑바로 옮기기", "Ctrl + 끌기|복사하며 옮기기", "Ctrl + ] / [|글자 크게 / 작게", "F5|처음부터 발표", "Shift + F5|지금 슬라이드부터 발표", "B|발표 중 화면 검게" });
                if (host.Kind == "Hwp") a.AddRange(new[] { "Ctrl + Shift + C|가운데 정렬", "Ctrl + Shift + L|왼쪽 정렬", "Ctrl + Shift + R|오른쪽 정렬", "Ctrl + Shift + M|양쪽 정렬", "Alt + L|글자 모양", "Alt + T|문단 모양", "F7|편집 용지", "Ctrl + N, T|표 만들기", "Ctrl + N, P|쪽 번호", "Ctrl + N, H|머리말/꼬리말", "F5|(표) 칸 선택", "M|(칸 선택 뒤) 합치기", "S|(칸 선택 뒤) 나누기", "C|(칸 선택 뒤) 배경", "Ctrl + Shift + S|(칸 선택 뒤) 합계", "Shift + Esc|표에서 나오기", "Ctrl + PgDn|문서 끝으로", "Alt + S|저장" });
                a.AddRange(new[] { "Ctrl + Z|되돌리기", "Ctrl + C / X / V|복사 / 잘라내기 / 붙여넣기", "Ctrl + A|전체 선택", "Ctrl + B / U|굵게 / 밑줄", "Ctrl + H|바꾸기", "Ctrl + P|인쇄" });
                if (host.Kind != "Hwp") a.Add("Ctrl + S|저장");
                return a.Select(x => x.Split('|')).ToArray();
            }
        }

        // ------------------------------------------------ 누를 곳 표시와 방금 누른 곳
        static bool Pointing { get { return Store.Get("point") != "off"; } }
        Finder finder; Mark2 aim, spot; readonly Timer point = new Timer(); string tap = "", aimText = "", tapLine = "", hereWas = null; bool tapOk; DateTime spotUntil; IntPtr hook; Hook proc; bool pressed; int beat; Spot goal; Step goalOf; DateTime clickAt; readonly Dictionary<string, DateTime> paths = new Dictionary<string, DateTime>(); IntPtr mainH;
        delegate IntPtr Hook(int c, IntPtr w, IntPtr l);
        [DllImport("user32.dll")] static extern IntPtr SetWindowsHookEx(int id, Hook p, IntPtr m, uint t); [DllImport("user32.dll")] static extern bool UnhookWindowsHookEx(IntPtr h); [DllImport("user32.dll")] static extern IntPtr CallNextHookEx(IntPtr h, int c, IntPtr w, IntPtr l); [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId(); [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow(); [DllImport("user32.dll")] static extern short GetAsyncKeyState(int k); [DllImport("user32.dll")] static extern IntPtr WindowFromPoint(PT p);
        /// <summary>안내 창이 프로그램 안이 아니라 옆에 붙은 별도 창인지. 한글판과 스토어판이 그렇다</summary>
        bool Out { get { return Ed.Side || host.Kind == "Hwp"; } }
        void StartPointing()
        {
            if (finder != null) return; finder = new Finder(); aim = new Mark2(Color.FromArgb(0x0A, 0x5C, 0xFF), false); spot = new Mark2(Color.FromArgb(0xD3, 0x20, 0x1A), true);
            // 이 프로그램 창에서 누른 것만 본다. 다른 프로그램의 마우스는 보지 않는다
            if (!Out) { proc = (c, w, l) => { if (c == 0 && (w.ToInt64() == 0x201 || w.ToInt64() == 0x203)) try { var q = (PT)Marshal.PtrToStructure(l, typeof(PT)); if (Locked(new Point(q.X, q.Y))) { eat = true; return new IntPtr(1); } } catch { } if (c == 0 && w.ToInt64() == 0x202 && eat) { eat = false; return new IntPtr(1); } if (c == 0 && w.ToInt64() == 0x201) clickAt = DateTime.Now; if (c == 0 && w.ToInt64() == 0x201) try { var p = (PT)Marshal.PtrToStructure(l, typeof(PT)); var h = WindowFromPoint(p); if (on && page == "lesson" && Finder.Class(h).StartsWith("NetUI")) finder.Clicked(new Point(p.X, p.Y)); } catch { } return CallNextHookEx(hook, c, w, l); }; hook = SetWindowsHookEx(7, proc, IntPtr.Zero, GetCurrentThreadId()); }
            else if (host.Kind == "Hwp") Finder.Areas = Finder.Whole;
            point.Interval = 120; point.Tick += (s, e) => { try { Aim(); } catch (Exception x) { Store.Log("aim", x); point.Stop(); aim.Hide(); spot.Hide(); } }; point.Start();
        }
        [DllImport("user32.dll")] static extern IntPtr GetAncestor(IntPtr h, uint k);
        bool eat; [DllImport("user32.dll")] static extern bool IsWindowEnabled(IntPtr h); [DllImport("user32.dll")] static extern IntPtr GetParent(IntPtr h);
        /// <summary>엑셀은 칸에 입력하는 동안 안내 창을 통째로 잠가 단추에 누름을 전하지 않는다. 그때는 누른 자리를 직접 보고 해당 단추를 실행한다</summary>
        bool Locked(Point p)
        {
            if (!Visible || !IsHandleCreated || !body.RectangleToScreen(body.ClientRectangle).Contains(p)) return false; bool off = false; for (var h = Handle; h != IntPtr.Zero && !off; h = GetParent(h)) off = !IsWindowEnabled(h); if (!off) return false;
            foreach (var b in acts.Cast<Control>().Concat(sets).Concat(body.Controls.Cast<Control>()).OfType<Btn>()) if (b.Visible && b.RectangleToScreen(b.ClientRectangle).Contains(p)) { var t = b; BeginInvoke(new Action(() => { if (!t.IsDisposed) t.PerformAct(); })); return true; }
            if (list.Visible) { var at = list.PointToClient(p); if (list.ClientRectangle.Contains(at)) { int i = list.IndexFromPoint(at); if (i >= 0) { var it = list.Items[i]; BeginInvoke(new Action(() => Choose(it))); } return true; } }
            return true;
        }
        /// <summary>안내 창이 정말 보이는지. 오피스가 창을 닫아도 Visible 은 그대로라 윈도우에 직접 묻는다</summary>
        bool Shown { get { return Visible && IsHandleCreated && IsWindowVisible(Handle); } }
        [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
        /// <summary>위쪽 메뉴의 칸(글꼴 크기 등)에 입력하거나 메뉴를 펼친 동안. 이때 문서를 읽으면 워드가 입력 위치를 본문으로 되돌려, 치던 글자가 본문에 들어간다</summary>
        bool InMenu() { var f = Ed.Side && host.Kind != "Hwp" ? Finder.FocusOf(mainH) : GetFocus(); if (f == IntPtr.Zero || Mine(f)) return false; for (int i = 0; i < 8 && f != IntPtr.Zero; i++, f = GetParent(f)) { var c = Finder.Class(f); if (c.StartsWith("NetUI") || c.StartsWith("Net UI") || c == "MsoCommandBar") return true; } return false; }
        void StopPointing() { point.Dispose(); if (hook != IntPtr.Zero) UnhookWindowsHookEx(hook); if (finder != null) finder.Stop(); if (aim != null) aim.Dispose(); if (spot != null) spot.Dispose(); }
        void Aim()
        {
            if (Out) { short ks = GetAsyncKeyState(1); bool d = ks < 0 || (ks & 1) != 0 && !pressed; if (d && !pressed) clickAt = DateTime.Now; Watch(d); if (d && !pressed) { var p = MousePosition; if (Finder.Pid(WindowFromPoint(new PT { X = p.X, Y = p.Y })) == Finder.Pid(mainH)) finder.Clicked(p); } pressed = d; }
            var s = on && page == "lesson" ? Cur : null; if (spot.Visible && DateTime.Now > spotUntil) spot.Hide();
            bool menu = InMenu(); bool quiet = Far && ((DateTime.Now - stirAt).TotalMilliseconds < 350 || host.Kind != "Excel" && !stir[1] && beat % 32 != 31); if (++beat % 4 == 0 && s != null && !menu && !quiet) { if (!Out) mainH = GetAncestor(Handle, 3); else { bool c0; var m0 = Look2(() => host.Main, out c0); if (!c0) mainH = (IntPtr)m0; } } var fg = GetForegroundWindow(); bool front = mainH != IntPtr.Zero && (fg == mainH || Mine(fg) || (Out ? Finder.Pid(fg) == Finder.Pid(mainH) : GetAncestor(fg, 3) == mainH));
            if (s == null || !Pointing || !Shown || Hide || hold || !front || !IsWindowEnabled(mainH) || s.Manual && s.P == null) { aim.Hide(); if (hold || Hide || s != null && s.Manual) Say2("", "", true); if (s == null || !Pointing) { goal = null; finder.Look(IntPtr.Zero, null); Say2("", "", true); } return; }
            if (goalOf != s) { goal = null; aim.Hide(); stir[1] = true; } if (beat % 4 != 0 || MouseButtons != MouseButtons.None) return;
                        if (!menu && !quiet && !host.Editing && !busy) { try { bool c1; var g1 = (Spot)Look2(() => host.Where(s, doc), out c1); if (c1) return; goal = g1; goalOf = s; if (host.Kind != "Excel") stir[1] = false; } catch (Exception) { goal = null; } var here = host.Here; if (here != hereWas) { if (hereWas != null && here != "" && (hook == IntPtr.Zero || (DateTime.Now - clickAt).TotalSeconds < 1.5)) Tapped(here, goal == null || goal.Rect.IsEmpty && goal.Text == null || goal.Label.Contains("입력") || goal.Label.Contains("끌기")); hereWas = here; } }
            aim.Avoid = RectangleToScreen(ClientRectangle); var g = goal; if (g != null && g.Path != null) paths[string.Join("|", g.Path)] = DateTime.Now; if (g == null) { aim.Hide(); finder.Look(IntPtr.Zero, null); Say2("", tap, tapOk); return; }
            var last = finder.Last; if (last != null) { finder.Last = null; if (last.Name != "") { // 누르자마자 다음 단추로 안내가 넘어가므로, 조금 전까지 가리키던 것도 맞게 누른 것으로 친다
                var ok = paths.Where(x => (DateTime.Now - x.Value).TotalSeconds < 4).SelectMany(x => x.Key.Split('|')).ToArray(); bool arrow = last.Name == "추가 옵션" || last.Name == "More Options"; var want = arrow ? (ok.Length > 1 ? "" : null) : ok.FirstOrDefault(x => Finder.Same(x, last.Name)); Tapped(arrow ? "▼" : last.Name.TrimEnd('.', '…'), want != null); if (want == null) { spotUntil = DateTime.Now.AddSeconds(2.2); int q = S(30 / Zoom); spot.Point(new Rectangle(last.At.X - q / 2, last.At.Y - q / 2, q, q), "방금 누른 곳"); } } }
            if (g.Path != null) { finder.Look(mainH, g.Path); var f = finder.Found; if (f != null && f.Open) { aim.Hide(); var tb = Regex.Match(f.Next ?? "", @"^(\d+) x (\d+) 표$"); var nx = f.Next == null ? "" : Finder.Names(f.Next)[0]; Say2(nx == "" ? "펼쳐진 목록에서 하나를 고르세요." : tb.Success ? "펼쳐진 네모 칸에서 가로 " + tb.Groups[1].Value + "칸, 세로 " + tb.Groups[2].Value + "칸이 칠해지는 자리를 누르세요." : "펼쳐진 메뉴에서 [" + nx + "]" + H.Eul(nx, "을", "를") + " 찾아 누르세요.", tap, tapOk); } else if (f != null) { aim.Point(f.R, "여기를 누르세요"); var nm = f.Name.TrimEnd('.', '…'); Say2("[" + nm + "]" + H.Eul(nm, "을", "를") + " 누르세요.", tap, tapOk); } else { aim.Hide(); Say2("", tap, tapOk); } }
            else { finder.Look(IntPtr.Zero, null); if (g.Rect.Width > 0) aim.Point(g.Rect, g.Label, true); else aim.Hide(); Say2(g.Text + (g.Rect.Width > 0 ? "" : " 화면에 안 보이면 시트를 위로 올려 보세요."), tap, tapOk); }
        }
        void Tapped(string name, bool ok) { tap = name; tapOk = ok; }
        /// <summary>안내 창에 방금 누른 곳과 눌러야 할 곳을 글로도 적는다</summary>
        void Say2(string next, string was, bool ok) { var t = (was == "" ? "" : "방금 누른 곳: [" + was + "]" + (ok ? " ✓" : "") + "\n") + (next == "" ? "" : "눌러야 할 곳: " + next); if (t == tapLine) return; tapLine = t; Arrange(); capView.Invalidate(); }
        string CapText { get { return page == "lesson" && tapLine != "" ? cap + "\n" + tapLine : cap; } }

        // ------------------------------------------------ 입력 초점. 단추를 누른 뒤에는 바로 문서에 이어서 칠 수 있게 돌려준다
        void Back() { try { if (!Mine(GetFocus()) && !Out) return; if (Out) { SetForegroundWindow(host.Main); return; } if (lastFocus != IntPtr.Zero && IsWindow(lastFocus) && host.Kind != "Excel") SetFocus(lastFocus); else host.FocusDoc(); } catch { } }
        [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr h);
        bool Mine(IntPtr h) { return h == Handle || IsChild(Handle, h); }
        [DllImport("user32.dll")] static extern IntPtr GetFocus();
        [DllImport("user32.dll")] static extern IntPtr SetFocus(IntPtr h);
        [DllImport("user32.dll")] static extern bool IsChild(IntPtr p, IntPtr c);
        [DllImport("user32.dll")] static extern bool IsWindow(IntPtr h);
        [StructLayout(LayoutKind.Sequential)] struct LII { public uint cb, t; }
        [DllImport("user32.dll")] static extern bool GetLastInputInfo(ref LII i);
        public static Func<int> IdleMs = () => { var i = new LII { cb = 8 }; return GetLastInputInfo(ref i) ? unchecked(Environment.TickCount - (int)i.t) : 9999; };
        protected override void Dispose(bool d) { if (d) { Speech.Stop(); tick.Dispose(); anim.Dispose(); later.Dispose(); StopPointing(); } base.Dispose(d); }

        // 시험용
        public DateTime ClickAt { set { clickAt = value; } }
        public int StepNow { get { return step; } }
        public bool Finished { get { return on && Cur == null; } }
        public string Say { get { return on && Cur != null ? Cur.Q : LS[L].N; } }
        public string Bad { get { return bad; } }
        public void Stuck() { busy = true; }
        public Button ButtonAt(string t) { return acts.First(x => x.Text == t); }
        public IntPtr FocusNow { get { return GetFocus(); } }
        public void Activate1() { FindForm().Activate(); }
        public string FindErr { get { return finder.Error; } }
        public string TapLine { get { return tapLine; } }
        public Rectangle AimAt { get { return aim.Target; } }
        public string LogNow { get { return new string(log); } }
        public bool SoftNow { get { return soft; } }
        public void Press(string t) { var b = acts.FirstOrDefault(x => x.Text == t); if (b == null) throw new Exception("단추 없음 " + t); b.PerformClick(); }
        public string Page { get { return page; } }
        public bool FormTab { get { return formTab; } }
        public void Choose1(int i) { cast[i].PerformClick(); }
        public void PressCourse() { tabCourse.PerformClick(); }
        public void Set(string key, string v) { Look(key, v); }
    }
}
