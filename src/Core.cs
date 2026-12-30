using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeCoach
{
    /// <summary>한 단계. 문구를 바꾸려면 Q, W, O 만 고치면 된다.</summary>
    public class Step
    {
        /// <summary>표에서 눌러야 할 칸: 줄, 칸, 끝 칸(0부터). 글자로 찾을 때는 CellText</summary>
        public int[] CellAt; public string[] CellText;
        public string Q = "";            // 지시. [ ] 로 감싼 글자는 강조
        public string W;                 // 설명
        public string K;                 // (엑셀) 확인할 칸
        public string T;                 // 따라 입력할 글자
        public string At;                // 어디에 입력하는지
        public string O;                 // 성공 뒤 설명
        public string M;                 // 틀렸을 때 안내
        public string A;                 // (엑셀) 시험용 모범 답안
        public string[] P;               // 메뉴 경로
        public bool Manual;              // 자동 확인이 불가능한 단계
        public Func<object, object, bool> C;   // 확인 (문서 상태, 단계 시작 때 기록한 값)
        public Func<object, object> Start;     // 단계 시작 때 기록할 값
        public Func<object, string> Hint;      // 다시 볼 곳을 알려 주는 글. 알릴 것이 없으면 null
        public Func<object, bool> Soft;        // 자동으로는 확신할 수 없어 본인 확인 단추를 보여 줄 때
        public string SoftText = "그렇게 했어요";
        public Action<object> Bad;             // 시험용 오답. 이대로 하면 통과하면 안 된다
        public Action<object> Do;              // 시험과 완성본 제작에 쓰는 모범 답안
    }

    public class Lesson
    {
        public string U = "", N = "", E = "", D, Dv;
        public bool Solo;                // 혼자 하는 과제. 순서와 메뉴를 [힌트 보기]를 눌러야 보여 준다
        public bool Form;                // 서류 양식이면 true. 완성본이 함께 들어 있다
        public Step[] S = new Step[0];
    }

    /// <summary>엑셀 칸의 값. 자바스크립트처럼 형이 달라도 오류 없이 비교한다.</summary>
    public struct V
    {
        public readonly object X;
        public V(object x) { X = x; }
        public bool IsNum { get { return X is double; } }
        public bool IsText { get { return X is string; } }
        public double N { get { return X is double ? (double)X : double.NaN; } }
        public override string ToString() { return X is double ? ((double)X).ToString("R", CultureInfo.InvariantCulture) : (X as string) ?? ""; }
        public static bool operator ==(V a, double b) { return a.X is double && (double)a.X == b; }
        public static bool operator !=(V a, double b) { return !(a == b); }
        public static bool operator ==(V a, string b) { return a.X is string && (string)a.X == b; }
        public static bool operator !=(V a, string b) { return !(a == b); }
        public static bool operator <(V a, V b) { return a.N < b.N; }
        public static bool operator >(V a, V b) { return a.N > b.N; }
        public static bool operator >=(V a, double b) { return a.N >= b; }
        public static bool operator <=(V a, double b) { return a.N <= b; }
        public static bool operator >(V a, double b) { return a.N > b; }
        public static bool operator <(V a, double b) { return a.N < b; }
        public static double operator *(V a, V b) { return a.N * b.N; }
        public static double operator *(V a, double b) { return a.N * b; }
        public static double operator +(V a, V b) { return a.N + b.N; }
        public static double operator +(V a, double b) { return a.N + b; }
        public static double operator +(double a, V b) { return a + b.N; }
        public static double operator -(double a, V b) { return a - b.N; }
        public static double operator -(V a, V b) { return a.N - b.N; }
        public static double operator -(V a, double b) { return a.N - b; }
        public static double operator /(V a, V b) { return a.N / b.N; }
        public override bool Equals(object o) { return o is V && Equals(((V)o).X, X); }
        public override int GetHashCode() { return X == null ? 0 : X.GetHashCode(); }
    }

    /// <summary>엑셀 연습 시트를 읽는 창구</summary>
    public interface IXl
    {
        V v(string a);
        string f(string a);
        string nf(string a);
        bool bold(string a);
        bool fill(string a);
        double size(string a);
        bool line(string a, string side);
        bool merged(string a);
        bool center(string a);
        bool freeze { get; }
        bool cond { get; }
        string dv { get; }
        string sel { get; }
        bool filter { get; }
        bool hidden(int row);
        string[] charts { get; }
        bool macroButton { get; }
        bool condOn(string range, string text);
        string dvList(string range);
        bool freezeTop { get; }
        bool chartOn(string range);
        string macro { get; }
    }

    public class Para
    {
        public string Text = "", Align = "Left";
        public double Size = 10, Line = 160;
        public bool Bold, Under, List, Break;
    }
    public class Cell { public int R, C; public string Text = "", Align = "Left"; public bool Bold, Fill, Calc; public int CS = 1, RS = 1; }
    public class Tbl
    {
        public int Rows, Cols;
        public List<Cell> Cells = new List<Cell>();
        public bool Merged { get { return Cells.Count > 0 && Cells.Count < Rows * Cols; } }
    }
    /// <summary>워드·한글 문서의 현재 상태</summary>
    public class Doc
    {
        public List<Para> Paras = new List<Para>();
        public List<Tbl> Tables = new List<Tbl>();
        public bool Landscape;
        // 머리말과 쪽 번호는 필요한 단계에서만 읽는다
        public Func<string> HeaderF; public Func<bool> PageNumF;
        string header; bool? pageNum;
        public string Header { get { if (header == null) header = HeaderF == null ? "" : HeaderF(); return header; } set { header = value; } }
        public bool PageNum { get { if (pageNum == null) pageNum = PageNumF != null && PageNumF(); return pageNum.Value; } set { pageNum = value; } }
        public List<object> Flow = new List<object>();   // 완성본을 만들 때 쓰는 순서
        public string File = "";                 // 저장한 파일 이름. 저장하지 않았으면 빈 글
        public double MarginL = 30, MarginT = 20;   // mm
        public static string Norm(string s)
        {
            s = Regex.Replace(s ?? "", @"[\s\u00a0\u200b\ufeff\u3000]", "");
            s = s.Replace('“', '"').Replace('”', '"').Replace('‘', '\'').Replace('’', '\'').Replace('–', '-').Replace('—', '-').Replace("…", "...");
            // 자동 번호나 글머리표가 붙었는지와 상관없이 같은 글로 본다
            return Regex.Replace(s, @"^(\d{1,2}\.(?!\d)|[가-하]\.|\d{1,2}\)|[가-하]\)|[-•·○●□■◦▪※▶])", "");
        }
        public Para P(string t) { var n = Norm(t); return Paras.FirstOrDefault(p => Norm(p.Text) == n); }
        public bool Has(string t) { return P(t) != null; }
        public Tbl T(int rows, int cols) { return Tables.FirstOrDefault(t => t.Rows == rows && t.Cols == cols); }
        public Cell C(string t) { var n = Norm(t); return Tables.AsEnumerable().Reverse().SelectMany(x => x.Cells).FirstOrDefault(c => Norm(c.Text) == n); }
    }

    public class Shp
    {
        public string Id = "", Kind = "Other", Text = "", Color = "";
        public double Size, L, T, W, H;
        public bool Bold;
        public int Rows, Cols, Auto;
        public List<string> Cells = new List<string>();
        public string ChartKind = "";
    }
    public class Sld { public string Id = "", Notes = ""; public int Layout, Trans; public bool Num; public List<Shp> Shapes = new List<Shp>(); }
    public class Deck { public List<Sld> Slides = new List<Sld>(); public string Theme = ""; }
    public class Ppt
    {
        public Deck Base, Now;
        public IEnumerable<Shp> All { get { return Now.Slides.SelectMany(s => s.Shapes); } }
        public IEnumerable<Shp> Added { get { var old = new HashSet<string>(Base.Slides.SelectMany(s => s.Shapes).Select(s => s.Id)); return All.Where(s => !old.Contains(s.Id)); } }
        public IEnumerable<Shp> Boxes { get { return Added.Where(s => s.Kind == "Shape"); } }
        public IEnumerable<Shp> Has(string t) { var n = Doc.Norm(t); return All.Where(s => s.Text.Replace("\v", "\r").Split('\r', '\n').Any(x => Doc.Norm(x) == n) || Doc.Norm(s.Text).Contains(n)); }
    }

    /// <summary>확인 함수에서 쓰는 도우미</summary>
    public static class H
    {
        public static int[] Rows(int a, int b) { return Enumerable.Range(a, b - a + 1).ToArray(); }
        public static bool Near(V a, double b) { return a.IsNum && Math.Abs(a.N - b) < 1e-6; }
        public static bool Near(double a, double b) { return Math.Abs(a - b) < 1e-6; }
        public static double Today { get { return Math.Floor(DateTime.Today.ToOADate()); } }
        public static bool IsToday(V v) { return v.IsNum && Math.Abs(Math.Floor(v.N) - Today) <= 1; }
        public static bool Rx(string re, string s) { return Regex.IsMatch(s ?? "", re, RegexOptions.CultureInvariant); }
        public static bool Fx(IXl d, string a, double v, string re = null) { return d.f(a).StartsWith("=") && Near(d.v(a), v) && (re == null || Rx(re, d.f(a))); }
        public static bool Fx(IXl d, string a, string v, string re = null) { return d.f(a).StartsWith("=") && d.v(a) == v && (re == null || Rx(re, d.f(a))); }
        public static string[] L(params string[] a) { return a; }
        /// <summary>마지막 글자의 받침에 따라 조사를 고른다</summary>
        public static string Eul(string w, string with, string without)
        {
            char c = w.LastOrDefault(char.IsLetterOrDigit);
            if (c >= '가' && c <= '힣') return (c - '가') % 28 != 0 ? with : without;
            return "013678LMNRlmnr".IndexOf(c) >= 0 ? with : without;
        }
    }

    /// <summary>프로그램(엑셀·워드·파워포인트·한글)과 안내 창 사이의 약속</summary>
    public interface IHost
    {
        string Kind { get; }             // Excel, Word, PowerPoint, Hwp
        string Name { get; }             // 화면에 보일 이름
        Lesson[] Lessons { get; }
        /// <summary>지금 문서에서 바로 연습해도 되면 true. 내용이 있는 문서면 false</summary>
        bool Blank();
        /// <summary>새 문서를 만들고, 그 문서의 안내 창을 돌려준다</summary>
        CoachView NewDoc(CoachView from);
        void Begin(Lesson l);
        /// <summary>문서 상태. 읽을 때가 아니면 null, 자리를 벗어났으면 string 안내문</summary>
        object Read(Lesson l);
        void OpenSample(string path);
        void FocusDoc();
        /// <summary>칸에 글을 치는 중이면 true. 이때 엑셀은 다른 명령을 받지 않는다</summary>
        bool Editing { get; }
        /// <summary>치던 것을 거두고 명령을 받을 수 있게 한다</summary>
        void CancelEdit();
        /// <summary>하던 연습을 그 자리에서 처음 상태로 되돌릴 수 있으면 되돌리고 true</summary>
        bool Reset(Lesson l);
        /// <summary>프로그램의 큰 창</summary>
        IntPtr Main { get; }
        /// <summary>이 단계에서 지금 눌러야 할 곳. 모르면 null</summary>
        Spot Where(Step s, object doc);
        /// <summary>방금 고른 자리의 이름. 예: D8</summary>
        string Here { get; }
    }

    /// <summary>오피스 개체를 버전에 상관없이 이름으로 부른다</summary>
    public static class Com
    {
        static readonly CultureInfo En = new CultureInfo("en-US");
        /// <summary>옆에 붙는 방식에서 문서를 읽는 도중 사용자가 누르기 시작하면 바로 그만둔다. 계속 읽으면 워드가 메뉴 칸의 입력을 본문으로 되돌린다</summary>
        public static Func<bool> Guard; public static bool Cut;
        static void Go() { if (Guard == null) return; if (Cut || Guard()) { Cut = true; throw new System.Runtime.InteropServices.COMException("읽기를 멈춤", unchecked((int)0x80010001)); } }
        const BindingFlags GetF = BindingFlags.GetProperty | BindingFlags.InvokeMethod | BindingFlags.Public | BindingFlags.Instance;
        public static object Get(object o, string name, params object[] a)
        {
            Go(); try { return o.GetType().InvokeMember(name, GetF, null, o, a, En); }
            catch (TargetInvocationException e) { throw e.InnerException ?? e; }
        }
        public static object Prop(object o, string name, params object[] a)
        {
            Go(); try { return o.GetType().InvokeMember(name, BindingFlags.GetProperty | BindingFlags.Public | BindingFlags.Instance, null, o, a, En); }
            catch (TargetInvocationException e) { throw e.InnerException ?? e; }
        }
        public static void Set(object o, string name, object val)
        {
            try { o.GetType().InvokeMember(name, BindingFlags.SetProperty | BindingFlags.Public | BindingFlags.Instance, null, o, new[] { val }, En); }
            catch (TargetInvocationException e) { throw e.InnerException ?? e; }
        }
        /// <summary>점으로 이어진 이름을 차례로 읽는다</summary>
        public static object Path(object o, string path) { foreach (var p in path.Split('.')) o = Prop(o, p); return o; }
        public static double Num(object o, double or = 0) { try { return o == null || o is DBNull ? or : Convert.ToDouble(o, En); } catch { return or; } }
        public static int Int(object o, int or = 0) { return (int)Num(o, or); }
        public static bool Yes(object o) { return o is bool ? (bool)o : Num(o) == -1 || Num(o) == 1; }
        public static string Str(object o) { return o == null || o is DBNull ? "" : Convert.ToString(o, En); }
        public static object Try(Func<object> f, object or = null) { try { return f(); } catch { return or; } }
    }

    /// <summary>진도와 안내자 저장, 오류 기록</summary>
    /// <summary>과정별 마지막 연습 기록. 한 글자가 한 단계다. G 안내대로, S 혼자, H 힌트 후, C 직접 확인, X 건너뜀, . 아직</summary>
    public class Rec
    {
        public string Name, Date, Log;
        int N(char c) { return Log.Count(x => x == c); }
        public int Skip { get { return N('X'); } }
        public int Left { get { return N('.'); } }
        public int Did { get { return Log.Length - Skip - Left; } }
        public string Sum { get { var l = new List<string>(); foreach (var p in new[] { "S혼자", "H힌트 후", "G안내대로", "C직접 확인", "X건너뜀", ".남음" }) if (N(p[0]) > 0) l.Add(p.Substring(1) + " " + N(p[0])); return string.Join(", ", l.ToArray()); } }
        public static void Save(string kind, string name, string log) { Store.Set("rec." + kind + "." + name, DateTime.Now.ToString("yyyy-MM-dd") + "|" + log); }
        public static Rec Get(string kind, string name) { var v = Store.Get("rec." + kind + "." + name).Split('|'); return v.Length < 2 ? null : new Rec { Name = name, Date = v[0], Log = v[1] }; }
        public static List<Rec> All(string kind) { var h = "rec." + kind + "."; return Store.Keys(h).Select(x => Get(kind, x.Substring(h.Length))).Where(x => x != null).OrderByDescending(x => x.Date).ToList(); }
        static string Q(string s) { return "\"" + (s ?? "").Replace("\"", "\"\"").Replace("\n", " ") + "\""; }
        /// <summary>어느 단계에서 도움이 필요했는지 볼 수 있게 단계마다 한 줄씩 적는다</summary>
        public static string Csv(string[] finals, string[] results)
        {
            var b = new StringBuilder("프로그램,과정,날짜,단계,안내,결과\r\n"); foreach (var a in Course.Apps)
            {
                var all = a[0] == "Excel" ? ExcelLessons.All : a[0] == "Word" ? WordLessons.All : a[0] == "PowerPoint" ? PptLessons.All : HwpLessons.All;
                foreach (var r in All(a[0])) { var l = all.FirstOrDefault(x => x.N == r.Name); for (int i = 0; i < r.Log.Length; i++) b.Append(a[1] + "," + Q(r.Name) + "," + r.Date + "," + (i + 1) + "," + Q(l != null && i < l.S.Length ? l.S[i].Q.TrimStart('=', '+', '-', '@') : "") + "," + new Dictionary<char, string> { { 'S', "혼자 함" }, { 'H', "힌트 후" }, { 'G', "안내대로 함" }, { 'C', "직접 확인" }, { 'X', "건너뜀" }, { '.', "아직" } }[r.Log[i]] + "\r\n"); }
            }
            for (int i = 0; i < finals.Length; i++) { int v; int.TryParse(Store.Get("final." + i), out v); b.Append("마지막 확인," + finals[i] + ",,,," + results[v % results.Length] + "\r\n"); } return b.ToString();
        }
    }

    public static class Store
    {
        public static string Dir = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "OfficeCoach");
        static string FileName { get { return System.IO.Path.Combine(Dir, "progress.txt"); } }
        static Dictionary<string, string> Load()
        {
            var d = new Dictionary<string, string>();
            try { foreach (var l in File.ReadAllLines(FileName, Encoding.UTF8)) { int i = l.IndexOf('='); if (i > 0) d[l.Substring(0, i)] = l.Substring(i + 1); } } catch { }
            return d;
        }
        public static string Get(string k) { string v; return Load().TryGetValue(k, out v) ? v : ""; }
        public static string[] Keys(string start) { return Load().Keys.Where(x => x.StartsWith(start)).ToArray(); }
        public static void Set(string k, string v)
        {
            try { Directory.CreateDirectory(Dir); var d = Load(); d[k] = v; File.WriteAllLines(FileName, d.Select(x => x.Key + "=" + x.Value).ToArray(), Encoding.UTF8); } catch { }
        }
        /// <summary>문서 내용은 적지 않고 오류 종류만 남긴다</summary>
        public static void Log(string where, Exception e)
        {
            try
            {
                Directory.CreateDirectory(Dir); var p = System.IO.Path.Combine(Dir, "error.log");
                if (File.Exists(p) && new FileInfo(p).Length > 200000) File.Delete(p);
                File.AppendAllText(p, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " " + where + " " + e.GetType().Name + " " + e.Message + "\r\n" + e.StackTrace + "\r\n", Encoding.UTF8);
            }
            catch { }
        }
        public static string AppDir { get { return System.IO.Path.GetDirectoryName(new Uri(Assembly.GetExecutingAssembly().CodeBase).LocalPath); } }
        public static string Sample(string kind, Lesson l)
        {
            var ext = kind == "Excel" ? ".xlsx" : kind == "Word" ? ".docx" : kind == "PowerPoint" ? ".pptx" : ".hwpx";
            return System.IO.Path.Combine(System.IO.Path.Combine(System.IO.Path.Combine(AppDir, "forms"), kind), (Ed.Side ? Speech.Key(l.N) : l.N) + ext);
        }
        /// <summary>문서 폴더 안의 이 프로그램 폴더. 완성본과 학습 기록을 사용자가 눌렀을 때만 만든다</summary>
        public static string Mine { get { return Ed.Side ? "문서 교실" : "오피스 따라하기"; } }
        /// <summary>스토어로 설치한 파일은 다른 프로그램이 열지 못할 수 있어 문서 폴더에 복사해서 연다</summary>
        public static string Lend(string p, Lesson l)
        {
            if (!Ed.Side) return p; var dir = System.IO.Path.Combine(System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), Mine), "완성본"); Directory.CreateDirectory(dir);
            var to = System.IO.Path.Combine(dir, l.N + System.IO.Path.GetExtension(p)); if (!File.Exists(to)) File.Copy(p, to); return to;
        }
    }
}
