using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security;
using System.Text.RegularExpressions;

namespace OfficeCoach
{
    /// <summary>윈도우에 설치된 한국어 음성으로 안내를 읽는다. 인터넷을 쓰지 않는다</summary>
    public static class Speech
    {
        static object voice; static bool? ready;
        /// <summary>시험할 때 소리 대신 글로 받는다</summary>
        public static Action<string> Probe;
        public static readonly string[] Speeds = { "느리게", "보통", "빠르게" };
        public static bool On { get { return Store.Get("voice") != "off"; } set { Store.Set("voice", value ? "on" : "off"); if (!value) Stop(); } }
        public static int Speed { get { int i = Array.IndexOf(Speeds, Store.Get("speed")); return i < 0 ? 1 : i; } set { Store.Set("speed", Speeds[value % 3]); } }
        /// <summary>한국어 음성이 있으면 true</summary>
        public static bool Ready
        {
            get
            {
                if (Probe != null) return true; if (Pack) return true;
                if (ready == null) try { voice = Activator.CreateInstance(Type.GetTypeFromProgID("SAPI.SpVoice", true)); ready = Com.Int(Com.Prop(Com.Get(voice, "GetVoices", "Language=412", ""), "Count")) > 0; } catch (Exception e) { Store.Log("voice", e); ready = false; }
                return ready.Value;
            }
        }
        public static void Recheck() { if (ready == false) { ready = null; voice = null; } }
        // ---- 캐릭터 목소리. voice\\안내자\\글의 지문.mp3 를 이어서 튼다. 읽을 글이 하나도 없을 때만 윈도우 음성으로 읽는다
        static string dir; static readonly Queue<string> queue = new Queue<string>(); static System.Windows.Forms.Timer next; static bool playing; static string backup = ""; static int backPitch;
        static string Folder { get { return dir ?? (dir = Path.Combine(Store.AppDir, "voice")); } }
        /// <summary>캐릭터 목소리 파일이 들어 있는지</summary>
        public static bool Pack { get { try { return Directory.Exists(Folder) && Directory.GetDirectories(Folder).Length > 0; } catch { return false; } } }
        public static string Key(string spoken) { using (var h = System.Security.Cryptography.SHA1.Create()) return BitConverter.ToString(h.ComputeHash(System.Text.Encoding.UTF8.GetBytes(spoken))).Replace("-", "").Substring(0, 16).ToLowerInvariant(); }
        public static string Clip(string guide, string text) { return Path.Combine(Path.Combine(Folder, guide), Key(Spoken(text)) + ".mp3"); }
        [DllImport("winmm.dll", CharSet = CharSet.Unicode)] static extern int mciSendString(string c, System.Text.StringBuilder r, int n, IntPtr h);
        static string Mci(string c) { var b = new System.Text.StringBuilder(64); return mciSendString(c, b, 64, IntPtr.Zero) == 0 ? b.ToString() : null; }
        /// <summary>시험할 때 튼 파일을 받는다</summary>
        public static Action<string[]> Played;
        /// <summary>여러 토막을 차례로 읽는다. 모두 캐릭터 목소리로 있으면 그것으로, 아니면 윈도우 음성으로</summary>
        public static void Say(string guide, int pitch, params string[] parts)
        {
            Stop(); var p = parts.Where(x => Spoken(x) != "").ToArray(); var f = p.Select(x => Clip(guide, x)).ToArray();
            if (Pack && f.Any(File.Exists)) f = f.Where(File.Exists).ToArray();      // 목소리가 없는 글은 화면으로만 보여 준다. 다른 목소리를 섞지 않는다
            if (f.Length > 0 && f.All(File.Exists)) { if (Played != null) { Played(f); return; } backup = string.Join(" ", p); backPitch = pitch; foreach (var x in f) queue.Enqueue(x); if (next == null) { next = new System.Windows.Forms.Timer { Interval = 60 }; next.Tick += (s, e) => Step(); } next.Start(); Step(); return; }
            Say(string.Join(" ", p), pitch);
        }
        static void Step()
        {
            try
            {
                if (playing) { if (Mci("status ocvoice mode") == "playing") return; Mci("close ocvoice"); playing = false; }
                if (queue.Count == 0) { next.Stop(); return; }
                if (Mci("open \"" + queue.Dequeue() + "\" type mpegvideo alias ocvoice") == null) { queue.Clear(); next.Stop(); Say(backup, backPitch); return; } Mci("set ocvoice speed " + new[] { 800, 1000, 1250 }[Speed]); playing = Mci("play ocvoice") != null; if (!playing) Mci("close ocvoice");
            }
            catch (Exception e) { Store.Log("clip", e); queue.Clear(); next.Stop(); }
        }
        /// <summary>읽던 것을 멈추고 새로 읽는다. 다 읽을 때까지 기다리지 않는다</summary>
        public static void Say(string text, int pitch)
        {
            text = Spoken(text); if (text == "" || !Ready) return; if (Probe != null) { Probe(text); return; } if (voice == null) try { voice = Activator.CreateInstance(Type.GetTypeFromProgID("SAPI.SpVoice", true)); } catch { return; }
            int rate = new[] { -4, -1, 3 }[Speed];
            try { Com.Get(voice, "Speak", "<voice required=\"Language=412\"><pitch absmiddle=\"" + pitch + "\"/><rate absspeed=\"" + rate + "\"/>" + SecurityElement.Escape(text) + "</voice>", 1 | 2 | 8); } catch (Exception e) { Store.Log("speak", e); }
        }
        public static void Stop() { queue.Clear(); if (playing) { Mci("close ocvoice"); playing = false; } if (voice != null) try { Com.Get(voice, "Speak", "", 1 | 2); } catch { } }

        static readonly string[][] Words = {
            new[] { "Ctrl", "컨트롤" }, new[] { "Shift", "시프트" }, new[] { "Alt", "알트" }, new[] { "Enter", "엔터" }, new[] { "Tab", "탭" }, new[] { "Esc", "이에스시" }, new[] { "Delete", "딜리트" }, new[] { "Home", "홈" }, new[] { "End", "엔드" }, new[] { "PgDn", "페이지 다운" }, new[] { "Fn", "에프엔" } };
        /// <summary>눈으로 보는 글을 귀로 들을 글로 바꾼다</summary>
        public static string Spoken(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            s = Regex.Replace(s, @"""([^""…]+)\s[^""…\s]*…""([을를]?)", m => "\"" + m.Groups[1].Value + (m.Groups[2].Value == "" ? "\"" : "\", 이 문장을"));      // 줄여 쓴 긴 문장은 온전한 낱말까지만 읽는다
            s = Regex.Replace(s, @"\[=[^\[\]]*\][을를]", "화면에 보이는 수식을");
            // 수식과 코드는 읽으면 오히려 헷갈리므로 화면을 보게 한다
            s = Regex.Replace(s, @"\[=[^\[\]]*\]", "화면에 보이는 수식");
            s = Regex.Replace(s, @"Ctrl \+ \] ?/ ?\[", "컨트롤 대괄호");
            foreach (var w in Words) s = Regex.Replace(s, @"(?<![A-Za-z])" + w[0] + @"(?![A-Za-z])", w[1]);
            s = Regex.Replace(s, @"(컨트롤|시프트|알트|에프엔) \+ ", "$1 "); s = Regex.Replace(s, @"(컨트롤|시프트|알트) ;", "$1 세미콜론"); s = Regex.Replace(s, @"(컨트롤|시프트|알트) =", "$1 등호");
            s = s.Replace("↓", "아래쪽 화살표").Replace("↑", "위쪽 화살표").Replace("→", ", ").Replace("▼", "화살표 단추").Replace("×", "곱하기").Replace("Σ", "").Replace("■", "").Replace("│", "세로줄").Replace("<>", "같지 않음 기호").Replace("$", "달러 기호").Replace("...", " ").Replace("…", " ").Replace("·", ", ");
            s = Regex.Replace(s, @"(\d{4})-(\d{1,2})-(\d{1,2})", m => m.Groups[1].Value + "년 " + int.Parse(m.Groups[2].Value) + "월 " + int.Parse(m.Groups[3].Value) + "일"); s = Regex.Replace(s, @"(?<=[\p{L}\d])~(?=[\p{L}\d])", "부터 ");
            s = Regex.Replace(s, @"(?<=\S)[""\])](?=[가-힣.,])", "").Replace("&", "앤드 기호");      // 닫는 따옴표와 괄호는 조사에 붙여 읽는다
            s = Regex.Replace(s, @"[\[\]""“”‘’()_|*]", " ").Replace("=", " 등호 ").Replace(" + ", " 더하기 "); return Regex.Replace(s, @"\s+", " ").Replace(" .", ".").Replace(" ,", ",").Trim();
        }
    }
}
