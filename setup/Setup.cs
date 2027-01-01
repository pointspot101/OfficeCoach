using System; using System.Collections.Generic; using System.Diagnostics; using System.Drawing; using System.IO; using System.IO.Compression; using System.Linq; using System.Reflection; using System.Text; using System.Windows.Forms; using Microsoft.Win32;
[assembly: AssemblyTitle("정보원·안보원의 문서 교실 설치")]
[assembly: AssemblyVersion("3.3.0.0")]
static class Setup
{
    /// <summary>ko, en, ja. 명령줄 /lang:en, 지난번에 고른 것, 윈도우 표시 언어 차례로 정한다</summary>
    static string Lang = Pick0();
    static string Pick0() { string was = null; try { using (var k = Registry.CurrentUser.OpenSubKey(Gone)) was = k == null ? null : k.GetValue("Lang") as string; } catch { } if (was != null) return was; var c = System.Globalization.CultureInfo.CurrentUICulture.TwoLetterISOLanguageName; return c == "ko" || c == "ja" ? c : "en"; }
    static string X(string ko, string en, string ja) { return Lang == "en" ? en : Lang == "ja" ? ja : ko; }
    static string Face { get { return X("Malgun Gothic", "Segoe UI", "Yu Gothic UI"); } }
    static string Product { get { return X("정보원·안보원의 문서 교실", "Agents' Document Class", "情報員と保安員の文書教室"); } }
    static readonly string Dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OfficeCoach"), Data = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "OfficeCoach");
    static readonly string[][] Apps = { new[] { "Excel", "excel.exe", "엑셀", "EXCEL" }, new[] { "Word", "winword.exe", "워드", "WINWORD" }, new[] { "PowerPoint", "powerpnt.exe", "파워포인트", "POWERPNT" } };
    static IEnumerable<RegistryView> Views { get { if (Environment.Is64BitOperatingSystem) yield return RegistryView.Registry64; yield return RegistryView.Registry32; } }

    static string AppPath(string exe)
    {
        foreach (var v in Views) foreach (var hive in new[] { RegistryHive.LocalMachine, RegistryHive.CurrentUser }) try { using (var b = RegistryKey.OpenBaseKey(hive, v)) using (var k = b.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\" + exe)) { var p = k == null ? null : (k.GetValue("") as string ?? "").Trim('"'); if (!string.IsNullOrEmpty(p)) return p; } } catch { }
        return null;
    }
    static string HwpPath()
    {
        foreach (var v in Views) try
        {
            using (var b = RegistryKey.OpenBaseKey(RegistryHive.ClassesRoot, v)) using (var c = b.OpenSubKey(@"HWPFrame.HwpObject\CLSID"))
            {
                var id = c == null ? null : c.GetValue("") as string; if (id == null) continue;
                using (var s = b.OpenSubKey(@"CLSID\" + id + @"\LocalServer32")) { var p = s == null ? null : s.GetValue("") as string; if (p == null) continue; int i = p.IndexOf(".exe", StringComparison.OrdinalIgnoreCase); if (i > 0) p = p.Substring(0, i + 4).Trim('"'); return p; }
            }
        } catch { }
        return AppPath("Hwp.exe");
    }
    /// <summary>한글이 64비트인지 실행 파일 머리말에서 확인한다</summary>
    static bool Is64(string exe) { try { using (var f = new BinaryReader(File.Open(exe, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))) { f.BaseStream.Position = 0x3C; f.BaseStream.Position = f.ReadInt32() + 4; return f.ReadUInt16() == 0x8664; } } catch { return false; } }
    static void Put(RegistryKey root, string path, params object[] kv) { using (var k = root.CreateSubKey(path)) for (int i = 0; i < kv.Length; i += 2) k.SetValue((string)kv[i], kv[i + 1]); }
    static void Drop(RegistryKey root, string path) { try { root.DeleteSubKeyTree(path, false); } catch { } }

    static List<string> Running() { var r = new List<string>(); foreach (var a in Apps) if (Process.GetProcessesByName(a[3]).Length > 0) r.Add(Name(a[0])); if (Process.GetProcessesByName("Hwp").Length > 0) r.Add(Name("Hwp")); return r; }
    static void StopOurs() { foreach (var p in Process.GetProcessesByName("HwpCoach")) try { if (!p.CloseMainWindow() || !p.WaitForExit(2000)) p.Kill(); p.WaitForExit(2000); } catch { } }

    const string Mods = @"Software\HNC\HwpUserAction\Modules", Gone = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\OfficeCoach";
    /// <summary>이 컴퓨터에 있는 프로그램. Excel, Word, PowerPoint, Hwp</summary>
    static List<string> Found() { var f = Apps.Where(a => AppPath(a[1]) != null).Select(a => a[0]).ToList(); if (Lang == "ko" && HwpPath() != null) f.Add("Hwp"); return f; }
    public static string Name(string id) { return id == "Hwp" ? X("한글", "Hangul", "ハングル") : X(Apps.First(a => a[0] == id)[2], id, id); }
    /// <summary>윈도우의 regsvr32 로 추가 기능 파일이 스스로 등록하게 한다. 지금 사용자에게만 적용된다</summary>
    static int Reg(string id, bool add)
    {
        int bad = 0; var win = Environment.GetFolderPath(Environment.SpecialFolder.Windows); bool x64 = Environment.Is64BitOperatingSystem;
        // 설치된 오피스와 비트 수가 같은 것을 마지막에 등록해 그것이 남게 한다
        var exe = AppPath(Apps.First(a => a[0] == id)[1]); bool off32 = exe != null && File.Exists(exe) && !Is64(exe);
        foreach (var bit in !x64 ? new[] { "32" } : off32 ? new[] { "64", "32" } : new[] { "32", "64" })
        {
            var dll = Path.Combine(Dir, id, id + "Coach" + bit + ".dll"); if (!File.Exists(dll)) { if (add) bad++; continue; }
            var sys = !x64 ? "System32" : bit == "32" ? "SysWOW64" : Environment.Is64BitProcess ? "System32" : "Sysnative";
            using (var p = Process.Start(new ProcessStartInfo(Path.Combine(win, sys, "regsvr32.exe"), (add ? "" : "/u ") + "/s \"" + dll + "\"") { UseShellExecute = false })) { p.WaitForExit(); if (p.ExitCode != 0) bad++; }
        }
        return bad;
    }
    public static void Install(ICollection<string> want)
    {
        StopOurs(); Directory.CreateDirectory(Dir); var hwp = HwpPath(); bool hwp64 = hwp != null && Is64(hwp); foreach (var id in Apps.Select(a => a[0])) if (!want.Contains(id)) Reg(id, false);
        // 다른 언어로 깔았던 완성본이 섞이지 않게 먼저 지운다
        foreach (var id in want) foreach (var sub in new[] { "forms", "voice" }) try { Directory.Delete(Path.Combine(Dir, id, sub), true); } catch { }
        // 예전 묶음판이 남긴 파일
        foreach (var f in new[] { "OfficeCoach.dll", "HwpCoach.exe", "HwpCoachAddon.dll" }) try { File.Delete(Path.Combine(Dir, f)); } catch { }
        using (var s = Assembly.GetExecutingAssembly().GetManifestResourceStream("payload.zip")) using (var z = new ZipArchive(s, ZipArchiveMode.Read, false, Encoding.UTF8))
            foreach (var e in z.Entries)
            {
                if (e.FullName.EndsWith("/") || !e.FullName.StartsWith(Lang + "/")) continue; var name = e.FullName.Substring(3); if (!want.Contains(name.Split('/')[0])) continue; if (name.Contains("HwpCoachAddon")) { if (name.Contains("64") != hwp64) continue; name = "Hwp/HwpCoachAddon.dll"; }
                var to = Path.Combine(Dir, name.Replace('/', Path.DirectorySeparatorChar)); Directory.CreateDirectory(Path.GetDirectoryName(to)); using (var i = e.Open()) using (var o = File.Create(to)) i.CopyTo(o);
            }
        var me = Assembly.GetExecutingAssembly().Location; var un = Path.Combine(Dir, "OfficeCoachSetup.exe"); if (!string.Equals(me, un, StringComparison.OrdinalIgnoreCase)) File.Copy(me, un, true);
        var u = Registry.CurrentUser; var fail = want.Where(id => id != "Hwp" && Reg(id, true) > 0).ToList();
        if (want.Contains("Hwp")) Put(u, Mods, "OfficeCoach", Path.Combine(Dir, "Hwp", "HwpCoachAddon.dll")); else ForgetHwp();
        Put(u, Gone, "DisplayName", Product, "DisplayVersion", "3.3.0", "Publisher", "Pointspot101", "DisplayIcon", un, "UninstallString", "\"" + un + "\" /uninstall", "QuietUninstallString", "\"" + un + "\" /uninstall /quiet", "InstallLocation", Dir, "NoModify", 1, "NoRepair", 1, "Lang", Lang);
        if (fail.Count > 0) throw new Exception(string.Join(", ", fail.Select(x => Name(x)).ToArray()) + X("에 등록하지 못했습니다. 나머지는 설치됐습니다.", ": could not be registered. The rest was installed.", " に登録できませんでした。残りはインストールされました。"));
    }
    /// <summary>우리가 넣은 한글 등록만 지운다. 사용자가 다른 폴더의 것을 직접 추가했으면 그대로 둔다</summary>
    static void ForgetHwp() { using (var k = Registry.CurrentUser.OpenSubKey(Mods, true)) if (k != null && (k.GetValue("OfficeCoach") as string ?? "").StartsWith(Dir, StringComparison.OrdinalIgnoreCase)) k.DeleteValue("OfficeCoach", false); }
    public static void Uninstall()
    {
        StopOurs(); foreach (var a in Apps) Reg(a[0], false); ForgetHwp(); Drop(Registry.CurrentUser, Gone);
        foreach (var id in Apps.Select(a => a[0]).Concat(new[] { "Hwp" })) try { Directory.Delete(Path.Combine(Dir, id), true); } catch { }
        // 지금 실행 중인 이 파일은 창이 닫힌 뒤에 지운다. 폴더는 비어 있을 때만 지운다
        if (string.Equals(Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location), Dir, StringComparison.OrdinalIgnoreCase)) try { Process.Start(new ProcessStartInfo("cmd.exe", "/c ping -n 6 127.0.0.1 >nul & del /q \"" + Path.Combine(Dir, "OfficeCoachSetup.exe") + "\" & rmdir \"" + Dir + "\"") { CreateNoWindow = true, UseShellExecute = false, WorkingDirectory = Path.GetTempPath() }); } catch { }
        else { try { File.Delete(Path.Combine(Dir, "OfficeCoachSetup.exe")); Directory.Delete(Dir, false); } catch { } }
    }

    class Win : Form
    {
        readonly List<Button> langs = new List<Button>(); public bool Again;
        void Plain() { foreach (var b in langs) b.Visible = false; foreach (var c in picks) c.Visible = false; note.Visible = false; text.Height = S(270); }
        readonly Label head = new Label(), text = new Label(); readonly Button go = new Button(), other = new Button(); readonly List<CheckBox> picks = new List<CheckBox>(); readonly bool un; bool done; readonly float k;
        int S(int v) { return (int)(v * k); }
        public Win(bool uninstall)
        {
            un = uninstall; using (var g = Graphics.FromHwnd(IntPtr.Zero)) k = g.DpiX / 96f; Text = Product + X(un ? " 제거" : " 설치", un ? " - Uninstall" : " - Setup", un ? " - アンインストール" : " - セットアップ"); FormBorderStyle = FormBorderStyle.FixedDialog; MaximizeBox = false; StartPosition = FormStartPosition.CenterScreen; BackColor = Color.White; ClientSize = new Size(S(620), S(430)); Font = new Font(Face, 10.5f); try { Icon = Icon.ExtractAssociatedIcon(Assembly.GetExecutingAssembly().Location); } catch { }
            head.Font = new Font(Face, 18f, FontStyle.Bold); head.SetBounds(S(28), S(40), S(564), S(38)); text.SetBounds(S(28), S(76), S(564), S(270)); text.UseMnemonic = false;
            foreach (var b in new[] { go, other }) { b.FlatStyle = FlatStyle.Flat; b.Font = new Font(Face, 11f, FontStyle.Bold); Controls.Add(b); } go.BackColor = Color.FromArgb(0x0A, 0x5C, 0xFF); go.ForeColor = Color.White; go.FlatAppearance.BorderSize = 0; go.SetBounds(S(28), S(362), S(200), S(46)); other.SetBounds(S(240), S(362), S(120), S(46)); Controls.Add(head); Controls.Add(text); other.Text = X("닫기", "Close", "閉じる"); other.Click += (s, e) => Close(); go.Click += (s, e) => Run(); First();
            if (!un) { int x = 440; foreach (var l in new[] { new[] { "ko", "한국어" }, new[] { "en", "English" }, new[] { "ja", "日本語" } }) { var id = l[0]; var b = new Button { Text = l[1], FlatStyle = FlatStyle.Flat, Font = new Font(Face, 9f, id == Lang ? FontStyle.Bold : FontStyle.Regular), BackColor = id == Lang ? Color.FromArgb(0xE8, 0xEF, 0xFF) : Color.White }; b.SetBounds(S(x - 76), S(8), S(74), S(28)); b.Click += (s, e) => { if (id == Lang) return; Lang = id; Again = true; Close(); }; langs.Add(b); Controls.Add(b); b.BringToFront(); x += 76; } }
        }
        void First()
        {
            if (un) { head.Text = X("정보원·안보원의 문서 교실을 제거할까요?", "Uninstall Agents' Document Class?", "情報員と保安員の文書教室を削除しますか？"); text.Text = X("엑셀, 워드, 파워포인트, 한글에서 [따라하기] 메뉴가 사라집니다. 학습 기록은 남겨 두므로 다시 설치하면 이어서 할 수 있습니다.\n\n직접 만든 문서는 그대로 남습니다.", "The [Coach] tab will be removed from Excel, Word and PowerPoint. Your learning record is kept, so you can carry on if you install again.\n\nDocuments you made are not touched.", "Excel、Word、PowerPoint から [練習ガイド] タブが消えます。学習記録は残すので、もう一度入れれば続きから始められます。\n\n自分で作った文書はそのまま残ります。"); go.Text = X("제거하기", "Uninstall", "削除する"); return; }
            var f = Found(); go.Text = X("설치하기", "Install", "インストール");
            if (f.Count == 0) { head.Text = X("설치할 프로그램이 없습니다", "No program to install to", "対象のソフトがありません"); text.Text = X("이 컴퓨터에서 엑셀, 워드, 파워포인트, 한글을 찾지 못했습니다.\n\n컴퓨터에 설치하는 오피스나 한글이 있어야 합니다. 웹에서 쓰는 오피스에는 넣을 수 없습니다.", "Excel, Word and PowerPoint were not found on this computer.\n\nYou need the desktop version of Office. This cannot be added to Office on the web.", "このパソコンに Excel、Word、PowerPoint が見つかりませんでした。\n\nパソコンに入れて使う Office が必要です。ブラウザーで使う Office には入れられません。"); go.Visible = false; other.Left = S(28); return; }
            head.Text = X("[설치하기]를 누르세요", "Click [Install]", "[インストール] を押してください"); text.Text = X("아래 프로그램에 [따라하기] 탭을 한 번에 넣습니다.", "This adds a [Coach] tab to the programs below.", "下のソフトに [練習ガイド] タブを追加します。"); text.Height = S(30); int y = 118;
            foreach (var id in f) { var c = new CheckBox { Text = Setup.Name(id), Tag = id, Checked = true, Font = new Font(Face, 12f, FontStyle.Bold) }; c.SetBounds(S(32), S(y), S(300), S(32)); Controls.Add(c); picks.Add(c); y += 36; }
            note.Text = X("관리자 권한은 필요 없고, 지금 로그인한 사용자에게만 설치됩니다.\n지울 때는 윈도우 [설정] > [앱]에서 [정보원·안보원의 문서 교실]를 제거하세요.", "No administrator rights are needed. It is installed only for you.\nTo remove it, go to Windows [Settings] > [Apps] and uninstall [Agents' Document Class].", "管理者権限は不要で、今サインインしている人だけに入ります。\n削除するときは Windows の [設定] > [アプリ] から行ってください。"); note.SetBounds(S(28), S(y + 14), S(564), S(60)); note.ForeColor = Color.FromArgb(0x55, 0x55, 0x55); Controls.Add(note);
        }
        readonly Label note = new Label();
        void Run()
        {
            if (done) { Close(); return; } var want = picks.Where(c => c.Checked).Select(c => (string)c.Tag).ToList(); if (!un && want.Count == 0) { text.Text = X("설치할 프로그램을 하나 이상 골라 주세요.", "Choose at least one program.", "1つ以上選んでください。"); return; } var r = Running(); if (r.Count > 0) { Plain(); head.Text = X("먼저 프로그램을 닫아 주세요", "Close these programs first", "先にソフトを閉じてください"); text.Text = X("지금 열려 있는 프로그램: ", "Open now: ", "今開いているソフト: ") + string.Join(", ", r.ToArray()) + X("\n\n작업하던 문서를 저장하고 모두 닫은 뒤, 아래 [다시 시도]를 누르세요.\n\n창이 보이지 않는데도 이 안내가 나오면 컴퓨터를 다시 시작한 뒤 설치해 주세요.", "\n\nSave your work, close them all, then click [Try again].\n\nIf you see this but no window is open, restart the computer and install again.", "\n\n作業中の文書を保存してすべて閉じてから、[もう一度] を押してください。\n\n画面が見えないのにこの案内が出るときは、パソコンを再起動してからお試しください。"); go.Text = X("다시 시도", "Try again", "もう一度"); return; }
            Plain(); head.Text = un ? X("제거하는 중입니다", "Uninstalling", "削除しています") : X("설치하는 중입니다", "Installing", "インストールしています"); text.Text = X("잠시만 기다려 주세요.", "Please wait.", "しばらくお待ちください。"); Cursor = Cursors.WaitCursor; go.Enabled = false; Application.DoEvents();
            try
            {
                if (un) { Uninstall(); head.Text = X("제거했습니다", "Uninstalled", "削除しました"); text.Text = X("이 창을 닫으면 끝입니다.", "You can close this window.", "この画面を閉じれば完了です。"); }
                else { Install(want); head.Text = X("설치가 끝났습니다", "Installed", "インストールが完了しました"); var names = string.Join(", ", want.Select(x => Setup.Name(x)).ToArray()); text.Text = names + X("에 들어갔습니다.\n\n이제 할 일\n\n1. 프로그램을 열고 새 문서를 만드세요.\n2. 위쪽 메뉴 오른쪽 끝의 [따라하기] 탭을 누르세요.\n3. [사용법 배우기]나 [서류 양식 만들기]를 누르면 안내 창이 열립니다.", ": ready.\n\nWhat to do now\n\n1. Open the program and create a new document.\n2. Click the [Coach] tab at the right end of the ribbon.\n3. Click [Learn the basics] or [Make documents] to open the guide window.", " に追加しました。\n\n次にすること\n\n1. ソフトを開いて新しい文書を作ります。\n2. 上のメニューの右端にある [練習ガイド] タブを押します。\n3. [使い方を学ぶ] か [書類を作る] を押すと案内画面が開きます。"); }
                done = true; go.Text = X("완료", "Finish", "完了"); other.Visible = false;
            }
            catch (Exception e) { head.Text = un ? X("제거하지 못했습니다", "Could not uninstall", "削除できませんでした") : X("설치하지 못했습니다", "Could not install", "インストールできませんでした"); text.Text = e.Message + X("\n\n이 화면을 사진으로 찍어 보내 주시면 원인을 찾겠습니다.\n\n", "\n\nPlease send a picture of this window so we can find the cause.\n\n", "\n\nこの画面の写真を送っていただければ原因を調べます。\n\n") + e.GetType().Name; go.Text = X("다시 시도", "Try again", "もう一度"); }
            Cursor = Cursors.Default; go.Enabled = true;
        }
    }
    [System.Runtime.InteropServices.DllImport("user32.dll")] static extern bool SetProcessDPIAware();
    [STAThread] static int Main(string[] a)
    {
        bool un = a.Contains("/uninstall"); var lg = a.FirstOrDefault(x => x.StartsWith("/lang:")); if (lg != null && new[] { "ko", "en", "ja" }.Contains(lg.Substring(6))) Lang = lg.Substring(6); if (a.Contains("/quiet")) { try { if (un) Uninstall(); else { var f = Found(); if (f.Count == 0) return 2; Install(f); } return 0; } catch (Exception e) { File.WriteAllText(Path.Combine(Path.GetTempPath(), "OfficeCoachSetup.log"), e.ToString()); return 1; } }
        try { SetProcessDPIAware(); } catch { } Application.EnableVisualStyles(); Application.SetCompatibleTextRenderingDefault(false); while (true) { var w = new Win(un); Application.Run(w); if (!w.Again) return 0; }
    }
}
