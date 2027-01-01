using System.Collections.Generic;
using System.Linq;
namespace OfficeCoach
{
    /// <summary>8주 교육과정. 과정 이름은 각 프로그램의 과정 이름과 같아야 한다</summary>
    public class Week { public int No; public string Title, Do, Home, With; public string[] Excel = { }, Word = { }, PowerPoint = { }, Hwp = { }; public string[] For(string kind) { return kind == "Excel" ? Excel : kind == "Word" ? Word : kind == "PowerPoint" ? PowerPoint : Hwp; } }
    public class Track { public string Title; public string[] Excel = { }, Word = { }, PowerPoint = { }, Hwp = { }; public string[] For(string kind) { return kind == "Excel" ? Excel : kind == "Word" ? Word : kind == "PowerPoint" ? PowerPoint : Hwp; } }
    public static class Course
    {
        static string[] L(params string[] a) { return a; }
        public static readonly string[][] Apps = new[] { L("Excel", "Excel"), L("Word", "Word"), L("PowerPoint", "PowerPoint") }.Where(a => Ed.Kind == "" || a[0] == Ed.Kind).ToArray();
        public static readonly string Time = "10 min review, 15 min demo, 35 min together, 20 min alone, 10 min feedback || 復習10分、見本15分、一緒に練習35分、ひとりで練習20分、ふり返り10分";
        public static readonly Week[] Weeks = {
            new Week { No = 1, Title = "First steps and files || はじめの一歩とファイル管理", Word = L("Write a line and save || 1行書いて保存する"), Home = "Save a file in your practice folder, close it and open it again. || 練習用フォルダーにファイルを保存し、閉じてからもう一度開きます。", With = "click, double-click, drag, make a folder || クリックとダブルクリック、ドラッグ、フォルダーの作成" },
            new Week { No = 2, Title = "Writing in Word || Word で文書を作る", Word = L("Type and format text || 文字の入力と飾り", "Company memo || 社内通知"), Home = "Change the date and save it under a new name. || 日付を変えて、別の名前で保存します。" },
            new Week { No = 3, Title = "Documents for a job search || 就職の書類", Word = L("Make a table || 表を作る", "Resume || 職務経歴書", "Cover letter || 送付状"), Home = "Edit one line of the experience table and check the print preview. || 経歴の表を1行直して、印刷プレビューを見ます。", With = "use made-up contact details and jobs || 連絡先と経歴は架空のものを使います" },
            new Week { No = 4, Title = "Excel basics || Excel の基礎", Excel = L("Type and move || 入力と移動", "Sum and average || 合計と平均", "Household budget || 家計簿"), Home = "Change one item and check the total and average. || 項目を1つ変えて、合計と平均を確かめます。" },
            new Week { No = 5, Title = "Excel at work || Excel の事務練習", Excel = L("Fill a formula down || 数式をコピーする", "Quotation || 見積書"), Home = "Change a quantity and check the total again. || 数量を変えて、合計をもう一度確かめます。" },
            new Week { No = 6, Title = "PowerPoint", PowerPoint = L("Slides and text || スライドと文字", "Three-slide talk || 3枚の要約発表"), Home = "Change the slide order and start the show. || スライドの順番を変えて、発表を始めます。" },
            new Week { No = 7, Title = "Sending documents || 書類のやりとり", Word = L("Meeting notice || 会議の案内文"), Excel = L("Meeting budget || 会議費の予算表"), Home = "Compare the file name and the attachment before you send it. || 送る前に、ファイル名と添付の内容を見比べます。", With = "attach both files to a draft email and leave the address empty || メールの下書きに2つのファイルを添付し、宛先は空けておきます" },
            new Week { No = 8, Title = "All on your own || ひとりで総合練習", Word = L("Event notice on your own || ひとりで作る行事の案内文"), Excel = L("Event budget on your own || ひとりで作る行事の予算表"), Home = "Open both files again after you edit and save them without help. || 手助けなしで直して保存した2つのファイルを、もう一度開きます。" } };
        public static readonly Track[] Tracks = {
            new Track { Title = "Suggested: looking for a job || おすすめ: 就職の書類から", Word = L("Resume || 職務経歴書", "Cover letter || 送付状", "Business report || 業務報告書"), Excel = L("Invoice || 請求書"), PowerPoint = L("Three-slide talk || 3枚の要約発表") },
            new Track { Title = "Suggested: back to office work || おすすめ: 事務の仕事に戻る", Excel = L("Weekly shifts || 週間シフト表", "Budget vs actual || 予算実績表"), PowerPoint = L("Weekly report || 週間業務報告"), Word = L("Meeting minutes || 議事録", "Purchase request || 稟議書") },
            new Track { Title = "Suggested: new to computers || おすすめ: パソコンが初めてなら", Word = L("Write a line and save || 1行書いて保存する"), Excel = L("Type and move || 入力と移動", "Household budget || 家計簿"), PowerPoint = L("Slides and text || スライドと文字") } };
    }
}
