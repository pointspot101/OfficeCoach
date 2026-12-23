using System.Collections.Generic;
using System.Linq;

namespace OfficeCoach
{
    /// <summary>8주 교육과정(주 1회 90분). 과정 이름은 각 프로그램의 과정 이름과 같아야 한다</summary>
    public class Week { public int No; public string Title, Do, Home, With; public string[] Excel = { }, Word = { }, PowerPoint = { }, Hwp = { }; public string[] For(string kind) { return kind == "Excel" ? Excel : kind == "Word" ? Word : kind == "PowerPoint" ? PowerPoint : Hwp; } }
    public class Track { public string Title; public string[] Excel = { }, Word = { }, PowerPoint = { }, Hwp = { }; public string[] For(string kind) { return kind == "Excel" ? Excel : kind == "Word" ? Word : kind == "PowerPoint" ? PowerPoint : Hwp; } }
    public static class Course
    {
        static string[] L(params string[] a) { return a; }
        public static readonly string[][] Apps = new[] { L("Excel", "엑셀"), L("Word", "워드"), L("PowerPoint", "파워포인트"), L("Hwp", "한글") }.Where(a => Ed.Kind == "" || a[0] == Ed.Kind).ToArray();
        public static readonly string Time = "복습 10분, 시범 15분, 함께 실습 35분, 혼자 실습 20분, 피드백 10분";
        public static readonly Week[] Weeks = {
            new Week { No = 1, Title = "컴퓨터 기초와 파일 관리", Hwp = L("한 줄 쓰고 저장하기"), Word = L("한 줄 쓰고 저장하기"), Home = "연습 폴더에 파일을 저장하고 닫은 뒤 다시 엽니다.", With = "클릭과 두 번 클릭, 끌기, 폴더 만들기" },
            new Week { No = 2, Title = "한글 문서 편집", Hwp = L("글 입력과 꾸미기", "모임 안내문"), Home = "날짜를 바꾸고 다른 이름으로 저장합니다." },
            new Week { No = 3, Title = "워드와 취업 서류", Word = L("표 만들기", "이력서", "자기소개서"), Home = "표의 경력 한 줄을 고치고 인쇄 미리 보기를 합니다.", With = "연락처와 경력은 가상의 것을 씁니다" },
            new Week { No = 4, Title = "엑셀 기초", Excel = L("입력과 이동", "합계와 평균", "생활비 기록장"), Home = "한 항목을 바꿔 합계와 평균을 확인합니다." },
            new Week { No = 5, Title = "엑셀 사무 실습", Excel = L("곱하기와 채우기", "견적서"), Home = "수량을 바꿔 총액을 다시 확인합니다." },
            new Week { No = 6, Title = "파워포인트", PowerPoint = L("슬라이드와 글자", "3장 요약 발표"), Home = "슬라이드 순서를 바꾸고 발표를 시작합니다." },
            new Week { No = 7, Title = "업무 문서 전달", Hwp = L("회의 안내문"), Word = L("회의 안내문"), Excel = L("회의 예산표"), Home = "발송 전에 파일 이름과 첨부 내용을 대조합니다.", With = "메일 초안에 두 파일 첨부하기. 받는 사람은 비워 둡니다" },
            new Week { No = 8, Title = "종합 독립 실습", Hwp = L("혼자 만드는 행사 안내문"), Word = L("혼자 만드는 행사 안내문"), Excel = L("혼자 만드는 행사 예산표"), Home = "도움 없이 수정하고 저장한 두 파일을 다시 엽니다." } };
        public static readonly Track[] Tracks = {
            new Track { Title = "추천: 취업 서류부터", Word = L("이력서", "자기소개서", "업무 보고서"), Excel = L("거래명세서"), Hwp = L("모임 안내문", "교육 신청서"), PowerPoint = L("3장 요약 발표") },
            new Track { Title = "추천: 사무 업무 다시 익히기", Excel = L("주간 근무표", "예산 대비 실적표"), PowerPoint = L("주간 업무 보고"), Word = L("회의록"), Hwp = L("내부 기안문") },
            new Track { Title = "추천: 컴퓨터가 처음이라면", Hwp = L("한 줄 쓰고 저장하기", "모임 안내문"), Word = L("한 줄 쓰고 저장하기"), Excel = L("입력과 이동", "생활비 기록장"), PowerPoint = L("슬라이드와 글자") } };
    }
}
