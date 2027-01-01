namespace OfficeCoach
{
    /// <summary>프로그램별 판. 빌드할 때 EXCEL, WORD, PPT, HWP 가운데 하나를 정하면 그 프로그램만 다루는 별도 추가 기능이 된다</summary>
    public static class Ed
    {
        /// <summary>화면 언어</summary>
        public static readonly string Lang = "ko";
        /// <summary>스토어판: 프로그램 안에 등록하지 않고 옆에 붙는 별도 창으로 돈다</summary>
#if STORE
        public static readonly bool Side = true;
#else
        public static readonly bool Side = false;
#endif
#if EXCEL
        public const string Kind = "Excel", Title = "엑셀 따라하기", Prog = "OfficeCoachExcel", Core = "5B0C8E57-6A0B-4B8E-9F43-2B7B3E6F2A01", Pane = "5B0C8E57-6A0B-4B8E-9F43-2B7B3E6F2A02";
#elif WORD
        public const string Kind = "Word", Title = "워드 따라하기", Prog = "OfficeCoachWord", Core = "5B0C8E57-6A0B-4B8E-9F43-2B7B3E6F3A01", Pane = "5B0C8E57-6A0B-4B8E-9F43-2B7B3E6F3A02";
#elif PPT
        public const string Kind = "PowerPoint", Title = "파워포인트 따라하기", Prog = "OfficeCoachPowerPoint", Core = "5B0C8E57-6A0B-4B8E-9F43-2B7B3E6F4A01", Pane = "5B0C8E57-6A0B-4B8E-9F43-2B7B3E6F4A02";
#elif HWP
        public const string Kind = "Hwp", Title = "한글 따라하기", Prog = "OfficeCoachHwp", Core = "5B0C8E57-6A0B-4B8E-9F43-2B7B3E6F5A01", Pane = "5B0C8E57-6A0B-4B8E-9F43-2B7B3E6F5A02";
#elif STORE
        public const string Kind = "", Title = "정보원·안보원의 문서 교실", Prog = "OfficeCoach", Core = "5B0C8E57-6A0B-4B8E-9F43-2B7B3E6F1A01", Pane = "5B0C8E57-6A0B-4B8E-9F43-2B7B3E6F1A02";
#else
        public const string Kind = "", Title = "오피스 따라하기", Prog = "OfficeCoach", Core = "5B0C8E57-6A0B-4B8E-9F43-2B7B3E6F1A01", Pane = "5B0C8E57-6A0B-4B8E-9F43-2B7B3E6F1A02";
#endif
    }
}
