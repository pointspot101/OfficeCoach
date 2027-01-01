        /// <summary>눈으로 보는 글을 귀로 들을 글로 바꾼다</summary>
        public static string Spoken(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            s = Regex.Replace(s, @"(?<=\S)\s[^\s""…]*…", " ");      // 줄여 쓴 글의 잘린 낱말은 읽지 않는다
            s = Regex.Replace(s, @"\[=[^\[\]]*\]", "the formula on the screen || 画面に出ている数式");
            /*en foreach (var w in new[] { new[] { "Ctrl", "Control" }, new[] { "Esc", "Escape" }, new[] { "PgDn", "Page Down" }, new[] { "Fn", "Function" } }) s = Regex.Replace(s, @"(?<![A-Za-z])" + w[0] + @"(?![A-Za-z])", w[1]);*/
            /*ja foreach (var w in new[] { new[] { "Ctrl", "コントロール" }, new[] { "Shift", "シフト" }, new[] { "Alt", "オルト" }, new[] { "Enter", "エンター" }, new[] { "Tab", "タブ" }, new[] { "Esc", "エスケープ" }, new[] { "Delete", "デリート" }, new[] { "Home", "ホーム" }, new[] { "End", "エンド" }, new[] { "Fn", "ファンクション" }, new[] { "Excel", "エクセル" }, new[] { "Word", "ワード" }, new[] { "PowerPoint", "パワーポイント" } }) s = Regex.Replace(s, @"(?<![A-Za-z])" + w[0] + @"(?![A-Za-z])", w[1]);*/
            s = Regex.Replace(s, @"(?<=\w) \+ ;", " semicolon || セミコロン"); s = Regex.Replace(s, @"(?<=\w) \+ =", " equals || イコール"); s = Regex.Replace(s, @"(?<=\w) \+ (?=[\w↓↑])", " ");
            s = s.Replace("↓", "down arrow || 下矢印").Replace("↑", "up arrow || 上矢印").Replace("→", ", ").Replace("▼", "the arrow button || 矢印ボタン").Replace("×", " times || 掛ける").Replace("Σ", "").Replace("■", "").Replace("│", "vertical line || 縦線").Replace("<>", "not equal || 等しくない").Replace("$", " dollar sign || ドル記号").Replace("&", " and sign || アンド記号").Replace("…", " ").Replace("...", " ");
            s = Regex.Replace(s, @"[\[\]""“”()_|]", " ").Replace(">=", " greater than or equal to || 以上の記号").Replace("=", " equals || イコール").Replace("*", " star || アスタリスク").Replace(" + ", " plus || 足す"); return Regex.Replace(s, @"\s+", " ").Replace(" .", ".").Replace(" ,", ",").Trim();
        }
