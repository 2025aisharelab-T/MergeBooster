using System;
using System.Text.RegularExpressions;

namespace ExcelDiffAggregator
{
    // Recognises sample / masked values left in a form by whoever sent it out
    // (박oo(6), 김00, ○○과, 010-0000-0000, 홍길동, "예시"). A data row holding one of these is a sample row:
    // its values are placeholders, so the merge may replace them with the values the recipient filled in.
    internal static class SampleValues
    {
        private const string Mask = "oOｏＯ0○◯〇ㅇ*＊xXＸ";

        // 성 + 가림 글자 (+ 괄호 메모): 박oo(6), 김00, 하00(고), 이○○
        private static readonly Regex MaskedName = new Regex(
            "^[가-힣]{1,2}\\s*[" + Regex.Escape(Mask) + "]{1,3}\\s*(\\([^)]{0,8}\\))?$", RegexOptions.Compiled);

        // 가림 글자로 시작하는 짧은 이름: OOO, ○○과, xx팀
        private static readonly Regex MaskedWord = new Regex(
            "^[oO○◯〇ㅇ*＊xX]{2,}\\s*[가-힣]{0,4}$", RegexOptions.Compiled);

        // 0 이나 x 로 가린 전화번호: 010-0000-0000, 02-000-0000, 010-xxxx-xxxx
        private static readonly Regex MaskedPhone = new Regex(
            "^\\(?0\\d{1,2}\\)?[\\s\\-.]?([0xX*]{3,4})[\\s\\-.]?([0xX*]{4})$", RegexOptions.Compiled);

        public static bool IsPlaceholder(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            string s = text.Trim();
            if (s.Length == 0 || s.Length > 40) return false;

            string lower = s.ToLowerInvariant();
            if (s.Contains("예시") || s.Contains("샘플") || lower.Contains("sample") || lower.Contains("example")) return true;
            if (s == "홍길동") return true;

            if (MaskedName.IsMatch(s))
            {
                // "김0" alone could be a code; demand two mask characters or a note in brackets
                int masks = 0;
                foreach (char ch in s) if (Mask.IndexOf(ch) >= 0) masks++;
                if (masks >= 2 || s.Contains("(")) return true;
            }
            if (MaskedWord.IsMatch(s)) return true;
            if (MaskedPhone.IsMatch(s)) return true;
            return false;
        }
    }
}
