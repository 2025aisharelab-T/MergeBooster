using System;
using System.Collections.Generic;

namespace ExcelDiffAggregator
{
    // What the detector decided for one base sheet
    internal class SheetLayout
    {
        public int HeaderTop;        // 머리글 블록 첫 행 (0 = 머리글 없음)
        public int HeaderRow;        // 머리글 블록 마지막 행 = 데이터 바로 위 행 (0 = 머리글 없음)
        public int[] KeyCols;        // 기준열 (null = 기준열 없음 → 위치 맞춤)
        public bool KeyFillDown;     // 세로 병합된 앞쪽 기준열은 위 값을 이어받아 키를 만듦
        public string Reason = "";   // 로그·보고서용 설명
    }

    // Finds the header block and the key (reference) columns of a sheet from its values alone,
    // so the merge works on any form layout without the user typing anything.
    internal static class LayoutDetector
    {
        private const int ScanRows = 30;        // 머리글은 위쪽 30행 안에 있다고 봄
        private const int MaxHeaderLevels = 4;  // 다단 머리글 최대 단수
        private const int MaxKeyCombo = 3;      // 조합 기준열 최대 개수
        private const int MaxKeyScanCols = 8;   // 조합 기준열은 앞쪽 8개 열 안에서 찾음

        private static string T(object[,] a, int r, int c)
        {
            return SheetState.Text(SheetState.Get(a, r, c));
        }

        private static bool IsNumber(string s)
        {
            double d;
            return CompareRules.TryNumber(s, out d);
        }

        // ---------- header ----------

        // Header row = the first row (top 30) that holds many distinct text labels; a lone title row is skipped.
        // Rows right below that fill the gaps of a merged upper row with text are taken as extra header levels.
        public static int DetectHeaderRow(object[,] a, int rows, int cols, out int top)
        {
            top = 0;
            int limit = Math.Min(rows, ScanRows);
            if (limit < 1) return 0;

            int[] score = new int[limit + 1];
            int best = 0;
            for (int r = 1; r <= limit; r++)
            {
                int nonEmpty = 0, text = 0;
                HashSet<string> distinct = new HashSet<string>(StringComparer.Ordinal);
                for (int c = 1; c <= cols; c++)
                {
                    string s = T(a, r, c);
                    if (s.Length == 0) continue;
                    nonEmpty++;
                    if (IsNumber(s)) continue;
                    text++;
                    distinct.Add(s);
                }
                // Labels are text: at least two of them, and they make up most of the row
                bool candidate = text >= 2 && text * 10 >= nonEmpty * 6;
                score[r] = candidate ? distinct.Count : 0;
                if (score[r] > best) best = score[r];
            }
            if (best == 0) return 0;

            int need = Math.Max(2, (int)Math.Ceiling(best * 0.6));
            int first = 0;
            for (int r = 1; r <= limit; r++)
            {
                if (score[r] >= need) { first = r; break; }
            }
            if (first == 0) return 0;

            int h = first;
            while (h - first + 1 < MaxHeaderLevels && h + 1 <= rows && ContinuesHeader(a, h, h + 1, cols)) h++;
            top = first;
            return h;
        }

        // A lower header level: only text, at least as many cells as the upper row, and it fills
        // at least one gap that a merged upper label leaves (e.g. "2026년01월" over "계 | 남 | 여")
        private static bool ContinuesHeader(object[,] a, int upper, int lower, int cols)
        {
            int upperFirst = 0, upperCount = 0;
            for (int c = 1; c <= cols; c++)
            {
                if (T(a, upper, c).Length == 0) continue;
                if (upperFirst == 0) upperFirst = c;
                upperCount++;
            }
            if (upperFirst == 0) return false;

            int lowerCount = 0;
            bool fillsGap = false;
            for (int c = 1; c <= cols; c++)
            {
                string s = T(a, lower, c);
                if (s.Length == 0) continue;
                if (IsNumber(s)) return false;
                lowerCount++;
                if (c > upperFirst && T(a, upper, c).Length == 0) fillsGap = true;
            }
            return fillsGap && lowerCount >= 2 && lowerCount >= upperCount;
        }

        // Column labels from the header block. Upper levels carry merged labels to the right;
        // levels are joined with " > ". A repeated label gets "#2", "#3" so every column stays distinct.
        public static string[] BuildLabels(object[,] a, int top, int headerRow, int cols)
        {
            string[] labels = new string[cols + 1];
            for (int c = 0; c <= cols; c++) labels[c] = "";
            if (headerRow < 1 || top < 1 || top > headerRow) return labels;

            string[] carry = new string[headerRow - top + 1];
            for (int i = 0; i < carry.Length; i++) carry[i] = "";

            for (int c = 1; c <= cols; c++)
            {
                List<string> parts = new List<string>();
                for (int r = top; r <= headerRow; r++)
                {
                    string s = T(a, r, c);
                    if (r < headerRow)
                    {
                        if (s.Length > 0) carry[r - top] = s;
                        else s = carry[r - top];
                    }
                    if (s.Length > 0 && (parts.Count == 0 || parts[parts.Count - 1] != s)) parts.Add(s);
                }
                labels[c] = string.Join(" > ", parts.ToArray());
            }

            Dictionary<string, int> seen = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (int c = 1; c <= cols; c++)
            {
                string l = labels[c];
                if (l.Length == 0) continue;
                int n;
                seen.TryGetValue(l, out n);
                n++;
                seen[l] = n;
                if (n > 1) labels[c] = l + "#" + n;
            }
            return labels;
        }

        public static Dictionary<string, int> LabelMap(string[] labels)
        {
            Dictionary<string, int> map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (int c = 1; c < labels.Length; c++)
            {
                string l = labels[c];
                if (!string.IsNullOrEmpty(l) && !map.ContainsKey(l)) map[l] = c;
            }
            return map;
        }

        // ---------- key columns ----------

        // Key = the leftmost column whose values below the header are filled and all different.
        // If none, the shortest run of adjacent label columns whose combination is unique
        // (front columns may be vertically merged, so they inherit the value above).
        public static int[] DetectKeyColumns(object[,] a, int headerRow, int rows, int cols, MergeOptions opt, out bool fillDown)
        {
            fillDown = false;
            List<int> dataRows = new List<int>();
            for (int r = headerRow + 1; r <= rows; r++)
            {
                for (int c = 1; c <= cols; c++)
                {
                    if (T(a, r, c).Length > 0) { dataRows.Add(r); break; }
                }
            }
            if (dataRows.Count < 2) return null;
            int need = (int)Math.Ceiling(dataRows.Count * 0.9);

            // Pass 1: text columns, pass 2: whole-number columns (codes, 사번). Decimal columns are data, never keys.
            for (int pass = 1; pass <= 2; pass++)
            {
                for (int c = 1; c <= cols; c++)
                {
                    int filled = 0, numeric = 0;
                    bool fractional = false;
                    HashSet<string> distinct = new HashSet<string>(StringComparer.Ordinal);
                    foreach (int r in dataRows)
                    {
                        string s = T(a, r, c);
                        if (s.Length == 0) continue;
                        filled++;
                        double d;
                        if (CompareRules.TryNumber(s, out d))
                        {
                            numeric++;
                            if (Math.Abs(d - Math.Round(d)) > 1e-9) fractional = true;
                        }
                        distinct.Add(CompareRules.KeyText(s, opt));
                    }
                    if (filled < need || distinct.Count != filled) continue;
                    bool textCol = numeric * 2 < filled;
                    if (pass == 1 && textCol) return new int[] { c };
                    // A running number (순번 1, 2, 3…) is renumbered when a row is inserted, so it never identifies a row
                    if (pass == 2 && !textCol && !fractional && !IsRunningNumber(a, dataRows, c)) return new int[] { c };
                }
            }

            // Combination of adjacent text label columns near the left edge
            int scan = Math.Min(cols, MaxKeyScanCols);
            for (int len = 2; len <= MaxKeyCombo; len++)
            {
                for (int start = 1; start + len - 1 <= scan; start++)
                {
                    int[] combo = new int[len];
                    for (int i = 0; i < len; i++) combo[i] = start + i;
                    if (!AllLabelColumns(a, dataRows, combo)) continue;
                    // Inheriting the value above first: vertically merged group labels (시도 over several 시군구) are the usual case
                    foreach (bool fd in new bool[] { true, false })
                    {
                        string[] keys = BuildKeys(a, headerRow + 1, rows, combo, fd, opt);
                        int filled = 0;
                        HashSet<string> distinct = new HashSet<string>(StringComparer.Ordinal);
                        bool dup = false;
                        foreach (int r in dataRows)
                        {
                            string k = keys[r];
                            if (k.Length == 0) continue;
                            filled++;
                            if (!distinct.Add(k)) { dup = true; break; }
                        }
                        if (!dup && filled >= need)
                        {
                            fillDown = fd;
                            return combo;
                        }
                    }
                }
            }
            return null;
        }

        // ---------- serial numbers and sample rows ----------

        private static readonly string[] SerialLabels = { "순번", "연번", "번호", "no", "no.", "#" };

        // Running-number columns (순번 1, 2, 3…): renumbered by every sender, so never taken from a modified file
        public static HashSet<int> DetectSerialColumns(object[,] a, int headerRow, int rows, int cols, string[] labels)
        {
            HashSet<int> result = new HashSet<int>();
            List<int> dataRows = new List<int>();
            for (int r = headerRow + 1; r <= rows; r++)
            {
                for (int c = 1; c <= cols; c++)
                {
                    if (T(a, r, c).Length > 0) { dataRows.Add(r); break; }
                }
            }
            for (int c = 1; c <= cols; c++)
            {
                string label = (labels != null && c < labels.Length && labels[c] != null) ? labels[c].Trim().ToLowerInvariant() : "";
                int numeric = 0;
                foreach (int r in dataRows) if (IsNumber(T(a, r, c))) numeric++;
                bool mostlyNumbers = dataRows.Count > 0 && numeric * 2 >= dataRows.Count;
                if (!mostlyNumbers) continue;
                if (Array.IndexOf(SerialLabels, label) >= 0 || (numeric >= 3 && IsRunningNumber(a, dataRows, c)))
                {
                    result.Add(c);
                }
            }
            return result;
        }

        // Data rows that hold at least one sample value (박oo(6), 010-0000-0000…) outside the skipped columns
        public static HashSet<int> DetectSampleRows(object[,] a, int headerRow, int rows, int cols, HashSet<int> skipCols)
        {
            HashSet<int> result = new HashSet<int>();
            for (int r = headerRow + 1; r <= rows; r++)
            {
                for (int c = 1; c <= cols; c++)
                {
                    if (skipCols != null && skipCols.Contains(c)) continue;
                    if (SampleValues.IsPlaceholder(T(a, r, c))) { result.Add(r); break; }
                }
            }
            return result;
        }

        // Values that go up by exactly 1 from row to row
        private static bool IsRunningNumber(object[,] a, List<int> dataRows, int c)
        {
            double prev = double.NaN;
            int steps = 0;
            foreach (int r in dataRows)
            {
                double d;
                if (!CompareRules.TryNumber(T(a, r, c), out d)) continue;
                if (!double.IsNaN(prev))
                {
                    if (Math.Abs(d - prev - 1) > 1e-9) return false;
                    steps++;
                }
                prev = d;
            }
            return steps > 0;
        }

        // Every column of the combination holds at least one value, and mostly text
        private static bool AllLabelColumns(object[,] a, List<int> dataRows, int[] combo)
        {
            foreach (int c in combo)
            {
                int filled = 0, numeric = 0;
                foreach (int r in dataRows)
                {
                    string s = T(a, r, c);
                    if (s.Length == 0) continue;
                    filled++;
                    if (IsNumber(s)) numeric++;
                }
                if (filled == 0 || numeric * 2 >= filled) return false;
            }
            return true;
        }

        // Row keys for rows first..last (index = row number, "" = no key). With fillDown, an empty value in a
        // front key column takes the last value above it; the last key column itself must be filled.
        public static string[] BuildKeys(object[,] a, int first, int last, int[] keyCols, bool fillDown, MergeOptions opt)
        {
            string[] keys = new string[Math.Max(last, 0) + 1];
            for (int i = 0; i < keys.Length; i++) keys[i] = "";
            if (keyCols == null || keyCols.Length == 0) return keys;

            string[] carry = new string[keyCols.Length];
            for (int i = 0; i < carry.Length; i++) carry[i] = "";

            for (int r = Math.Max(first, 1); r <= last; r++)
            {
                string[] parts = new string[keyCols.Length];
                bool any = false;
                for (int i = 0; i < keyCols.Length; i++)
                {
                    string s = CompareRules.KeyText(T(a, r, keyCols[i]), opt);
                    if (fillDown && i < keyCols.Length - 1)
                    {
                        if (s.Length > 0) carry[i] = s;
                        else s = carry[i];
                    }
                    parts[i] = s;
                    if (s.Length > 0) any = true;
                }
                if (fillDown && parts[keyCols.Length - 1].Length == 0) continue;
                if (any) keys[r] = string.Join("\u001F", parts);
            }
            return keys;
        }

        // For user-chosen key columns: inherit the value above in front columns (vertically merged group labels)
        // only when that gives fewer duplicate keys than reading every cell as it is
        public static bool ChooseFillDown(object[,] a, int headerRow, int rows, int[] keyCols, MergeOptions opt)
        {
            if (keyCols == null || keyCols.Length < 2) return false;
            int dupFill = CountDuplicateKeys(BuildKeys(a, headerRow + 1, rows, keyCols, true, opt), headerRow + 1, rows);
            int dupPlain = CountDuplicateKeys(BuildKeys(a, headerRow + 1, rows, keyCols, false, opt), headerRow + 1, rows);
            return dupFill < dupPlain;
        }

        // Rows whose key already appeared above (empty keys are not counted)
        public static int CountDuplicateKeys(string[] keys, int first, int last)
        {
            HashSet<string> seen = new HashSet<string>(StringComparer.Ordinal);
            int dup = 0;
            for (int r = Math.Max(first, 1); r <= last && r < keys.Length; r++)
            {
                string k = keys[r];
                if (string.IsNullOrEmpty(k)) continue;
                if (!seen.Add(k)) dup++;
            }
            return dup;
        }

        // ---------- aligning a modified file ----------

        // Finds the modified file's header row: the row (with the same number of header levels) whose labels
        // match the most base labels. Handles title rows inserted or removed above the table.
        public static int FindModHeaderRow(object[,] mod, int modRows, int modCols, int levels, Dictionary<string, int> baseLabels, int preferred, out string[] modLabels, out int matched)
        {
            modLabels = new string[modCols + 1];
            matched = 0;
            int bestRow = 0;
            int limit = Math.Min(modRows, ScanRows + MaxHeaderLevels);
            for (int h = levels; h <= limit; h++)
            {
                string[] labels = BuildLabels(mod, h - levels + 1, h, modCols);
                int m = 0;
                for (int c = 1; c <= modCols; c++)
                {
                    if (labels[c].Length > 0 && baseLabels.ContainsKey(labels[c])) m++;
                }
                // Prefer the base's own header row on a tie, so an unchanged form never moves
                if (m > matched || (m == matched && m > 0 && h == preferred))
                {
                    matched = m;
                    bestRow = h;
                    modLabels = labels;
                }
            }
            return bestRow;
        }

        public static string Describe(SheetLayout l, string[] baseLabels)
        {
            string head = l.HeaderRow == 0
                ? "머리글 없음"
                : (l.HeaderTop == l.HeaderRow ? string.Format("머리글 {0}행", l.HeaderRow) : string.Format("머리글 {0}~{1}행", l.HeaderTop, l.HeaderRow));
            if (l.KeyCols == null) return head + " · 기준열 없음(같은 위치로 맞춤)";
            List<string> names = new List<string>();
            foreach (int c in l.KeyCols)
            {
                string lab = (baseLabels != null && c < baseLabels.Length) ? baseLabels[c] : "";
                names.Add(lab.Length > 0 ? ChangeItem.ColumnLetter(c) + "(" + lab + ")" : ChangeItem.ColumnLetter(c));
            }
            return head + " · 기준열 " + string.Join(" + ", names.ToArray()) + (l.KeyFillDown ? " (병합 칸은 위 값 이어받음)" : "");
        }
    }
}
