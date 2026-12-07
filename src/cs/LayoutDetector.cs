using System;
using System.Collections.Generic;

namespace ExcelDiffAggregator
{
    // Merged cell bounds inside the top rows of a sheet (1-based; 0 = not merged)
    public class HeaderMergeMap
    {
        public int Rows { get; private set; }
        public int Cols { get; private set; }
        private readonly int[,] topRow;
        private readonly int[,] bottomRow;
        private readonly int[,] leftCol;
        private readonly int[,] rightCol;

        public HeaderMergeMap(int rows, int cols)
        {
            Rows = Math.Max(0, rows);
            Cols = Math.Max(0, cols);
            topRow = new int[Rows + 1, Cols + 1];
            bottomRow = new int[Rows + 1, Cols + 1];
            leftCol = new int[Rows + 1, Cols + 1];
            rightCol = new int[Rows + 1, Cols + 1];
        }

        public void AddMerge(int top, int left, int bottom, int right)
        {
            if (bottom < top || right < left) return;
            int rMax = Math.Min(bottom, Rows);
            int cMax = Math.Min(right, Cols);
            for (int r = Math.Max(1, top); r <= rMax; r++)
            {
                for (int c = Math.Max(1, left); c <= cMax; c++)
                {
                    topRow[r, c] = top;
                    bottomRow[r, c] = bottom;
                    leftCol[r, c] = left;
                    rightCol[r, c] = right;
                }
            }
        }

        public bool Contains(int r, int c)
        {
            return r >= 1 && r <= Rows && c >= 1 && c <= Cols;
        }

        public int TopRow(int r, int c) { return Contains(r, c) ? topRow[r, c] : 0; }
        public int BottomRow(int r, int c) { return Contains(r, c) ? bottomRow[r, c] : 0; }
        public int LeftCol(int r, int c) { return Contains(r, c) ? leftCol[r, c] : 0; }
        public int RightCol(int r, int c) { return Contains(r, c) ? rightCol[r, c] : 0; }

        public bool ExtendsPastRow(int top, int bottom, int cols)
        {
            int cLim = Math.Min(cols, Cols);
            int rLim = Math.Min(bottom, Rows);
            for (int r = Math.Max(1, top); r <= rLim; r++)
            {
                for (int c = 1; c <= cLim; c++)
                {
                    if (bottomRow[r, c] > bottom) return true;
                }
            }
            return false;
        }

        public int MaxBottomRow(int top, int bottom, int cols)
        {
            int best = bottom;
            int cLim = Math.Min(cols, Cols);
            int rLim = Math.Min(bottom, Rows);
            for (int r = Math.Max(1, top); r <= rLim; r++)
            {
                for (int c = 1; c <= cLim; c++)
                {
                    if (bottomRow[r, c] > best) best = bottomRow[r, c];
                }
            }
            return best;
        }

        public int MinTopRow(int row, int cols)
        {
            int best = row;
            int cLim = Math.Min(cols, Cols);
            if (row < 1 || row > Rows) return row;
            for (int c = 1; c <= cLim; c++)
            {
                int t = topRow[row, c];
                if (t > 0 && t < best) best = t;
            }
            return best;
        }
    }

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
        // Rows right below that fill the gaps of a merged upper row with text — or stay inside a vertically
        // merged header cell — are taken as extra header levels.
        public static int DetectHeaderRow(object[,] a, int rows, int cols, out int top)
        {
            return DetectHeaderRow(a, rows, cols, out top, null);
        }

        public static int DetectHeaderRow(object[,] a, int rows, int cols, out int top, HeaderMergeMap merges)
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
            while (h + 1 <= rows)
            {
                bool multiLevel = h - first + 1 < MaxHeaderLevels && ContinuesHeader(a, h, h + 1, cols, merges);
                bool mergedDown = merges != null && h - first < 8 && HeaderMergeExtendsPast(a, first, h, cols, merges);
                if (!multiLevel && !mergedDown) break;
                h++;
            }
            top = first;
            return h;
        }

        // Resolves the full merged top..bottom span when the user specifies one row of a vertically merged header
        public static void ResolveManualHeaderSpan(object[,] a, int row, int rows, int cols, HeaderMergeMap merges, out int top, out int bottom)
        {
            top = row;
            bottom = row;
            if (row < 1 || merges == null) return;
            for (int c = 1; c <= cols; c++)
            {
                int mTop = merges.TopRow(row, c);
                int mBot = merges.BottomRow(row, c);
                int mLeft = merges.LeftCol(row, c);
                if (mTop <= 0 || mBot <= mTop) continue;
                if (T(a, mTop, mLeft).Length == 0) continue;
                if (mTop < top && row - mTop < 8) top = mTop;
                if (mBot > bottom && mBot - top < 8) bottom = Math.Min(rows, mBot);
            }
        }

        private static bool HeaderMergeExtendsPast(object[,] a, int top, int bottom, int cols, HeaderMergeMap merges)
        {
            if (merges == null) return false;
            for (int r = top; r <= bottom; r++)
            {
                for (int c = 1; c <= cols; c++)
                {
                    int mBot = merges.BottomRow(r, c);
                    if (mBot <= bottom) continue;
                    int mTop = merges.TopRow(r, c);
                    int mLeft = merges.LeftCol(r, c);
                    if (mTop >= top && T(a, mTop, mLeft).Length > 0) return true;
                }
            }
            return false;
        }

        // A lower header level: only text, fills at least one gap that a merged upper label leaves
        // (e.g. "2026년01월" over "계 | 남 | 여"), and covers the upper columns either directly or via vertical merge.
        private static bool ContinuesHeader(object[,] a, int upper, int lower, int cols, HeaderMergeMap merges)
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
            bool splitsMerged = false;
            for (int c = 1; c <= cols; c++)
            {
                string s = T(a, lower, c);
                if (s.Length == 0) continue;
                if (IsNumber(s)) return false;
                lowerCount++;
                if (c > upperFirst && T(a, upper, c).Length == 0) fillsGap = true;
                if (c > 1 && T(a, upper, c).Length == 0 && T(a, upper, c - 1).Length > 0 && T(a, lower, c - 1).Length > 0)
                    splitsMerged = true;
            }
            if (!fillsGap || lowerCount < 2) return false;
            if (lowerCount >= upperCount) return true;
            if (merges != null)
            {
                for (int c = 1; c <= cols; c++)
                {
                    if (T(a, upper, c).Length > 0 && T(a, lower, c).Length == 0 && merges.BottomRow(upper, c) < lower)
                        return false;
                }
                return true;
            }
            return splitsMerged;
        }

        // Column labels from the header block. Upper levels carry merged labels to the right;
        // levels are joined with " > ". A repeated label gets "#2", "#3" so every column stays distinct.
        public static string[] BuildLabels(object[,] a, int top, int headerRow, int cols)
        {
            return BuildLabels(a, top, headerRow, cols, null);
        }

        public static string[] BuildLabels(object[,] a, int top, int headerRow, int cols, HeaderMergeMap merges)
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
                    if (merges != null)
                    {
                        if (s.Length == 0)
                        {
                            int mTop = merges.TopRow(r, c);
                            int mLeft = merges.LeftCol(r, c);
                            if (mTop >= top && (mTop < r || (r < headerRow && mLeft < c)))
                                s = T(a, mTop, mLeft);
                        }
                    }
                    else if (r < headerRow)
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
        // match the most base labels. Handles title rows inserted or removed above the table,
        // as well as vertically merged headers whose span differs from or matches the base.
        public static int FindModHeaderRow(object[,] mod, int modRows, int modCols, int levels, Dictionary<string, int> baseLabels, int preferred, out string[] modLabels, out int matched)
        {
            return FindModHeaderRow(mod, modRows, modCols, levels, baseLabels, preferred, out modLabels, out matched, null);
        }

        public static int FindModHeaderRow(object[,] mod, int modRows, int modCols, int levels, Dictionary<string, int> baseLabels, int preferred, out string[] modLabels, out int matched, HeaderMergeMap modMerges)
        {
            modLabels = new string[modCols + 1];
            matched = 0;
            int bestRow = 0;
            int bestScore = -1;
            int limit = Math.Min(modRows, ScanRows + MaxHeaderLevels);
            for (int h = levels; h <= limit; h++)
            {
                int candTop = h - levels + 1;
                string[] labels = BuildLabels(mod, candTop, h, modCols, modMerges);
                int m = CountLabelMatches(labels, modCols, baseLabels);
                // Prefer windows that start at an actual label row, cover any vertical merge, and match preferred row
                int tie = (RowHasText(mod, candTop, modCols) ? 4 : 0)
                        + (!HeaderMergeExtendsPast(mod, candTop, h, modCols, modMerges) ? 2 : 0)
                        + (h == preferred ? 1 : 0);
                if (m > matched || (m == matched && m > 0 && tie > bestScore))
                {
                    matched = m;
                    bestScore = tie;
                    bestRow = h;
                    modLabels = labels;
                }
            }
            if (modMerges != null && bestRow > 0)
            {
                int candTop = Math.Max(1, bestRow - levels + 1);
                int extended = bestRow;
                while (extended < modRows && extended - candTop < 8 && HeaderMergeExtendsPast(mod, candTop, extended, modCols, modMerges))
                    extended++;
                if (extended != bestRow)
                {
                    bestRow = extended;
                    modLabels = BuildLabels(mod, candTop, bestRow, modCols, modMerges);
                    matched = CountLabelMatches(modLabels, modCols, baseLabels);
                }
            }
            if (matched < 2 && levels > 1)
            {
                int detTop;
                int detH = DetectHeaderRow(mod, modRows, modCols, out detTop, modMerges);
                if (detH > 0)
                {
                    string[] detLabels = BuildLabels(mod, detTop, detH, modCols, modMerges);
                    int detMatched = CountLabelMatches(detLabels, modCols, baseLabels);
                    if (detMatched > matched)
                    {
                        matched = detMatched;
                        bestRow = detH;
                        modLabels = detLabels;
                    }
                }
            }
            return bestRow;
        }

        private static int CountLabelMatches(string[] labels, int cols, Dictionary<string, int> baseLabels)
        {
            int m = 0;
            for (int c = 1; c <= cols; c++)
            {
                if (labels[c].Length > 0 && baseLabels.ContainsKey(labels[c])) m++;
            }
            return m;
        }

        private static bool RowHasText(object[,] a, int r, int cols)
        {
            for (int c = 1; c <= cols; c++) if (T(a, r, c).Length > 0) return true;
            return false;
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
