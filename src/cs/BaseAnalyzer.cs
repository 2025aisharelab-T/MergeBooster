using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace ExcelDiffAggregator
{
    // One column of a base sheet as the dashboard shows it
    public class ColumnProfile
    {
        public int Col;
        public string Label = "";
        public int Filled;          // 데이터 행 중 값이 있는 칸
        public int Empty;           // 데이터 행 중 빈 칸 (수식 칸 제외)
        public int Formula;         // 데이터 행 중 수식 칸
        public bool IsKey;          // 현재 기준열
        public bool IsDetectedKey;  // 자동 인식이 고른 기준열
        public bool IsSerial;       // 순번 열 (항상 보호)

        public string Letter { get { return ChangeItem.ColumnLetter(Col); } }

        public int Total { get { return Filled + Empty + Formula; } }

        public double FillRate { get { return Total > 0 ? (double)(Filled + Formula) / Total : 0; } }

        // 빈 칸을 채울 수 있는 열인지 (기준열·순번 열은 취합해도 바꾸지 않음)
        public bool Fillable { get { return !IsKey && !IsSerial; } }
    }

    // Everything the dashboard needs about one base sheet, computed from its values alone
    public class SheetProfile
    {
        public string Name = "";
        public object[,] Values;        // 원본 값 (1부터)
        public bool[,] Formula;         // 수식 칸 표시 (null 가능)
        public HeaderMergeMap Merges;   // 상단 병합 영역 (null 가능)
        public int Rows;                // 사용 범위 행 수
        public int Cols;                // 사용 범위 열 수
        public int LastDataRow;         // 값이 있는 마지막 행

        public SheetSetting Setting = new SheetSetting();   // 이 프로필을 만든 설정
        public int HeaderTop;
        public int HeaderRow;           // 0 = 머리글 없음
        public bool HeaderAuto;         // 머리글 행을 자동으로 찾음
        public string[] Labels = new string[0];

        public int[] DetectedKeyCols;   // 자동 인식 결과 (null = 기준열 없음)
        public bool DetectedFillDown;
        public bool DetectedFromTyped;  // 메인 화면 '키 열' 입력값으로 정해짐
        public int[] KeyCols;           // 실제로 쓰일 기준열 (null = 같은 위치)
        public bool KeyFillDown;

        public HashSet<int> SerialCols = new HashSet<int>();
        public int SampleRowCount;
        public int FormulaCount;        // 시트 전체 수식 칸
        public int DataRows;            // 머리글 아래 값이 있는 행
        public int EmptyCells;          // 채울 수 있는 빈 칸 (기준열·순번 열·수식 칸 제외)
        public int FillableCells;       // 채울 수 있는 열의 전체 칸
        public int UniqueKeys;
        public int DuplicateKeyRows;    // 위에 같은 기준값이 이미 있는 행
        public int BlankKeyRows;        // 값은 있는데 기준값이 비어 있는 행
        public string DuplicateExample = "";
        public List<ColumnProfile> Columns = new List<ColumnProfile>();

        public bool KeyMode { get { return KeyCols != null && KeyCols.Length > 0; } }

        // 기준열 때문에 일부 행이 매칭되지 않을 수 있음
        public bool NeedsKeyReview
        {
            // A key cannot be told apart on fewer than two rows, so tiny sheets are not flagged for a missing key
            get { return !KeyMode ? (DataRows >= 2 && Setting.KeyMode != SheetKeyMode.Position) : (DuplicateKeyRows > 0 || BlankKeyRows > 0); }
        }

        public string Label(int c)
        {
            return (c >= 0 && c < Labels.Length && Labels[c] != null) ? Labels[c] : "";
        }

        public string ColumnName(int c)
        {
            string l = Label(c);
            return l.Length > 0 ? ChangeItem.ColumnLetter(c) + "(" + l + ")" : ChangeItem.ColumnLetter(c);
        }

        public string KeyText()
        {
            if (!KeyMode) return "없음 (같은 위치)";
            List<string> names = new List<string>();
            foreach (int c in KeyCols) names.Add(ColumnName(c));
            return string.Join(" + ", names.ToArray());
        }

        public string HeaderText()
        {
            if (HeaderRow <= 0) return "머리글 없음";
            return HeaderTop > 0 && HeaderTop < HeaderRow
                ? string.Format("머리글 {0}~{1}행", HeaderTop, HeaderRow)
                : string.Format("머리글 {0}행", HeaderRow);
        }

        public string ModeText()
        {
            switch (Setting.KeyMode)
            {
                case SheetKeyMode.Columns: return "직접";
                case SheetKeyMode.Position: return "위치";
            }
            return DetectedFromTyped ? "입력" : "자동";
        }
    }

    // Reads every sheet of the base workbook once (hidden Excel, read-only) and profiles it for the dashboard.
    // Profile() reruns on the values in memory whenever the user changes a sheet's header row or key columns.
    public static class BaseAnalyzer
    {
        public delegate void AnalyzeProgress(int percent, string status);

        public static List<SheetProfile> Analyze(string basePath, MergeOptions opt, AnalyzeProgress progress)
        {
            List<SheetProfile> result = new List<SheetProfile>();
            Exception threadEx = null;
            System.Threading.Thread sta = new System.Threading.Thread(() =>
            {
                try { AnalyzeInternal(basePath, opt, progress, result); }
                catch (Exception ex) { threadEx = ex; }
            });
            sta.SetApartmentState(System.Threading.ApartmentState.STA);
            sta.Start();
            sta.Join();
            if (threadEx != null)
            {
                DebugLog.Error("기준파일 분석 실패", threadEx);
                throw threadEx;
            }
            return result;
        }

        private static void AnalyzeInternal(string basePath, MergeOptions opt, AnalyzeProgress progress, List<SheetProfile> result)
        {
            string full = System.IO.Path.GetFullPath(basePath);
            if (!System.IO.File.Exists(full)) throw new System.IO.FileNotFoundException("원본 파일이 존재하지 않습니다: " + full);

            Report(progress, 2, "Excel 준비 중…");
            bool filterOn = ComMessageFilter.Register();
            ExcelSession session = null;
            dynamic wb = null;
            try
            {
                session = ExcelSession.Start();
                Report(progress, 10, "기준파일 여는 중…");
                wb = ExcelDiffEngine.OpenWorkbook(session.App, full, true);

                dynamic sheets = wb.Worksheets;
                int count = Convert.ToInt32(sheets.Count);
                for (int i = 1; i <= count; i++)
                {
                    dynamic ws = sheets[i];
                    try
                    {
                        string name = (string)ws.Name;
                        Report(progress, 10 + (int)(80.0 * (i - 1) / Math.Max(1, count)), string.Format("시트 읽는 중 ({0}/{1}) {2}", i, count, name));
                        int rMax, cMax;
                        ExcelDiffEngine.GetSheetBounds(ws, out rMax, out cMax);
                        object[,] values = ExcelDiffEngine.GetRangeValueArray(ws, rMax, cMax);
                        int formulaCount;
                        bool[,] mask = ExcelDiffEngine.GetFormulaMask(ws, rMax, cMax, out formulaCount);
                        HeaderMergeMap merges = ExcelDiffEngine.GetHeaderMergeMap(ws, rMax, cMax);
                        SheetSetting set = null;
                        if (opt != null && opt.SheetSettings != null) opt.SheetSettings.TryGetValue(name, out set);
                        result.Add(Profile(name, values, mask, rMax, cMax, set, opt, merges));
                    }
                    finally
                    {
                        try { Marshal.ReleaseComObject((object)ws); } catch { }
                    }
                }
                try { Marshal.ReleaseComObject((object)sheets); } catch { }
                Report(progress, 95, "분석 정리 중…");
            }
            finally
            {
                ExcelDiffEngine.CloseWorkbook(ref wb);
                if (session != null) session.Shutdown();
                if (filterOn) ComMessageFilter.Revoke();
            }
            Report(progress, 100, "기준파일 분석 완료");
        }

        private static void Report(AnalyzeProgress progress, int percent, string status)
        {
            if (progress != null) progress(Math.Max(0, Math.Min(100, percent)), status);
        }

        // Same decisions as ExcelDiffEngine.ResolveLayout (header row, key columns, serial columns, sample rows),
        // plus the counts the dashboard shows. rows/cols = used range; values may be a little larger.
        public static SheetProfile Profile(string name, object[,] values, bool[,] formula, int rows, int cols, SheetSetting setting, MergeOptions opt)
        {
            return Profile(name, values, formula, rows, cols, setting, opt, null);
        }

        public static SheetProfile Profile(string name, object[,] values, bool[,] formula, int rows, int cols, SheetSetting setting, MergeOptions opt, HeaderMergeMap merges)
        {
            if (opt == null) opt = new MergeOptions();
            SheetProfile p = new SheetProfile();
            p.Name = name ?? "";
            p.Values = values;
            p.Formula = formula;
            p.Merges = merges;
            p.Setting = setting != null ? setting.Clone() : new SheetSetting();
            if (values != null)
            {
                rows = Math.Min(rows, values.GetUpperBound(0));
                cols = Math.Min(cols, values.GetUpperBound(1));
            }
            p.Rows = Math.Max(0, rows);
            p.Cols = Math.Max(0, cols);

            // ---- header ----
            int top = 0, header;
            if (p.Setting.HeaderRow > 0)
            {
                int chosen = Math.Min(p.Setting.HeaderRow, Math.Max(1, p.Rows));
                LayoutDetector.ResolveManualHeaderSpan(values, chosen, p.Rows, p.Cols, merges, out top, out header);
            }
            else if (opt.HeaderRow > 0)
            {
                int chosen = Math.Min(opt.HeaderRow, Math.Max(1, p.Rows));
                LayoutDetector.ResolveManualHeaderSpan(values, chosen, p.Rows, p.Cols, merges, out top, out header);
            }
            else
            {
                header = LayoutDetector.DetectHeaderRow(values, p.Rows, p.Cols, out top, merges);
                p.HeaderAuto = true;
            }
            p.HeaderTop = top;
            p.HeaderRow = header;
            p.Labels = LayoutDetector.BuildLabels(values, top, header, p.Cols, merges);

            // ---- what "자동" would pick (typed global key first, like the merge does) ----
            if (opt.UseKeyMatching)
            {
                p.DetectedKeyCols = ExcelDiffEngine.ResolveKeyColumns(opt.KeyColumns, LayoutDetector.LabelMap(p.Labels));
                p.DetectedFromTyped = p.DetectedKeyCols != null;
                if (p.DetectedKeyCols != null) p.DetectedFillDown = false;
            }
            if (p.DetectedKeyCols == null)
            {
                bool fd;
                p.DetectedKeyCols = LayoutDetector.DetectKeyColumns(values, header, p.Rows, p.Cols, opt, out fd);
                p.DetectedFillDown = fd;
            }

            // ---- key actually used ----
            switch (p.Setting.KeyMode)
            {
                case SheetKeyMode.Position:
                    p.KeyCols = null;
                    break;
                case SheetKeyMode.Columns:
                    List<int> chosen = new List<int>();
                    if (p.Setting.KeyCols != null)
                        foreach (int c in p.Setting.KeyCols) if (c >= 1 && c <= p.Cols && !chosen.Contains(c)) chosen.Add(c);
                    chosen.Sort();
                    if (chosen.Count > 0)
                    {
                        p.KeyCols = chosen.ToArray();
                        p.KeyFillDown = LayoutDetector.ChooseFillDown(values, header, p.Rows, p.KeyCols, opt);
                    }
                    else
                    {
                        p.KeyCols = p.DetectedKeyCols;
                        p.KeyFillDown = p.DetectedFillDown;
                    }
                    break;
                default:
                    p.KeyCols = p.DetectedKeyCols;
                    p.KeyFillDown = p.DetectedFillDown;
                    break;
            }
            HashSet<int> keySet = new HashSet<int>();
            if (p.KeyCols != null) foreach (int c in p.KeyCols) keySet.Add(c);
            HashSet<int> detectedSet = new HashSet<int>();
            if (p.DetectedKeyCols != null) foreach (int c in p.DetectedKeyCols) detectedSet.Add(c);

            // ---- protected parts ----
            p.SerialCols = LayoutDetector.DetectSerialColumns(values, header, p.Rows, p.Cols, p.Labels);
            p.SerialCols.ExceptWith(keySet);
            HashSet<int> skip = new HashSet<int>(keySet);
            skip.UnionWith(p.SerialCols);
            p.SampleRowCount = LayoutDetector.DetectSampleRows(values, header, p.Rows, p.Cols, skip).Count;

            // ---- data rows and per-column counts ----
            p.LastDataRow = 0;
            for (int r = p.Rows; r >= 1 && p.LastDataRow == 0; r--)
                for (int c = 1; c <= p.Cols; c++)
                    if (Text(values, r, c).Length > 0) { p.LastDataRow = r; break; }

            List<int> dataRows = new List<int>();
            for (int r = header + 1; r <= p.LastDataRow; r++)
            {
                for (int c = 1; c <= p.Cols; c++)
                    if (Text(values, r, c).Length > 0) { dataRows.Add(r); break; }
            }
            p.DataRows = dataRows.Count;
            p.FormulaCount = 0;
            if (formula != null)
            {
                for (int r = 1; r <= Math.Min(p.Rows, formula.GetUpperBound(0)); r++)
                    for (int c = 1; c <= Math.Min(p.Cols, formula.GetUpperBound(1)); c++)
                        if (formula[r, c]) p.FormulaCount++;
            }

            // A gap row inside the table still has cells to fill, so count every row from the header to the last row
            int firstRow = header + 1, lastRow = p.LastDataRow;
            for (int c = 1; c <= p.Cols; c++)
            {
                ColumnProfile cp = new ColumnProfile { Col = c, Label = p.Label(c), IsKey = keySet.Contains(c), IsDetectedKey = detectedSet.Contains(c), IsSerial = p.SerialCols.Contains(c) };
                for (int r = firstRow; r <= lastRow; r++)
                {
                    if (IsFormula(formula, r, c)) cp.Formula++;
                    else if (Text(values, r, c).Length > 0) cp.Filled++;
                    else cp.Empty++;
                }
                // Columns with neither a label nor any value are just the used range's slack
                if (cp.Label.Length == 0 && cp.Filled == 0 && cp.Formula == 0) continue;
                p.Columns.Add(cp);
                if (cp.Fillable)
                {
                    p.EmptyCells += cp.Empty;
                    p.FillableCells += cp.Total;
                }
            }

            // ---- key quality ----
            if (p.KeyMode)
            {
                string[] keys = LayoutDetector.BuildKeys(values, header + 1, p.Rows, p.KeyCols, p.KeyFillDown, opt);
                HashSet<string> seen = new HashSet<string>(StringComparer.Ordinal);
                foreach (int r in dataRows)
                {
                    string k = r < keys.Length ? keys[r] : "";
                    if (k.Length == 0) { p.BlankKeyRows++; continue; }
                    if (!seen.Add(k))
                    {
                        p.DuplicateKeyRows++;
                        if (p.DuplicateExample.Length == 0) p.DuplicateExample = string.Format("{0}행 '{1}'", r, k.Replace("\u001F", " / "));
                    }
                }
                p.UniqueKeys = seen.Count;
            }
            return p;
        }

        private static string Text(object[,] a, int r, int c)
        {
            return SheetState.Text(SheetState.Get(a, r, c));
        }

        private static bool IsFormula(bool[,] f, int r, int c)
        {
            if (f == null) return false;
            if (r < 0 || r > f.GetUpperBound(0) || c < 0 || c > f.GetUpperBound(1)) return false;
            return f[r, c];
        }
    }
}
