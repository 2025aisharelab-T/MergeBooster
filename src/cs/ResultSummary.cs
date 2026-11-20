using System;
using System.Collections.Generic;

namespace ExcelDiffAggregator
{
    // Numbers for the result dashboard (window and report sheet), computed once from a merge result
    public class ResultSummary
    {
        public class FileStat
        {
            public string Name = "";
            public int Filled;          // 원본에 반영된 칸
            public int Protected;       // 원본 보호 + 수식 보호
            public int Conflict;        // 충돌로 기존 값 유지 + 나중 파일 값으로 대체
            public int SkippedRows;     // 원본에 없는 행 + 기준 불일치 행
            public int Total { get { return Filled + Protected + Conflict + SkippedRows; } }
        }

        public class SheetStat
        {
            public string Name = "";
            public string Layout = "";
            public int Filled;
        }

        public string BasePath = "";
        public DateTime FinishedAt = DateTime.Now;
        public TimeSpan Elapsed;
        public bool FillEmptyOnly;

        public int Filled;
        public int BaseProtected;
        public int FormulaProtected;
        public int ConflictKept;
        public int Superseded;
        public int Excluded;
        public int NotInBase;
        public int Misaligned;
        public int MissingInMod;
        public int Failed;
        public int RuleSame;
        public int ExcludedColumns;
        public string ReportPath;
        public string BackupPath;

        public List<FileStat> Files = new List<FileStat>();
        public List<SheetStat> Sheets = new List<SheetStat>();

        public int Protected { get { return BaseProtected + FormulaProtected; } }
        public int SkippedRows { get { return NotInBase + Misaligned; } }

        // Something the user should look at: rows that were not filled, conflicts, write failures
        public bool NeedsReview { get { return Misaligned > 0 || NotInBase > 0 || ConflictKept > 0 || Failed > 0; } }

        public string Headline
        {
            get
            {
                if (Failed > 0) return string.Format("{0}칸은 반영하지 못했습니다. 보고서에서 원인을 확인해 주세요.", Failed);
                if (Filled == 0) return "채울 빈 칸이 없어 원본을 바꾸지 않았습니다.";
                string protect = FillEmptyOnly ? "원본 칸은 그대로 두고 " : "";
                return string.Format("{0}빈 칸 {1:N0}개를 채웠습니다.", protect, Filled);
            }
        }

        public List<string> ReviewNotes()
        {
            List<string> notes = new List<string>();
            if (Misaligned > 0) notes.Add(string.Format("기준 글자가 원본과 달라 채우지 않은 행 {0}개", Misaligned));
            if (NotInBase > 0) notes.Add(string.Format("원본에 없어 추가하지 않은 행 {0}개", NotInBase));
            if (ConflictKept > 0) notes.Add(string.Format("여러 파일이 같은 칸에 다른 값을 보내 기존 값을 유지한 칸 {0}개", ConflictKept));
            if (Failed > 0) notes.Add(string.Format("반영 실패 {0}칸", Failed));
            return notes;
        }

        public static ResultSummary From(MergeResult result, MergeOptions opt)
        {
            ResultSummary s = new ResultSummary();
            s.BasePath = opt != null && opt.BasePath != null ? opt.BasePath : "";
            s.FillEmptyOnly = opt != null && opt.FillEmptyOnly;
            s.Elapsed = result.Elapsed;
            s.RuleSame = result.RuleSameCells;
            s.ExcludedColumns = result.ExcludedColumnCells;
            s.ReportPath = result.ReportPath;
            s.BackupPath = result.BackupPath;

            // Files in the order they were merged, also those that changed nothing
            Dictionary<string, FileStat> files = new Dictionary<string, FileStat>(StringComparer.OrdinalIgnoreCase);
            if (opt != null && opt.ModPaths != null)
            {
                foreach (string p in opt.ModPaths)
                {
                    string name = System.IO.Path.GetFileName(p);
                    if (!files.ContainsKey(name)) { FileStat f = new FileStat { Name = name }; files[name] = f; s.Files.Add(f); }
                }
            }

            Dictionary<string, SheetStat> sheets = new Dictionary<string, SheetStat>(StringComparer.OrdinalIgnoreCase);
            foreach (string layout in result.Layouts)
            {
                // "[시트] 설명" (sheet names cannot contain brackets)
                int close = layout.IndexOf("] ", StringComparison.Ordinal);
                string name = layout.StartsWith("[") && close > 0 ? layout.Substring(1, close - 1) : layout;
                string text = close > 0 ? layout.Substring(close + 2) : "";
                if (sheets.ContainsKey(name)) continue;
                SheetStat st = new SheetStat { Name = name, Layout = text };
                sheets[name] = st;
                s.Sheets.Add(st);
            }

            foreach (ChangeItem it in result.Items)
            {
                FileStat f;
                if (!files.TryGetValue(it.FileName ?? "", out f))
                {
                    f = new FileStat { Name = it.FileName ?? "" };
                    files[f.Name] = f;
                    s.Files.Add(f);
                }
                switch (it.Status)
                {
                    case ChangeStatus.Applied:
                        s.Filled++; f.Filled++;
                        SheetStat st;
                        if (sheets.TryGetValue(it.SheetName ?? "", out st)) st.Filled++;
                        break;
                    case ChangeStatus.BaseProtected: s.BaseProtected++; f.Protected++; break;
                    case ChangeStatus.FormulaProtected: s.FormulaProtected++; f.Protected++; break;
                    case ChangeStatus.ConflictKept: s.ConflictKept++; f.Conflict++; break;
                    case ChangeStatus.Superseded: s.Superseded++; f.Conflict++; break;
                    case ChangeStatus.Excluded: s.Excluded++; break;
                    case ChangeStatus.NotInBase: s.NotInBase++; f.SkippedRows++; break;
                    case ChangeStatus.Misaligned: s.Misaligned++; f.SkippedRows++; break;
                    case ChangeStatus.MissingInMod: s.MissingInMod++; break;
                    case ChangeStatus.Failed: s.Failed++; break;
                }
            }
            return s;
        }

        public static string FormatElapsed(TimeSpan t)
        {
            if (t.TotalSeconds < 1) return "1초 미만";
            if (t.TotalMinutes < 1) return string.Format("{0:0.#}초", t.TotalSeconds);
            return string.Format("{0}분 {1}초", (int)t.TotalMinutes, t.Seconds);
        }
    }
}
