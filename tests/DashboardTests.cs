using System;
using System.Collections.Generic;
using System.IO;

namespace ExcelDiffAggregator.Tests
{
    // Base-file dashboard: sheet profiling (header, key, empty cells, key quality) and per-sheet key settings in the merge
    static class DashboardTests
    {
        private static void Check(bool ok, string what)
        {
            if (ok) { BaseProtectionTests.Passes++; Console.WriteLine("  PASS  " + what); }
            else { BaseProtectionTests.Failures++; Console.WriteLine("  FAIL  " + what); }
        }

        private static object[,] Grid(params object[][] rows)
        {
            int cols = 0;
            foreach (object[] r in rows) cols = Math.Max(cols, r.Length);
            object[,] g = new object[rows.Length + 1, cols + 1];
            for (int r = 0; r < rows.Length; r++)
                for (int c = 0; c < rows[r].Length; c++)
                    g[r + 1, c + 1] = rows[r][c];
            return g;
        }

        private static object[] R(params object[] cells) { return cells; }

        private static int Rows(object[,] g) { return g.GetUpperBound(0); }
        private static int Cols(object[,] g) { return g.GetUpperBound(1); }

        private static string Letters(int[] k)
        {
            if (k == null) return "(없음)";
            List<string> s = new List<string>();
            foreach (int c in k) s.Add(ChangeItem.ColumnLetter(c));
            return string.Join("+", s.ToArray());
        }

        // Title row, header on row 2, 사번 unique, 성명 repeats, 부서/연락처 partly empty, one formula cell
        private static object[,] Staff()
        {
            return Grid(
                R("직원 명단", null, null, null),
                R("사번", "성명", "부서", "연락처"),
                R("1001", "김철수", "개발팀", null),
                R("1005", "이영희", null, "010-1111-2222"),
                R("1003", "김철수", null, null),
                R("1010", "박민수", "영업팀", 1234.0));
        }

        public static void RunOffline()
        {
            Console.WriteLine("\n===== 기준파일 대시보드 (시트 분석 · 시트별 기준열) =====");
            object[,] staff = Staff();
            bool[,] mask = new bool[Rows(staff) + 1, Cols(staff) + 1];
            mask[6, 4] = true;   // D6 = formula
            MergeOptions opt = new MergeOptions { IgnoreWhitespace = true };

            SheetProfile p = BaseAnalyzer.Profile("직원", staff, mask, Rows(staff), Cols(staff), null, opt);
            Check(p.HeaderRow == 2 && p.HeaderAuto, "제목 행 아래 머리글 2행 자동 인식 (실제 " + p.HeaderRow + ")");
            Check(Letters(p.KeyCols) == "A" && p.ModeText() == "자동", "자동 기준열 = A(사번) (실제 " + Letters(p.KeyCols) + ")");
            Check(p.DataRows == 4, "데이터 행 4 (실제 " + p.DataRows + ")");
            Check(p.FormulaCount == 1, "수식 칸 1 (실제 " + p.FormulaCount + ")");
            // 채울 빈 칸: B 0 + C 2 + D 2 (D6 is a formula, not empty); A is the key column so it is not counted
            Check(p.EmptyCells == 4, "채울 빈 칸 4 — 기준열·수식 칸 제외 (실제 " + p.EmptyCells + ")");
            ColumnProfile colC = p.Columns.Find(c => c.Col == 3);
            Check(colC != null && colC.Empty == 2 && colC.Filled == 2 && Math.Abs(colC.FillRate - 0.5) < 1e-9, "C열(부서) 빈 칸 2 · 채움률 50%");
            ColumnProfile colA = p.Columns.Find(c => c.Col == 1);
            Check(colA != null && colA.IsKey && !colA.Fillable, "A열은 기준열 표시 · 채울 칸에서 제외");
            Check(p.DuplicateKeyRows == 0 && p.BlankKeyRows == 0 && p.UniqueKeys == 4 && !p.NeedsKeyReview, "사번 기준값 4개 모두 다름 → 확인 불필요");

            // 직접 선택: 성명 (repeats) → duplicates are reported
            SheetSetting byName = new SheetSetting { KeyMode = SheetKeyMode.Columns, KeyCols = new int[] { 2 } };
            SheetProfile p2 = BaseAnalyzer.Profile("직원", staff, mask, Rows(staff), Cols(staff), byName, opt);
            Check(Letters(p2.KeyCols) == "B" && p2.DuplicateKeyRows == 1 && p2.NeedsKeyReview, "성명을 기준열로 고르면 중복 1행 경고");
            Check(p2.DuplicateExample.Contains("김철수"), "중복 예시에 '김철수' 표시 (실제 " + p2.DuplicateExample + ")");
            Check(p2.Columns.Find(c => c.Col == 1).Fillable, "기준열에서 빠진 A열은 다시 채울 칸으로 계산");

            // 조합: 성명+부서 → still 김철수 has a blank 부서 on one row, but the pair is unique
            SheetSetting combo = new SheetSetting { KeyMode = SheetKeyMode.Columns, KeyCols = new int[] { 3, 2 } };
            SheetProfile p3 = BaseAnalyzer.Profile("직원", staff, mask, Rows(staff), Cols(staff), combo, opt);
            Check(Letters(p3.KeyCols) == "B+C", "조합 기준열은 열 순서대로 정렬 (실제 " + Letters(p3.KeyCols) + ")");

            // 기준열 없음
            SheetProfile p4 = BaseAnalyzer.Profile("직원", staff, mask, Rows(staff), Cols(staff), new SheetSetting { KeyMode = SheetKeyMode.Position }, opt);
            Check(!p4.KeyMode && !p4.NeedsKeyReview && p4.ModeText() == "위치", "기준열 없음(같은 위치)은 경고 없이 위치 비교");

            // 머리글 행 직접 지정
            SheetProfile p5 = BaseAnalyzer.Profile("직원", staff, mask, Rows(staff), Cols(staff), new SheetSetting { HeaderRow = 1 }, opt);
            Check(p5.HeaderRow == 1 && !p5.HeaderAuto && p5.Label(1) == "직원 명단", "머리글 1행 직접 지정 반영");

            // 메인 화면 '키 열' 입력값이 있으면 자동 = 그 열
            MergeOptions typed = new MergeOptions { KeyColumns = "성명" };
            SheetProfile p6 = BaseAnalyzer.Profile("직원", staff, mask, Rows(staff), Cols(staff), null, typed);
            Check(Letters(p6.KeyCols) == "B" && p6.DetectedFromTyped && p6.ModeText() == "입력", "키 열 입력값(성명)이 자동 선택보다 우선");

            // SheetSetting.IsDefault / Describe
            Check(new SheetSetting().IsDefault && new SheetSetting { KeyMode = SheetKeyMode.Columns }.IsDefault, "기본 설정과 열 없는 직접 선택은 기본값으로 봄");
            Check(new SheetSetting { KeyMode = SheetKeyMode.Columns, KeyCols = new int[] { 1, 3 }, HeaderRow = 2 }.Describe() == "A+C (머리글 2행)", "설정 설명 'A+C (머리글 2행)'");

            RunEngine();
        }

        // The merge must use the per-sheet setting for that sheet only
        private static void RunEngine()
        {
            // Base: 사번 unique (auto key), 부서 empty. Modified file has its rows in a different order.
            object[,] baseArr = Grid(
                R("사번", "성명", "부서"),
                R("1001", "김철수", null),
                R("1002", "이영희", null),
                R("1003", "박민수", null));
            object[,] mod = Grid(
                R("사번", "성명", "부서"),
                R("1003", "박민수", "영업팀"),
                R("1001", "김철수", "개발팀"),
                R("1002", "이영희", "인사팀"));
            List<KeyValuePair<string, object[,]>> mods = new List<KeyValuePair<string, object[,]>>();
            mods.Add(new KeyValuePair<string, object[,]>("제출.xlsx", mod));
            string layout;

            MergeOptions auto = new MergeOptions();
            List<ChangeItem> a = ExcelDiffEngine.PlanFromValues("시트", baseArr, null, mods, auto, null, out layout);
            Check(Value(a, 2, 3) == "개발팀" && Value(a, 4, 3) == "영업팀", "자동: 사번으로 행을 찾아 부서 채움");

            MergeOptions pos = new MergeOptions();
            pos.SheetSettings["시트"] = new SheetSetting { KeyMode = SheetKeyMode.Position };
            List<ChangeItem> b = ExcelDiffEngine.PlanFromValues("시트", baseArr, null, mods, pos, null, out layout);
            Check(layout.Contains("기준열 없음") && layout.Contains("대시보드 지정"), "시트별 '기준열 없음' 지정이 인식 결과에 표시 (" + layout + ")");
            int planned = 0;
            foreach (ChangeItem it in b) if (it.Status == ChangeStatus.Planned) planned++;
            Check(planned == 0, "같은 위치 비교: 순서가 바뀐 행은 기준 글자 불일치로 채우지 않음 (반영 예정 " + planned + ")");

            MergeOptions byName = new MergeOptions();
            byName.SheetSettings["시트"] = new SheetSetting { KeyMode = SheetKeyMode.Columns, KeyCols = new int[] { 2 } };
            List<ChangeItem> c = ExcelDiffEngine.PlanFromValues("시트", baseArr, null, mods, byName, null, out layout);
            Check(layout.Contains("B(성명)") && Value(c, 3, 3) == "인사팀", "시트별 기준열 B(성명) 지정 → 성명으로 행 찾음 (" + layout + ")");
            bool keyWritten = false;
            foreach (ChangeItem it in c) if (it.Col == 2 && it.Status == ChangeStatus.Planned) keyWritten = true;
            Check(!keyWritten, "지정한 기준열(B)은 바꾸지 않음");

            MergeOptions other = new MergeOptions();
            other.SheetSettings["다른시트"] = new SheetSetting { KeyMode = SheetKeyMode.Position };
            List<ChangeItem> d = ExcelDiffEngine.PlanFromValues("시트", baseArr, null, mods, other, null, out layout);
            Check(Value(d, 2, 3) == "개발팀" && !layout.Contains("대시보드 지정"), "다른 시트의 지정은 이 시트에 영향 없음");

            // A key column outside the sheet: the sheet is skipped instead of guessing
            MergeOptions bad = new MergeOptions();
            bad.SheetSettings["시트"] = new SheetSetting { KeyMode = SheetKeyMode.Columns, KeyCols = new int[] { 9 } };
            List<ChangeItem> e = ExcelDiffEngine.PlanFromValues("시트", baseArr, null, mods, bad, null, out layout);
            Check(layout.Contains("건너뜀"), "시트 밖 기준열 지정 → 시트 건너뜀 (" + layout + ")");

            // Update mode with a per-sheet key still protects the key column and fills/replaces the rest
            MergeOptions upd = new MergeOptions { OverwriteValues = true };
            upd.SheetSettings["시트"] = new SheetSetting { KeyMode = SheetKeyMode.Columns, KeyCols = new int[] { 1 } };
            object[,] filledBase = Grid(R("사번", "성명", "부서"), R("1001", "김철수", "총무팀"));
            object[,] mod2 = Grid(R("사번", "성명", "부서"), R("1001", "김철수", "개발팀"));
            List<KeyValuePair<string, object[,]>> mods2 = new List<KeyValuePair<string, object[,]>>();
            mods2.Add(new KeyValuePair<string, object[,]>("제출.xlsx", mod2));
            List<ChangeItem> f = ExcelDiffEngine.PlanFromValues("시트", filledBase, null, mods2, upd, null, out layout);
            Check(Value(f, 2, 3) == "개발팀", "변경값도 업데이트: 값이 있던 부서 칸도 바꿈");
            MergeOptions fill = new MergeOptions { OverwriteValues = false };
            fill.SheetSettings = upd.SheetSettings;
            List<ChangeItem> g = ExcelDiffEngine.PlanFromValues("시트", filledBase, null, mods2, fill, null, out layout);
            Check(Value(g, 2, 3) == null, "빈 칸만 채우기: 값이 있던 부서 칸은 그대로");
        }

        private static string Value(List<ChangeItem> items, int row, int col)
        {
            string v = null;
            foreach (ChangeItem it in items)
                if (it.Row == row && it.Col == col && it.Status == ChangeStatus.Planned) v = it.NewText;
            return v;
        }

        public static void RenderUi(string outDir)
        {
            Directory.CreateDirectory(outDir);
            MergeOptions opt = new MergeOptions { IgnoreWhitespace = true };
            List<SheetProfile> profiles = new List<SheetProfile>();
            object[,] staff = Staff();
            bool[,] mask = new bool[Rows(staff) + 1, Cols(staff) + 1];
            mask[6, 4] = true;
            profiles.Add(BaseAnalyzer.Profile("직원", staff, mask, Rows(staff), Cols(staff), null, opt));

            // Population-style sheet: region names repeat per 시도 (merged), so the key is a combination
            List<object[]> rows = new List<object[]>();
            rows.Add(R("시도", "시군구", "총인구", "남", "여", "세대수", "비고"));
            string[] sido = { "서울특별시", "부산광역시", "대구광역시" };
            string[] gu = { "중구", "동구", "서구", "남구", "북구" };
            foreach (string s in sido)
            {
                for (int i = 0; i < gu.Length; i++)
                {
                    bool blank = (i + s.Length) % 3 == 0;
                    rows.Add(R(i == 0 ? s : null, gu[i], 10000.0 + i * 37, blank ? null : (object)(5000.0 + i), blank ? null : (object)(5000.0 + i * 2), i % 2 == 0 ? null : (object)(4000.0 + i), null));
                }
            }
            object[,] pop = Grid(rows.ToArray());
            profiles.Add(BaseAnalyzer.Profile("인구현황", pop, null, Rows(pop), Cols(pop), null, opt));
            profiles.Add(BaseAnalyzer.Profile("성명기준", staff, mask, Rows(staff), Cols(staff),
                new SheetSetting { KeyMode = SheetKeyMode.Columns, KeyCols = new int[] { 2 } }, opt));
            object[,] empty = Grid(R("메모"));
            profiles.Add(BaseAnalyzer.Profile("안내", empty, null, 1, 1, null, opt));

            using (BaseDashboardDialog dlg = new BaseDashboardDialog(@"D:\work\연령별인구현황.xlsx", profiles, opt, false))
            {
                MergeFeatureTests.Capture(dlg, Path.Combine(outDir, "ui_base_dashboard.png"));
            }
            using (BaseDashboardDialog dlg = new BaseDashboardDialog(@"D:\work\연령별인구현황.xlsx", profiles, opt, true))
            {
                dlg.Shown += (s, e) => dlg.ShowForTest(1, 1);
                MergeFeatureTests.Capture(dlg, Path.Combine(outDir, "ui_base_dashboard_data.png"));
            }
        }
    }
}
