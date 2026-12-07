using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;

namespace ExcelDiffAggregator.Tests
{
    // Base protection (never change a filled base cell, the header or the key columns; only fill empty cells)
    // and form auto-detection (header row, key columns) on layouts that keep changing.
    static class BaseProtectionTests
    {
        public static int Failures;
        public static int Passes;

        private static void Check(bool ok, string what)
        {
            if (ok) { Passes++; Console.WriteLine("  PASS  " + what); }
            else { Failures++; Console.WriteLine("  FAIL  " + what); }
        }

        // Checks that need a sample file nobody has checked in: printed, not counted as pass or fail
        private static void Skip(string what)
        {
            Console.WriteLine("  SKIP  " + what);
        }

        // Modified file C (same values as B, regions in another order). Optional: not in the repository.
        private const string SampleC = "연령별인구현황_C 원본변경.xlsx";

        // 1-based grid like Excel's Value2 array; null = empty cell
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

        private static int[] Keys(object[,] g, int header)
        {
            bool fd;
            return LayoutDetector.DetectKeyColumns(g, header, g.GetUpperBound(0), g.GetUpperBound(1), new MergeOptions(), out fd);
        }

        private static string Cols(int[] k)
        {
            if (k == null) return "(없음)";
            List<string> s = new List<string>();
            foreach (int c in k) s.Add(ChangeItem.ColumnLetter(c));
            return string.Join("+", s.ToArray());
        }

        // =====================================================================
        public static void RunLayoutUnit()
        {
            Console.WriteLine("\n===== 양식 자동 인식 (값만으로 판별) =====");
            int top;

            object[,] pop = Grid(
                R("행정구역", "2026년01월_계_총인구수", null, "2026년01월_계_0~9세"),
                R("전국  (0000000000)"),
                R("서울특별시  (1100000000)"),
                R("부산광역시  (2600000000)"));
            int h = LayoutDetector.DetectHeaderRow(pop, 4, 4, out top);
            Check(h == 1 && top == 1, "인구현황형: 머리글 1행 (실제 " + top + "~" + h + ")");
            Check(Cols(Keys(pop, h)) == "A", "인구현황형: 기준열 A (실제 " + Cols(Keys(pop, h)) + ")");

            object[,] titled = Grid(
                R("직원 명단 (2026)"),
                R("사번", "성명", "부서"),
                R(1001, "홍길동", null),
                R(1002, "김철수", null),
                R(1003, "이영희", null));
            h = LayoutDetector.DetectHeaderRow(titled, 5, 3, out top);
            Check(h == 2 && top == 2, "제목 행이 있는 표: 제목은 건너뛰고 머리글 2행 (실제 " + top + "~" + h + ")");
            Check(Cols(Keys(titled, h)) == "B", "제목 행이 있는 표: 순번처럼 이어지는 사번 대신 글자 열 B(성명) (실제 " + Cols(Keys(titled, h)) + ")");

            object[,] multi = Grid(
                R("지역", "2026년01월", null, null, "2026년02월", null, null),
                R(null, "계", "남", "여", "계", "남", "여"),
                R("서울"),
                R("부산"));
            h = LayoutDetector.DetectHeaderRow(multi, 4, 7, out top);
            string[] labels = LayoutDetector.BuildLabels(multi, top, h, 7);
            Check(top == 1 && h == 2, "다단 머리글: 1~2행을 머리글로 묶음 (실제 " + top + "~" + h + ")");
            Check(labels[2] == "2026년01월 > 계" && labels[6] == "2026년02월 > 남" && labels[1] == "지역",
                "다단 머리글: 병합된 윗단을 이어 붙인 열 이름 (B='" + labels[2] + "', F='" + labels[6] + "')");
            Check(Cols(Keys(multi, h)) == "A", "다단 머리글: 기준열 A (실제 " + Cols(Keys(multi, h)) + ")");

            object[,] merged = Grid(
                R("시도", "시군구", "인구"),
                R("서울", "종로구"),
                R(null, "중구"),
                R("부산", "중구"),
                R(null, "서구"));
            bool fd;
            int[] mk = LayoutDetector.DetectKeyColumns(merged, 1, 5, 3, new MergeOptions(), out fd);
            Check(Cols(mk) == "A+B" && fd, "세로 병합 시도 + 시군구: 두 열 조합, 병합 칸은 위 값 이어받음 (실제 " + Cols(mk) + ", 이어받기=" + fd + ")");
            string[] keys = LayoutDetector.BuildKeys(merged, 2, 5, mk, fd, new MergeOptions());
            Check(keys[3] == "서울\u001F중구" && keys[4] == "부산\u001F중구", "세로 병합: 3행 키는 서울/중구, 4행은 부산/중구로 구분");

            object[,] dup = Grid(R("항목", "값"), R("가"), R("가"), R("나"));
            Check(Keys(dup, 1) == null, "값이 겹치는 열뿐인 표: 기준열 없음 → 위치 맞춤 (실제 " + Cols(Keys(dup, 1)) + ")");

            object[,] seqOnly = Grid(R("순번", "금액"), R(1), R(2), R(3));
            Check(Keys(seqOnly, 1) == null, "순번(1,2,3) 열은 기준열로 쓰지 않음 (실제 " + Cols(Keys(seqOnly, 1)) + ")");

            object[,] modShifted = Grid(
                R("제출본 - 3팀"),
                R(null, null),
                R("사번", "성명", "부서"),
                R(1002, "김철수", "AI팀"));
            Dictionary<string, int> baseLabels = LayoutDetector.LabelMap(LayoutDetector.BuildLabels(titled, 2, 2, 3));
            string[] modLabels;
            int matched;
            int mh = LayoutDetector.FindModHeaderRow(modShifted, 4, 3, 1, baseLabels, 2, out modLabels, out matched);
            Check(mh == 3 && matched == 3, "수정본에 제목 행이 더 있어도 머리글 3행을 찾음 (실제 " + mh + "행, 일치 " + matched + "개)");

            // 세로 병합된 머리글 (4~6행이 하나의 머리글 블록인 경우: 5~6행은 값이 비어 있음)
            object[,] vertHeader = Grid(
                R(),
                R(),
                R(),
                R("순번", "입주기관명", "업무명(시스템명)", "IRM", "광주센터 담당자", "연락처"),
                R(),
                R(),
                R(1, "지식재산처", "특허넷", "홍길동", "김담당", "062-000-0001"),
                R(2, "기상청", "기상시스템", "이몽룡", "박담당", "062-000-0002"));
            HeaderMergeMap vertMerges = new HeaderMergeMap(8, 6);
            for (int c = 1; c <= 6; c++) vertMerges.AddMerge(4, c, 6, c);
            h = LayoutDetector.DetectHeaderRow(vertHeader, 8, 6, out top, vertMerges);
            string[] vLabels = LayoutDetector.BuildLabels(vertHeader, top, h, 6, vertMerges);
            Check(top == 4 && h == 6, "세로 병합 머리글: 4~6행 전체를 머리글로 인식 (실제 " + top + "~" + h + ")");
            Check(vLabels[2] == "입주기관명" && vLabels[6] == "연락처", "세로 병합 머리글: 열 이름 유지 (B='" + vLabels[2] + "', F='" + vLabels[6] + "')");
            SheetProfile vp = BaseAnalyzer.Profile("Sheet1", vertHeader, null, 8, 6, null, new MergeOptions(), vertMerges);
            Check(vp.HeaderTop == 4 && vp.HeaderRow == 6 && vp.DataRows == 2 && vp.BlankKeyRows == 0,
                "세로 병합 프로파일: 5~6행을 빈 데이터 행으로 오인하지 않음 (데이터 " + vp.DataRows + "행, 빈키 " + vp.BlankKeyRows + ")");

            // 직접 지정 시 4행 또는 6행을 지정해도 병합된 4~6행 전체 범위를 유지
            int manTop, manBot;
            LayoutDetector.ResolveManualHeaderSpan(vertHeader, 6, 8, 6, vertMerges, out manTop, out manBot);
            Check(manTop == 4 && manBot == 6, "세로 병합 직접 지정(6행): 4~6행으로 확장 (실제 " + manTop + "~" + manBot + ")");

            // 앞열은 세로 병합(4~5행), 뒷열은 가로 병합+하위열(4행>5행)인 혼합 다단 머리글
            object[,] mixedHeader = Grid(
                R("순번", "기관명", "업무명", "담당", "연락처", null),
                R(null, null, null, null, "전화", "이메일"),
                R(1, "기상청", "예보", "홍길동", "062-1111", "a@b.kr"),
                R(2, "지식재산처", "특허", "김철수", "062-2222", "c@d.kr"));
            h = LayoutDetector.DetectHeaderRow(mixedHeader, 4, 6, out top);
            string[] mixLabels = LayoutDetector.BuildLabels(mixedHeader, top, h, 6);
            Check(top == 1 && h == 2 && mixLabels[5] == "연락처 > 전화" && mixLabels[6] == "연락처 > 이메일",
                "혼합 병합 다단 머리글: 앞열 세로병합+뒷열 분할도 1~2행으로 인식 (실제 " + top + "~" + h + ", E='" + mixLabels[5] + "')");

            // 수정본에서 제목 행이 줄어 병합 머리글이 3~5행으로 당겨진 경우도 마지막 행(5행)으로 맞춤
            object[,] modVertShifted = Grid(
                R(),
                R(),
                R("순번", "입주기관명", "업무명(시스템명)", "IRM", "광주센터 담당자", "연락처"),
                R(),
                R(),
                R(1, "기상청", "기상시스템", "이몽룡", "박담당", "062-000-0002"));
            HeaderMergeMap modVertMerges = new HeaderMergeMap(6, 6);
            for (int c = 1; c <= 6; c++) modVertMerges.AddMerge(3, c, 5, c);
            Dictionary<string, int> vBaseMap = LayoutDetector.LabelMap(vLabels);
            int vmh = LayoutDetector.FindModHeaderRow(modVertShifted, 6, 6, 3, vBaseMap, 6, out modLabels, out matched, modVertMerges);
            Check(vmh == 5 && matched == 6, "세로 병합 수정본 이동: 3~5행 병합 머리글의 끝(5행)을 찾음 (실제 " + vmh + "행, 일치 " + matched + "개)");
        }

        // ---------- workbook helpers ----------

        private static object[,] ReadAll(Type excelType, string path, string sheetName, out int rows, out int cols)
        {
            dynamic excel = Activator.CreateInstance(excelType);
            try
            {
                excel.Visible = false;
                excel.DisplayAlerts = false;
                dynamic wb = excel.Workbooks.Open(path, 0, true);
                dynamic ws = sheetName == null ? wb.Worksheets[1] : wb.Worksheets[sheetName];
                dynamic used = ws.UsedRange;
                rows = (int)used.Row + (int)used.Rows.Count - 1;
                cols = (int)used.Column + (int)used.Columns.Count - 1;
                object v = ws.Range[ws.Cells[1, 1], ws.Cells[rows, cols]].Value2;
                wb.Close(false);
                Marshal.ReleaseComObject((object)wb);
                object[,] arr = v as object[,];
                if (arr == null) { arr = new object[2, 2]; arr[1, 1] = v; }
                return arr;
            }
            finally
            {
                try { excel.Quit(); } catch { }
                try { Marshal.ReleaseComObject((object)excel); } catch { }
            }
        }

        private static string Cell(object[,] a, int r, int c)
        {
            return SheetState.Text(SheetState.Get(a, r, c));
        }

        // Every filled cell of the original must hold exactly the same text afterwards
        private static int ChangedOriginalCells(object[,] before, int bRows, int bCols, object[,] after, out string first)
        {
            int n = 0;
            first = null;
            for (int r = 1; r <= bRows; r++)
                for (int c = 1; c <= bCols; c++)
                {
                    string b = Cell(before, r, c);
                    if (b.Length == 0) continue;
                    string a = Cell(after, r, c);
                    if (a != b)
                    {
                        n++;
                        if (first == null) first = string.Format("{0}{1}: '{2}' → '{3}'", ChangeItem.ColumnLetter(c), r, b, a);
                    }
                }
            return n;
        }

        private static MergeOptions Defaults(string basePath, params string[] mods)
        {
            MergeOptions o = new MergeOptions();   // FillEmptyOnly + AutoLayout are the defaults
            o.BasePath = basePath;
            o.ModPaths = mods;
            o.ApplyHighlight = false;
            o.AddComment = false;
            o.AutoBackup = false;
            o.CreateReport = false;
            o.Preview = null;
            o.IgnoreWhitespace = true;
            o.CompareNumbers = true;
            return o;
        }

        private static MergeResult Run(MergeOptions o)
        {
            return ExcelDiffEngine.ProcessMerge(o, msg => Console.WriteLine("        [LOG] " + msg));
        }

        private static string FindSampleDir()
        {
            foreach (string start in new string[] { AppDomain.CurrentDomain.BaseDirectory, Environment.CurrentDirectory })
            {
                DirectoryInfo d = new DirectoryInfo(start);
                while (d != null)
                {
                    if (File.Exists(Path.Combine(d.FullName, Path.Combine("data", "연령별인구현황_원본.xlsx")))) return d.FullName;
                    d = d.Parent;
                }
            }
            return null;
        }

        // =====================================================================
        public static void RunProtect(Type excelType, string root)
        {
            string dir = Path.Combine(root, "protect");
            Directory.CreateDirectory(dir);

            Console.WriteLine("\n===== 원본 보호: 값 있는 칸·기준열 유지, 빈 칸만 채움, 행 추가 안 함 =====");
            string pBase = Path.Combine(dir, "staff_base.xlsx");
            string pMod = Path.Combine(dir, "staff_mod.xlsx");
            MergeFeatureTests.WriteBook(excelType, pBase, "직원", new object[,] {
                { "사번", "성명", "부서", "합계" },
                { 1001, "홍길동", "영업1팀", "=A2*0+1" },
                { 1002, "김철수", null, null },
                { 1003, "이영희", null, null }
            });
            // 행 순서가 바뀌고, 이미 있는 값(홍길동 부서)·기준열·머리글을 바꾸고, 원본에 없는 사람을 추가한 제출본
            MergeFeatureTests.WriteBook(excelType, pMod, "직원", new object[,] {
                { "사번", "성명", "부서", "합계" },
                { 1003, "이영희", "기획팀", 7 },
                { 1001, "홍길동", "영업2팀", 9 },
                { 1002, "김철수", "AI팀", null },
                { 1004, "신규", "인사팀", null }
            });
            int bRows, bCols;
            object[,] before = ReadAll(excelType, pBase, "직원", out bRows, out bCols);
            MergeResult r = Run(Defaults(pBase, pMod));
            int aRows, aCols;
            object[,] after = ReadAll(excelType, pBase, "직원", out aRows, out aCols);
            Dictionary<string, MergeFeatureTests.CellInfo> c = MergeFeatureTests.ReadCells(excelType, pBase, "직원", "D2");
            string first;
            int changed = ChangedOriginalCells(before, bRows, bCols, after, out first);
            Check(changed == 0, "원본에 값이 있던 칸은 하나도 바뀌지 않음 (바뀐 칸 " + changed + (first != null ? ", 예: " + first : "") + ")");
            Check(Cell(after, 2, 3) == "영업1팀", "이미 값이 있는 C2(홍길동 부서)는 '영업2팀'으로 덮어쓰지 않음 (실제 " + Cell(after, 2, 3) + ")");
            Check(c["D2"].HasFormula, "수식 칸 D2는 수식 그대로");
            Check(Cell(after, 3, 3) == "AI팀" && Cell(after, 4, 3) == "기획팀", "빈 칸만 채움: 순서가 바뀌어도 김철수=AI팀, 이영희=기획팀 (실제 " + Cell(after, 3, 3) + ", " + Cell(after, 4, 3) + ")");
            Check(Cell(after, 4, 4) == "7", "빈 칸 D4(이영희 합계)는 7로 채움 (실제 '" + Cell(after, 4, 4) + "')");
            Check(aRows == 4 && Cell(after, 5, 1) == "", "원본에 없는 1004 행은 추가하지 않음 (마지막 행 " + aRows + ")");
            Check(r.Count(ChangeStatus.NotInBase) == 1, "'원본에 없는 행 (추가 안 함)' 1건 기록 (실제 " + r.Count(ChangeStatus.NotInBase) + ")");
            Check(r.Count(ChangeStatus.BaseProtected) == 1, "'원본 보호로 건너뜀' 1건 = 홍길동 부서 (실제 " + r.Count(ChangeStatus.BaseProtected) + ")");
            Check(r.Count(ChangeStatus.FormulaProtected) == 1, "'수식 보호' 1건 = D2 (실제 " + r.Count(ChangeStatus.FormulaProtected) + ")");
            Check(r.AppliedCells == 3, "반영 3칸 (C3, C4, D4) (실제 " + r.AppliedCells + ")");

            Console.WriteLine("\n===== 원본 보호: 수정본 양식이 달라도 머리글로 맞춤 =====");
            string sBase = Path.Combine(dir, "shift_base.xlsx");
            string sMod = Path.Combine(dir, "shift_mod.xlsx");
            MergeFeatureTests.WriteBook(excelType, sBase, "명단", new object[,] {
                { "직원 명단", null, null },
                { "성명", "부서", "연락처" },
                { "홍길동", null, null },
                { "김철수", null, null }
            });
            // 제목 행 2개 추가, 열 순서 변경, 원본에 없는 '비고' 열 추가
            MergeFeatureTests.WriteBook(excelType, sMod, "명단", new object[,] {
                { "직원 명단 - 3팀 제출", null, null, null },
                { "작성일: 2026-11-20", null, null, null },
                { null, null, null, null },
                { "비고", "연락처", "성명", "부서" },
                { "메모", "내선 101", "김철수", "개발팀" },
                { null, "내선 102", "홍길동", "영업팀" }
            });
            r = Run(Defaults(sBase, sMod));
            object[,] sAfter = ReadAll(excelType, sBase, "명단", out aRows, out aCols);
            Check(Cell(sAfter, 1, 1) == "직원 명단" && Cell(sAfter, 2, 1) == "성명", "원본 제목·머리글 그대로");
            Check(Cell(sAfter, 3, 2) == "영업팀" && Cell(sAfter, 3, 3) == "내선 102" && Cell(sAfter, 4, 2) == "개발팀" && Cell(sAfter, 4, 3) == "내선 101",
                "제목 행이 늘고 열 순서가 바뀐 수정본도 이름으로 행, 머리글로 열을 맞춰 채움");
            Check(aCols == 3, "원본에 없는 '비고' 열은 쓰지 않음 (마지막 열 " + aCols + ")");

            Console.WriteLine("\n===== 원본 보호: 기준열이 없는 양식은 위치로 맞추되 기준 글자가 다르면 그 행은 건너뜀 =====");
            string mBase = Path.Combine(dir, "pos_base.xlsx");
            string mMod = Path.Combine(dir, "pos_mod.xlsx");
            MergeFeatureTests.WriteBook(excelType, mBase, "점검", new object[,] {
                { "항목", "결과" },
                { "소화기", null },
                { "소화기", null },
                { "비상구", null }
            });
            MergeFeatureTests.WriteBook(excelType, mMod, "점검", new object[,] {
                { "항목", "결과" },
                { "비상구", "양호" },     // 행이 밀림 → 원본 2행(소화기)에 쓰면 안 됨
                { "소화기", "교체" },
                { "소화기", "양호" }
            });
            r = Run(Defaults(mBase, mMod));
            object[,] mAfter = ReadAll(excelType, mBase, "점검", out aRows, out aCols);
            Check(Cell(mAfter, 2, 2) == "" && Cell(mAfter, 4, 2) == "", "기준 글자가 다른 2·4행은 채우지 않음 (B2='" + Cell(mAfter, 2, 2) + "', B4='" + Cell(mAfter, 4, 2) + "')");
            Check(Cell(mAfter, 3, 2) == "교체", "기준 글자가 같은 3행은 채움 (B3='" + Cell(mAfter, 3, 2) + "')");
            Check(r.Count(ChangeStatus.Misaligned) == 2, "'기준 불일치로 건너뜀' 2건 (실제 " + r.Count(ChangeStatus.Misaligned) + ")");

            Console.WriteLine("\n===== Excel 실제 파일: 4~6행 세로 병합 머리글 인식 및 취합 =====");
            string vhBase = Path.Combine(dir, "vert_header_base.xlsx");
            string vhMod = Path.Combine(dir, "vert_header_mod.xlsx");
            WriteVertMergedBook(excelType, vhBase, "Sheet1", 4, 6, new object[,] {
                { 1, "지식재산처", "특허넷", null, null },
                { 2, "기상청", "기상시스템", null, null }
            });
            WriteVertMergedBook(excelType, vhMod, "Sheet1", 3, 5, new object[,] {
                { 1, "기상청", "기상시스템", "박담당", "062-222-3333" }
            });
            List<SheetProfile> vhProfiles = BaseAnalyzer.Analyze(vhBase, new MergeOptions(), null);
            Check(vhProfiles.Count == 1 && vhProfiles[0].HeaderTop == 4 && vhProfiles[0].HeaderRow == 6 && vhProfiles[0].BlankKeyRows == 0,
                "Excel 분석: 4~6행 세로 병합 머리글 인식 (실제 " + vhProfiles[0].HeaderTop + "~" + vhProfiles[0].HeaderRow + ", 빈키 " + vhProfiles[0].BlankKeyRows + ")");
            r = Run(Defaults(vhBase, vhMod));
            object[,] vhAfter = ReadAll(excelType, vhBase, "Sheet1", out aRows, out aCols);
            Check(Cell(vhAfter, 8, 4) == "박담당" && Cell(vhAfter, 8, 5) == "062-222-3333" && Cell(vhAfter, 5, 4) == "" && Cell(vhAfter, 6, 4) == "",
                "Excel 취합: 5~6행 병합 머리글은 건드리지 않고 8행 데이터만 채움 (D8='" + Cell(vhAfter, 8, 4) + "', E8='" + Cell(vhAfter, 8, 5) + "')");

            RunSampleFiles(excelType, dir);
        }

        private static void WriteVertMergedBook(Type excelType, string path, string sheetName, int headerTop, int headerBot, object[,] dataRows)
        {
            dynamic excel = Activator.CreateInstance(excelType);
            try
            {
                excel.Visible = false;
                excel.DisplayAlerts = false;
                dynamic wb = excel.Workbooks.Add();
                dynamic ws = wb.Worksheets[1];
                ws.Name = sheetName;
                string[] headers = { "순번", "입주기관명", "업무명(시스템명)", "담당자", "연락처" };
                for (int c = 1; c <= headers.Length; c++)
                {
                    ws.Cells[headerTop, c].Value2 = headers[c - 1];
                    ws.Range[ws.Cells[headerTop, c], ws.Cells[headerBot, c]].Merge();
                }
                int rows = dataRows.GetLength(0), cols = dataRows.GetLength(1);
                for (int r = 0; r < rows; r++)
                    for (int c = 0; c < cols; c++)
                        if (dataRows[r, c] != null) ws.Cells[headerBot + 1 + r, c + 1].Value2 = dataRows[r, c];
                wb.SaveAs(path);
                wb.Close(false);
                Marshal.ReleaseComObject((object)wb);
            }
            finally
            {
                try { excel.Quit(); } catch { }
                try { Marshal.ReleaseComObject((object)excel); } catch { }
            }
        }

        // ---------- offline: the real analysis code on in-memory values, no Excel needed ----------

        private static List<ChangeItem> Plan(object[,] baseArr, bool[,] mask, MergeOptions opt, out string layout, params object[] fileAndGrid)
        {
            List<KeyValuePair<string, object[,]>> mods = new List<KeyValuePair<string, object[,]>>();
            for (int i = 0; i < fileAndGrid.Length; i += 2) mods.Add(new KeyValuePair<string, object[,]>((string)fileAndGrid[i], (object[,])fileAndGrid[i + 1]));
            return ExcelDiffEngine.PlanFromValues("시트", baseArr, mask, mods, opt, msg => Console.WriteLine("        [LOG] " + msg), out layout);
        }

        // Base values with the planned items written in order (a later file wins, like the apply step)
        private static object[,] Apply(object[,] baseArr, List<ChangeItem> items, out int cells)
        {
            int rows = baseArr.GetUpperBound(0), cols = baseArr.GetUpperBound(1);
            foreach (ChangeItem it in items)
            {
                if (it.Status != ChangeStatus.Planned) continue;
                rows = Math.Max(rows, it.Row);
                cols = Math.Max(cols, it.Col);
            }
            object[,] g = new object[rows + 1, cols + 1];
            for (int r = 1; r <= baseArr.GetUpperBound(0); r++)
                for (int c = 1; c <= baseArr.GetUpperBound(1); c++)
                    g[r, c] = baseArr[r, c];
            HashSet<string> touched = new HashSet<string>();
            foreach (ChangeItem it in items)
            {
                if (it.Status != ChangeStatus.Planned) continue;
                g[it.Row, it.Col] = it.NewValue;
                touched.Add(it.CellKey);
            }
            cells = touched.Count;
            return g;
        }

        // Planned writes that would land on a filled base cell (must always be zero in protected mode)
        private static int WritesOnFilled(object[,] baseArr, List<ChangeItem> items)
        {
            int n = 0;
            foreach (ChangeItem it in items)
                if (it.Status == ChangeStatus.Planned && Cell(baseArr, it.Row, it.Col).Length > 0) n++;
            return n;
        }

        private static int Count(List<ChangeItem> items, ChangeStatus s)
        {
            int n = 0;
            foreach (ChangeItem it in items) if (it.Status == s) n++;
            return n;
        }

        private static MergeOptions OfflineOptions()
        {
            MergeOptions o = new MergeOptions();
            o.IgnoreWhitespace = true;
            o.CompareNumbers = true;
            return o;
        }

        public static void RunOffline()
        {
            Console.WriteLine("\n===== 원본 보호 (Excel 없이 같은 분석 코드로 검증) =====");
            string layout;
            int cells;

            object[,] staff = Grid(
                R("사번", "성명", "부서", "합계"),
                R(1001.0, "홍길동", "영업1팀", 1.0),
                R(1002.0, "김철수", null, null),
                R(1003.0, "이영희", null, null));
            bool[,] staffMask = new bool[5, 5];
            staffMask[2, 4] = true;   // D2 = 수식
            object[,] staffMod = Grid(
                R("사번", "성명", "부서", "합계"),
                R(1003.0, "이영희", "기획팀", 7.0),
                R(1001.0, "홍길동", "영업2팀", 9.0),
                R(1002.0, "김철수 ", "AI팀", null),
                R(1004.0, "신규", "인사팀", null));
            List<ChangeItem> items = Plan(staff, staffMask, OfflineOptions(), out layout, "제출.xlsx", staffMod);
            object[,] g = Apply(staff, items, out cells);
            Check(WritesOnFilled(staff, items) == 0, "값이 있는 원본 칸에 쓰는 항목 0개 (실제 " + WritesOnFilled(staff, items) + ")");
            Check(Cell(g, 3, 3) == "AI팀" && Cell(g, 4, 3) == "기획팀" && Cell(g, 4, 4) == "7", "빈 칸만 채움: C3=AI팀, C4=기획팀, D4=7 (순서가 바뀐 제출본)");
            Check(Cell(g, 2, 3) == "영업1팀", "이미 값이 있는 C2는 그대로 (실제 " + Cell(g, 2, 3) + ")");
            Check(g.GetUpperBound(0) == 4, "원본에 없는 1004 행은 추가 안 함 (마지막 행 " + g.GetUpperBound(0) + ")");
            Check(Count(items, ChangeStatus.BaseProtected) == 1 && Count(items, ChangeStatus.FormulaProtected) == 1 && Count(items, ChangeStatus.NotInBase) == 1,
                string.Format("기록: 원본 보호 {0} / 수식 보호 {1} / 원본에 없는 행 {2} (기대 1/1/1)",
                    Count(items, ChangeStatus.BaseProtected), Count(items, ChangeStatus.FormulaProtected), Count(items, ChangeStatus.NotInBase)));
            Check(layout.Contains("기준열 B(성명)"), "인식: " + layout);

            object[,] shiftBase = Grid(
                R("직원 명단"),
                R("성명", "부서", "연락처"),
                R("홍길동"),
                R("김철수"));
            object[,] shiftMod = Grid(
                R("직원 명단 - 3팀 제출"),
                R("작성일: 2026-11-20"),
                R(null, null),
                R("비고", "연락처", "성명", "부서"),
                R("메모", "내선 101", "김철수", "개발팀"),
                R(null, "내선 102", "홍길동", "영업팀"));
            items = Plan(shiftBase, null, OfflineOptions(), out layout, "3팀.xlsx", shiftMod);
            g = Apply(shiftBase, items, out cells);
            Check(Cell(g, 3, 2) == "영업팀" && Cell(g, 3, 3) == "내선 102" && Cell(g, 4, 2) == "개발팀" && Cell(g, 4, 3) == "내선 101" && g.GetUpperBound(1) == 3,
                "제목 행이 늘고 열 순서가 바뀌고 열이 추가된 수정본: 이름으로 행, 머리글로 열을 맞춰 채움 ('비고'는 쓰지 않음)");
            Check(Cell(g, 1, 1) == "직원 명단" && Cell(g, 2, 1) == "성명", "원본 제목·머리글 그대로");

            object[,] posBase = Grid(R("항목", "결과"), R("소화기"), R("소화기"), R("비상구"));
            object[,] posMod = Grid(R("항목", "결과"), R("비상구", "양호"), R("소화기", "교체"), R("소화기", "양호"));
            items = Plan(posBase, null, OfflineOptions(), out layout, "점검.xlsx", posMod);
            g = Apply(posBase, items, out cells);
            Check(Cell(g, 2, 2) == "" && Cell(g, 4, 2) == "" && Cell(g, 3, 2) == "교체" && Count(items, ChangeStatus.Misaligned) == 2,
                "기준열이 없는 양식: 기준 글자가 같은 3행만 채우고, 밀린 2·4행은 '기준 불일치'로 건너뜀");

            Console.WriteLine("\n===== 실제 양식 (Excel 없이): 연령별인구현황 원본 + A/B/C =====");
            string dir = FindSampleDir();
            if (dir == null) { Check(false, "data\\연령별인구현황_원본.xlsx 를 찾지 못함"); return; }
            bool[,] mask, dummy;
            string sheet;
            object[,] pop = XlsxReader.ReadFirstSheet(Path.Combine(dir, Path.Combine("data", "연령별인구현황_원본.xlsx")), out mask, out sheet);
            object[,] a = XlsxReader.ReadFirstSheet(Path.Combine(dir, "연령별인구현황_A.xlsx"), out dummy, out sheet);
            object[,] b = XlsxReader.ReadFirstSheet(Path.Combine(dir, "연령별인구현황_B.xlsx"), out dummy, out sheet);
            int cellsAB, cellsAC;
            List<ChangeItem> ab = Plan(pop, mask, OfflineOptions(), out layout, "A.xlsx", a, "B.xlsx", b);
            object[,] gAB = Apply(pop, ab, out cellsAB);
            Check(layout == "머리글 1행 · 기준열 A(행정구역)", "A+B 인식: " + layout);
            Check(WritesOnFilled(pop, ab) == 0, "A+B: 원본 칸(머리글·행정구역)에 쓰는 항목 0개");
            Check(Cell(gAB, 2, 1) == "전국  (0000000000)" && Cell(gAB, 2, 2) == "51111158", "A+B: 2행 전국에 전국 총인구 51111158 (실제 " + Cell(gAB, 2, 2) + ")");
            Check(cellsAB == 110, "채운 칸 A+B " + cellsAB + " (기대 110)");
            Check(gAB.GetUpperBound(0) == pop.GetUpperBound(0), "A+B: 행 추가 없음 (원본 " + pop.GetUpperBound(0) + "행)");

            string cPath = Path.Combine(dir, SampleC);
            if (!File.Exists(cPath)) { Skip(SampleC + " 없음: 행 순서가 바뀐 C 검사는 건너뜀"); return; }
            object[,] cMod = XlsxReader.ReadFirstSheet(cPath, out dummy, out sheet);
            List<ChangeItem> ac = Plan(pop, mask, OfflineOptions(), out layout, "A.xlsx", a, "C.xlsx", cMod);
            object[,] gAC = Apply(pop, ac, out cellsAC);
            Check(layout == "머리글 1행 · 기준열 A(행정구역)", "인식: " + layout);
            Check(WritesOnFilled(pop, ab) == 0 && WritesOnFilled(pop, ac) == 0, "A+B, A+C 모두 원본 칸(머리글·행정구역)에 쓰는 항목 0개");
            Check(Count(ac, ChangeStatus.BaseProtected) == 0, "C의 행정구역 순서 변경은 기준열 값 비교에 걸리지 않음 (행을 이름으로 맞추므로)");
            Check(Cell(gAC, 2, 1) == "전국  (0000000000)" && Cell(gAC, 2, 2) == "51111158", "A+C: 2행 전국에 전국 총인구 51111158 (실제 " + Cell(gAC, 2, 2) + ")");
            int diff = 0;
            string first = null;
            for (int r = 1; r <= Math.Max(gAB.GetUpperBound(0), gAC.GetUpperBound(0)); r++)
                for (int col = 1; col <= Math.Max(gAB.GetUpperBound(1), gAC.GetUpperBound(1)); col++)
                    if (Cell(gAB, r, col) != Cell(gAC, r, col))
                    {
                        diff++;
                        if (first == null) first = ChangeItem.ColumnLetter(col) + r;
                    }
            Check(diff == 0, "A+B 결과 = A+C 결과 (C는 B와 같은 값이 행 순서만 다름) (다른 칸 " + diff + (first != null ? ", 예: " + first : "") + ")");
            Check(cellsAB == 110 && cellsAC == 110, "채운 칸 A+B " + cellsAB + " / A+C " + cellsAC + " (기대 110)");
            Check(gAC.GetUpperBound(0) == pop.GetUpperBound(0), "행 추가 없음 (원본 " + pop.GetUpperBound(0) + "행)");

            // Control: the old position mode with overwriting writes C's region names over the base's A column
            MergeOptions legacy = OfflineOptions();
            legacy.FillEmptyOnly = false;
            legacy.AutoLayout = false;
            legacy.HeaderRow = 1;
            List<ChangeItem> old = Plan(pop, mask, legacy, out layout, "A.xlsx", a, "C.xlsx", cMod);
            int oldOnFilled = WritesOnFilled(pop, old);
            Check(oldOnFilled >= 18, "대조군(예전 위치 비교·덮어쓰기): C를 넣으면 원본 A열 행정구역 " + oldOnFilled + "칸을 덮어씀 (기존 위험 재현)");
        }

        // The real forms in the project folder: A and B fill different regions, C has the regions in another order
        private static void RunSampleFiles(Type excelType, string dir)
        {
            Console.WriteLine("\n===== 실제 양식: 연령별인구현황 원본 + A/B/C =====");
            string sampleDir = FindSampleDir();
            if (sampleDir == null)
            {
                Check(false, "data\\연령별인구현황_원본.xlsx 를 찾지 못함");
                return;
            }
            string src = Path.Combine(sampleDir, Path.Combine("data", "연령별인구현황_원본.xlsx"));
            string a = Path.Combine(sampleDir, "연령별인구현황_A.xlsx");
            string b = Path.Combine(sampleDir, "연령별인구현황_B.xlsx");
            string cFile = Path.Combine(sampleDir, SampleC);
            if (!File.Exists(a) || !File.Exists(b))
            {
                Check(false, "수정본 A/B 파일이 프로젝트 폴더에 없음");
                return;
            }
            if (!File.Exists(cFile))
            {
                Skip(SampleC + " 없음: A+B와 A+C를 비교하는 Excel 검사는 건너뜀");
                return;
            }

            string baseAB = Path.Combine(dir, "pop_AB.xlsx");
            string baseAC = Path.Combine(dir, "pop_AC.xlsx");
            File.Copy(src, baseAB, true);
            File.Copy(src, baseAC, true);
            File.SetAttributes(baseAB, FileAttributes.Normal);
            File.SetAttributes(baseAC, FileAttributes.Normal);

            int bRows, bCols;
            object[,] before = ReadAll(excelType, src, null, out bRows, out bCols);

            MergeResult rAB = Run(Defaults(baseAB, a, b));
            MergeResult rAC = Run(Defaults(baseAC, a, cFile));

            int r1, c1, r2, c2;
            object[,] ab = ReadAll(excelType, baseAB, null, out r1, out c1);
            object[,] ac = ReadAll(excelType, baseAC, null, out r2, out c2);

            string first;
            int changedAB = ChangedOriginalCells(before, bRows, bCols, ab, out first);
            Check(changedAB == 0, "A+B: 원본 칸(머리글·행정구역) 변경 0 (실제 " + changedAB + (first != null ? ", 예: " + first : "") + ")");
            int changedAC = ChangedOriginalCells(before, bRows, bCols, ac, out first);
            Check(changedAC == 0, "A+C: 행정구역 순서가 바뀐 C를 넣어도 원본 칸 변경 0 (실제 " + changedAC + (first != null ? ", 예: " + first : "") + ")");
            Check(Cell(ac, 2, 1) == "전국  (0000000000)" && Cell(ac, 10, 1) == "세종특별자치시  (3600000000)", "A+C: A열 행정구역 순서 그대로");
            Check(Cell(ab, 2, 2) == "51111158" && Cell(ac, 2, 2) == "51111158", "전국 총인구는 두 경우 모두 2행(전국)에 들어감 (A+B " + Cell(ab, 2, 2) + ", A+C " + Cell(ac, 2, 2) + ")");

            int diff = 0;
            string firstDiff = null;
            for (int r = 1; r <= Math.Max(r1, r2); r++)
                for (int col = 1; col <= Math.Max(c1, c2); col++)
                    if (Cell(ab, r, col) != Cell(ac, r, col))
                    {
                        diff++;
                        if (firstDiff == null) firstDiff = ChangeItem.ColumnLetter(col) + r + ": '" + Cell(ab, r, col) + "' / '" + Cell(ac, r, col) + "'";
                    }
            Check(diff == 0, "A+B 결과와 A+C 결과가 칸 단위로 같음 (C는 B와 같은 값이 순서만 다름) (다른 칸 " + diff + (firstDiff != null ? ", 예: " + firstDiff : "") + ")");
            Check(rAB.AppliedCells == 110 && rAC.AppliedCells == 110, "반영 칸 A+B " + rAB.AppliedCells + " / A+C " + rAC.AppliedCells + " (기대 110)");
            Check(rAC.Layouts.Count == 1 && rAC.Layouts[0].Contains("기준열 A(행정구역)"), "인식 결과: " + (rAC.Layouts.Count > 0 ? rAC.Layouts[0] : "(없음)"));
            Check(r1 == bRows, "행이 추가되지 않음 (원본 " + bRows + "행, 결과 " + r1 + "행)");
        }

        // Dashboard numbers: built from the same items the merge produces (planned items marked as applied)
        // Sample values left in the form, the overwrite option, serial columns and the Excel-lost classification
        public static void RunSampleAndOverwrite()
        {
            Console.WriteLine("\n===== 샘플값 · 수정값 반영 옵션 · 순번 보호 =====");

            string[] yes = { "박oo(6)", "김00", "하00(고)", "박00(4)", "010-0000-0000", "02-000-0000", "○○과", "OOO", "홍길동", "(예시) 담당자" };
            string[] no = { "042-481-7928", "정보데이터정책관 정보기획담당관", "박찬진", "100", "김0", "010-8139-6710", "시스템운영팀", "" };
            int wrongYes = 0, wrongNo = 0;
            foreach (string s in yes) if (!SampleValues.IsPlaceholder(s)) { wrongYes++; Console.WriteLine("        샘플값인데 못 알아봄: " + s); }
            foreach (string s in no) if (SampleValues.IsPlaceholder(s)) { wrongNo++; Console.WriteLine("        실제 값인데 샘플로 봄: " + s); }
            Check(wrongYes == 0, string.Format("샘플값 {0}개 모두 인식 (놓침 {1})", yes.Length, wrongYes));
            Check(wrongNo == 0, string.Format("실제 값 {0}개는 샘플로 보지 않음 (오인 {1})", no.Length, wrongNo));

            Func<object[,]> baseGrid = () => Grid(
                R("순번", "입주기관명", "업무명(시스템명)", "담당부서", "정 성명", "정 전화", "정 휴대폰"),
                R(1, "관세청", "통관시스템", "정보데이터정책관 정보기획담당관", "박oo(6)", "042-481-7928", "010-0000-0000"),
                R(2, "관세청", "포털", null, null, null, null),
                R(3, "국세청", "홈택스", "전산팀", "이경석", "062-604-0441", "010-1111-2222"),
                R(4, "국세청", "손택스", null, null, null, null));
            object[,] customs = Grid(
                R("순번", "입주기관명", "업무명(시스템명)", "담당부서", "정 성명", "정 전화", "정 휴대폰"),
                R(1, "관세청", "통관시스템", "시스템운영팀", "박찬진", "042-481-1155", "010-8139-6710"),
                R(2, "관세청", "포털", "시스템운영팀", "김기동", "042-481-1000", "010-2222-3333"));
            object[,] tax = Grid(
                R("순번", "입주기관명", "업무명(시스템명)", "담당부서", "정 성명", "정 전화", "정 휴대폰"),
                R(1, "국세청", "홈택스", "전산팀", "강태길", "062-604-0445", "010-1111-2222"),
                R(2, "국세청", "손택스", "전산팀", "강태길", "062-604-0445", "010-3333-4444"));

            string layout;
            int cells;

            // Default: fill empty cells, replace the sample row, keep the real filled values
            object[,] b1 = baseGrid();
            List<ChangeItem> plan = Plan(b1, null, OfflineOptions(), out layout, "관세청.xlsx", customs, "국세청.xlsx", tax);
            object[,] after = Apply(b1, plan, out cells);
            Check(Cell(after, 2, 4) == "시스템운영팀" && Cell(after, 2, 5) == "박찬진" && Cell(after, 2, 6) == "042-481-1155" && Cell(after, 2, 7) == "010-8139-6710",
                string.Format("샘플 행(박oo(6))은 값이 있어도 수정값으로 바뀜: D2={0}, E2={1}, F2={2}, G2={3}", Cell(after, 2, 4), Cell(after, 2, 5), Cell(after, 2, 6), Cell(after, 2, 7)));
            Check(Cell(after, 3, 5) == "김기동" && Cell(after, 5, 5) == "강태길", "빈 칸은 채움: E3=김기동, E5=강태길");
            Check(Cell(after, 4, 5) == "이경석" && Cell(after, 4, 6) == "062-604-0441",
                string.Format("실제 값이 있는 E4·F4는 그대로 (E4={0}, F4={1})", Cell(after, 4, 5), Cell(after, 4, 6)));
            int serialWrites = 0, structWrites = 0;
            foreach (ChangeItem it in plan)
            {
                if (it.Status != ChangeStatus.Planned) continue;
                if (it.Col == 1) serialWrites++;
                if (it.Row == 1 || it.Col == 2 || it.Col == 3) structWrites++;
            }
            Check(serialWrites == 0 && Cell(after, 4, 1) == "3", string.Format("순번 열은 보낸 쪽 번호(1, 2)로 바뀌지 않음 (A4={0})", Cell(after, 4, 1)));
            Check(structWrites == 0, "머리글·기준열에 쓰는 항목 0개");
            bool sampleNoted = false;
            foreach (ChangeItem it in plan) if (it.Status == ChangeStatus.Planned && it.ReplacesValue && it.Note.Contains("샘플")) sampleNoted = true;
            Check(sampleNoted, "샘플값을 바꾸는 항목은 '원본 샘플값을 수정값으로 바꿈'으로 기록");

            // Option on: real filled values are replaced too, structure still protected
            MergeOptions over = OfflineOptions();
            over.OverwriteValues = true;
            object[,] b2 = baseGrid();
            List<ChangeItem> plan2 = Plan(b2, null, over, out layout, "관세청.xlsx", customs, "국세청.xlsx", tax);
            object[,] after2 = Apply(b2, plan2, out cells);
            Check(Cell(after2, 4, 5) == "강태길" && Cell(after2, 4, 6) == "062-604-0445",
                string.Format("수정값 반영 옵션: 값이 있던 E4·F4도 바뀜 (E4={0}, F4={1})", Cell(after2, 4, 5), Cell(after2, 4, 6)));
            int serial2 = 0, struct2 = 0;
            foreach (ChangeItem it in plan2)
            {
                if (it.Status != ChangeStatus.Planned) continue;
                if (it.Col == 1) serial2++;
                if (it.Row == 1 || it.Col == 2 || it.Col == 3) struct2++;
            }
            Check(serial2 == 0 && struct2 == 0, "수정값 반영 옵션이어도 순번·머리글·기준열은 그대로");
            Check(after2.GetUpperBound(0) == 5, "수정값 반영 옵션이어도 행 추가 없음");

            // Excel-lost classification used to stop the apply loop at once
            Check(ExcelSession.IsFatal(new COMException("끊김", unchecked((int)0x80010108))), "RPC_E_DISCONNECTED → 즉시 중단");
            Check(ExcelSession.IsFatal(new COMException("거부", unchecked((int)0x80010001))), "RPC_E_CALL_REJECTED(재시도 후) → 즉시 중단");
            Check(!ExcelSession.IsFatal(new COMException("셀 오류", unchecked((int)0x800A03EC))), "일반 셀 오류는 그 칸만 실패로 처리");
        }

        public static void RunSummary()
        {
            Console.WriteLine("\n===== 결과 대시보드 숫자 =====");
            string dir = FindSampleDir();
            if (dir == null) { Check(false, "data\\연령별인구현황_원본.xlsx 를 찾지 못함"); return; }
            bool[,] mask, dummy;
            string sheet, layout;
            object[,] pop = XlsxReader.ReadFirstSheet(Path.Combine(dir, Path.Combine("data", "연령별인구현황_원본.xlsx")), out mask, out sheet);
            object[,] a = XlsxReader.ReadFirstSheet(Path.Combine(dir, "연령별인구현황_A.xlsx"), out dummy, out sheet);
            if (!File.Exists(Path.Combine(dir, SampleC))) { Skip(SampleC + " 없음: 결과 대시보드 숫자 검사는 건너뜀"); return; }
            object[,] cMod = XlsxReader.ReadFirstSheet(Path.Combine(dir, SampleC), out dummy, out sheet);
            object[,] posMod = Grid(R("항목", "결과"), R("비상구", "양호"));

            MergeResult result = new MergeResult();
            result.Items = Plan(pop, mask, OfflineOptions(), out layout, "연령별인구현황_A.xlsx", a, "연령별인구현황_C 원본변경.xlsx", cMod);
            foreach (ChangeItem it in result.Items) if (it.Status == ChangeStatus.Planned) it.Status = ChangeStatus.Applied;
            result.Layouts.Add("[시트] " + layout);   // PlanFromValues names the sheet "시트"
            MergeOptions opt = OfflineOptions();
            opt.BasePath = @"D:\work\연령별인구현황.xlsx";
            opt.ModPaths = new string[] { @"D:\work\연령별인구현황_A.xlsx", @"D:\work\연령별인구현황_C 원본변경.xlsx", @"D:\work\빈파일.xlsx" };

            ResultSummary s = ResultSummary.From(result, opt);
            Check(s.Filled == 110, "채운 칸 110 (실제 " + s.Filled + ")");
            Check(s.Files.Count == 3 && s.Files[0].Name == "연령별인구현황_A.xlsx" && s.Files[2].Name == "빈파일.xlsx" && s.Files[2].Total == 0,
                "파일은 취합 순서대로, 변경 없는 파일도 0으로 표시 (파일 " + s.Files.Count + "개)");
            Check(s.Files[0].Filled == 40 && s.Files[1].Filled == 70, "파일별 채움 A=40, C=70 (실제 " + s.Files[0].Filled + ", " + s.Files[1].Filled + ")");
            Check(s.Sheets.Count == 1 && s.Sheets[0].Name == "시트" && s.Sheets[0].Layout == "머리글 1행 · 기준열 A(행정구역)" && s.Sheets[0].Filled == 110,
                "시트 인식: [" + (s.Sheets.Count > 0 ? s.Sheets[0].Name + "] " + s.Sheets[0].Layout + " / 채움 " + s.Sheets[0].Filled : "없음"));
            Check(!s.NeedsReview && s.Headline.Contains("110"), "정상 완료 판정: " + s.Headline);

            // A run with a shifted row must be flagged for review
            object[,] posBase = Grid(R("항목", "결과"), R("소화기"), R("소화기"), R("비상구"));   // 겹치는 값 → 기준열 없음, 위치 맞춤
            MergeResult r2 = new MergeResult();
            r2.Items = Plan(posBase, null, OfflineOptions(), out layout, "점검.xlsx", posMod);
            ResultSummary s2 = ResultSummary.From(r2, new MergeOptions { BasePath = "점검.xlsx", ModPaths = new string[] { "점검.xlsx" } });
            Check(s2.Misaligned == 1 && s2.NeedsReview && s2.ReviewNotes().Count == 1, "기준 불일치가 있으면 '확인 필요'로 표시: " + string.Join(" / ", s2.ReviewNotes().ToArray()));
        }
    }
}
