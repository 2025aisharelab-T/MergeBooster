using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace ExcelDiffAggregator
{
    // Base-file dashboard: what the base workbook looks like before merging (per-sheet structure, empty cells per
    // column, protected parts, key quality, data preview) and where the user picks each sheet's key columns
    // and header row, plus the fill mode (empty cells only / also update changed values).
    public class BaseDashboardDialog : Form
    {
        private static readonly Color ColPrimary = ColorTranslator.FromHtml("#6366F1");
        private static readonly Color ColPrimaryHover = ColorTranslator.FromHtml("#4F46E5");
        private static readonly Color ColPrimarySoft = ColorTranslator.FromHtml("#EEF2FF");
        private static readonly Color ColPrimaryLine = ColorTranslator.FromHtml("#C7D2FE");
        private static readonly Color ColBg = ColorTranslator.FromHtml("#F8FAFC");
        private static readonly Color ColText = ColorTranslator.FromHtml("#0F172A");
        private static readonly Color ColMuted = ColorTranslator.FromHtml("#64748B");
        private static readonly Color ColBorder = ColorTranslator.FromHtml("#E2E8F0");
        private static readonly Color ColTrack = ColorTranslator.FromHtml("#F1F5F9");
        private static readonly Color ColGreyBar = ColorTranslator.FromHtml("#94A3B8");
        private static readonly Color ColWarn = ColorTranslator.FromHtml("#B45309");
        private static readonly Color ColOk = ColorTranslator.FromHtml("#047857");
        private static readonly Color ColEmptyCell = ColorTranslator.FromHtml("#FFF1F2");
        private static readonly Color ColHeaderCell = ColorTranslator.FromHtml("#F1F5F9");
        private static readonly Color ColFormula = ColorTranslator.FromHtml("#7C3AED");

        private readonly List<SheetProfile> profiles;
        private readonly MergeOptions opt;
        private readonly string basePath;
        private int currentIndex = -1;
        private bool loading;

        private Label kpiSheets, kpiRows, kpiEmpty, kpiFormula, kpiSample, kpiReview;
        private Label kpiSheetsCap, kpiEmptyCap, kpiReviewCap;
        private DataGridView gridSheets;
        private Label lblSheetTitle, lblStructure, lblKeyStatus, lblHeaderAuto;
        private RadioButton rdoAuto, rdoCols, rdoPos;
        private NumericUpDown numHeader;
        private TabControl tabs;
        private DataGridView gridCols;
        private DataGridView gridData;
        private Label lblDataHint;
        private RadioButton rdoFill, rdoUpdate;
        private Label lblModeHelp;
        private readonly ToolTip tip = new ToolTip { AutoPopDelay = 15000 };

        // 시트 이름 → 사용자가 정한 설정 (기본값인 시트는 들어 있지 않음)
        public Dictionary<string, SheetSetting> Settings { get; private set; }
        public bool OverwriteValues { get; private set; }

        private const string HelpFill = "원본의 빈 칸만 채웁니다. 원본에 값이 있는 칸은 그대로 둡니다. (샘플값이 남은 행은 바꿈)";
        private const string HelpUpdate = "값이 있는 칸도 수정본 값으로 바꿉니다. 머리글·기준열·순번·수식 칸은 보호, 원본에 없는 행은 추가 안 함.";

        public BaseDashboardDialog(string basePath, List<SheetProfile> profiles, MergeOptions opt, bool overwrite)
        {
            this.basePath = basePath ?? "";
            this.profiles = profiles ?? new List<SheetProfile>();
            this.opt = opt ?? new MergeOptions();
            Settings = new Dictionary<string, SheetSetting>(StringComparer.Ordinal);
            OverwriteValues = overwrite;
            BuildUi(overwrite);
            RefreshSheetList();
            RefreshKpis();
            if (this.profiles.Count > 0) SelectSheet(0);
            else ShowNoSheets();
        }

        // ============================================================ layout
        private void BuildUi(bool overwrite)
        {
            this.SuspendLayout();
            this.AutoScaleDimensions = new SizeF(96F, 96F);
            this.AutoScaleMode = AutoScaleMode.Dpi;
            this.Text = "기준파일 대시보드";
            this.ClientSize = new Size(1100, 752);
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.ShowIcon = false;
            this.StartPosition = FormStartPosition.CenterParent;
            this.BackColor = ColBg;
            this.Font = new Font("맑은 고딕", 9F);

            Label title = new Label
            {
                Text = "기준파일 대시보드",
                Font = new Font("맑은 고딕", 15F, FontStyle.Bold),
                ForeColor = ColText,
                Location = new Point(20, 14),
                AutoSize = true
            };
            Label subtitle = new Label
            {
                Text = string.Format("{0}   ·   시트 {1}개   ·   시트를 고르고 기준열(행을 맞추는 열)을 확인하세요. 표의 '기준' 칸이나 미리보기 머리글을 눌러 바꿀 수 있습니다.",
                    System.IO.Path.GetFileName(basePath), profiles.Count),
                ForeColor = ColMuted,
                Location = new Point(22, 50),
                Size = new Size(1056, 20),
                AutoEllipsis = true
            };
            tip.SetToolTip(subtitle, basePath);

            // ---- KPI cards ----
            int cardW = 166, gap = 12, cardY = 80;
            Control[] cards = {
                KpiCard(20 + (cardW + gap) * 0, cardY, cardW, "시트", ColPrimary, out kpiSheets, out kpiSheetsCap),
                KpiCard(20 + (cardW + gap) * 1, cardY, cardW, "데이터 행", ColText, out kpiRows, "머리글 아래 값이 있는 행"),
                KpiCard(20 + (cardW + gap) * 2, cardY, cardW, "채울 빈 칸", ColorTranslator.FromHtml("#DB2777"), out kpiEmpty, out kpiEmptyCap),
                KpiCard(20 + (cardW + gap) * 3, cardY, cardW, "수식 칸", ColFormula, out kpiFormula, "취합해도 항상 보호"),
                KpiCard(20 + (cardW + gap) * 4, cardY, cardW, "샘플값 행", ColorTranslator.FromHtml("#0891B2"), out kpiSample, "수정값으로 바꿀 행"),
                KpiCard(20 + (cardW + gap) * 5, cardY, cardW, "기준열 확인 필요", ColorTranslator.FromHtml("#D97706"), out kpiReview, out kpiReviewCap)
            };

            // ---- left: sheet list ----
            SoftPanel sheetCard = new SoftPanel { Location = new Point(20, 192), Size = new Size(340, 484), BorderRadius = 18 };
            Label sheetTitle = SectionTitle("시트별 구조", 18, 12);
            gridSheets = NewGrid();
            gridSheets.Location = new Point(12, 42);
            gridSheets.Size = new Size(316, 430);
            gridSheets.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            gridSheets.MultiSelect = false;
            gridSheets.RowHeadersVisible = false;
            gridSheets.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            gridSheets.Columns.Add(TextCol("시트", 34));
            gridSheets.Columns.Add(TextCol("행", 16, DataGridViewContentAlignment.MiddleRight));
            gridSheets.Columns.Add(TextCol("기준열", 34));
            gridSheets.Columns.Add(TextCol("방식", 14, DataGridViewContentAlignment.MiddleCenter));
            gridSheets.SelectionChanged += (s, e) =>
            {
                if (loading || gridSheets.CurrentRow == null) return;
                int i = gridSheets.CurrentRow.Index;
                if (i != currentIndex) SelectSheet(i);
            };
            gridSheets.CellToolTipTextNeeded += (s, e) =>
            {
                if (e.RowIndex < 0 || e.RowIndex >= profiles.Count) return;
                SheetProfile p = profiles[e.RowIndex];
                e.ToolTipText = string.Format("{0}\n{1} · 기준열 {2}\n방식: 자동=자동 인식, 입력=메인 화면 키 열, 직접=여기서 고름, 위치=같은 위치끼리 비교",
                    p.Name, p.HeaderText(), p.KeyText());
            };
            sheetCard.Controls.AddRange(new Control[] { sheetTitle, gridSheets });

            // ---- right: selected sheet ----
            SoftPanel detail = new SoftPanel { Location = new Point(372, 192), Size = new Size(708, 484), BorderRadius = 18 };
            lblSheetTitle = new Label
            {
                Font = new Font("맑은 고딕", 11F, FontStyle.Bold),
                ForeColor = ColText,
                BackColor = Color.White,
                Location = new Point(18, 10),
                Size = new Size(672, 24),
                AutoEllipsis = true
            };
            lblStructure = new Label
            {
                ForeColor = ColMuted,
                BackColor = Color.White,
                Location = new Point(18, 36),
                Size = new Size(672, 18),
                AutoEllipsis = true
            };

            Label lblKey = new Label { Text = "기준열", ForeColor = ColMuted, BackColor = Color.White, Location = new Point(18, 66), AutoSize = true };
            Panel keyModes = new Panel { Location = new Point(70, 61), Size = new Size(410, 26), BackColor = Color.White };
            rdoAuto = new RadioButton { Text = "자동 인식", Location = new Point(0, 3), AutoSize = true, BackColor = Color.White };
            rdoCols = new RadioButton { Text = "직접 선택", Location = new Point(134, 3), AutoSize = true, BackColor = Color.White };
            rdoPos = new RadioButton { Text = "기준열 없음(같은 위치)", Location = new Point(232, 3), AutoSize = true, BackColor = Color.White };
            keyModes.Controls.AddRange(new Control[] { rdoAuto, rdoCols, rdoPos });
            tip.SetToolTip(rdoAuto, "값이 모두 다른 열(없으면 시군구+읍면동 같은 조합)을 자동으로 기준열로 씁니다.\n메인 화면 '키 열'에 값을 적었다면 그 열을 씁니다.");
            tip.SetToolTip(rdoCols, "아래 '열별 빈칸 현황' 표의 '기준' 칸을 체크하거나, '데이터 미리보기'에서 머리글을 눌러 고릅니다.\n여러 열을 고르면 조합해서 행을 찾습니다.");
            tip.SetToolTip(rdoPos, "기준열 없이 원본과 수정본의 같은 행·같은 열끼리 비교합니다.\n수정본에서 행을 넣거나 지우면 어긋나므로 양식이 고정된 표에만 쓰세요.");
            rdoAuto.CheckedChanged += (s, e) => { if (rdoAuto.Checked) SetKeyMode(SheetKeyMode.Auto); };
            rdoCols.CheckedChanged += (s, e) => { if (rdoCols.Checked) SetKeyMode(SheetKeyMode.Columns); };
            rdoPos.CheckedChanged += (s, e) => { if (rdoPos.Checked) SetKeyMode(SheetKeyMode.Position); };

            Label lblHeader = new Label { Text = "머리글 행", ForeColor = ColMuted, BackColor = Color.White, Location = new Point(486, 66), AutoSize = true };
            numHeader = new NumericUpDown
            {
                Location = new Point(552, 62),
                Size = new Size(56, 24),
                Minimum = 0,
                Maximum = 100,
                TextAlign = HorizontalAlignment.Center
            };
            lblHeaderAuto = new Label { ForeColor = ColMuted, BackColor = Color.White, Location = new Point(612, 66), Size = new Size(84, 18), AutoEllipsis = true };
            string headerTip = "열 이름이 적힌 행 번호입니다. 0이면 자동으로 찾습니다 (제목 행·다단 머리글 포함).\n머리글 행과 그 위쪽은 취합해도 바뀌지 않습니다.";
            tip.SetToolTip(numHeader, headerTip);
            tip.SetToolTip(lblHeader, headerTip);
            numHeader.ValueChanged += (s, e) => SetHeaderRow((int)numHeader.Value);

            lblKeyStatus = new Label
            {
                BackColor = Color.White,
                Location = new Point(18, 94),
                Size = new Size(672, 20),
                AutoEllipsis = true,
                Font = new Font("맑은 고딕", 9F, FontStyle.Bold)
            };

            tabs = new TabControl { Location = new Point(12, 120), Size = new Size(684, 352) };
            TabPage pageCols = new TabPage("열별 빈칸 현황 · 기준열 선택") { BackColor = Color.White };
            TabPage pageData = new TabPage("데이터 미리보기") { BackColor = Color.White };
            tabs.TabPages.Add(pageCols);
            tabs.TabPages.Add(pageData);

            // Columns run across like the sheet itself: one grid column per Excel column, one row per measure
            gridCols = NewGrid();
            gridCols.Dock = DockStyle.Fill;
            gridCols.RowHeadersVisible = true;
            gridCols.RowHeadersWidth = 90;
            gridCols.CellBorderStyle = DataGridViewCellBorderStyle.Single;
            gridCols.SelectionMode = DataGridViewSelectionMode.CellSelect;
            gridCols.MultiSelect = false;
            gridCols.ColumnHeadersHeight = 28;
            gridCols.CellClick += (s, e) =>
            {
                if (e.RowIndex != RowKey || e.ColumnIndex < 0) return;
                ColumnProfile cp = gridCols.Columns[e.ColumnIndex].Tag as ColumnProfile;
                // The grid is rebuilt by the toggle, so do it after the click has finished
                if (cp != null) { int col = cp.Col; this.BeginInvoke((Action)(() => ToggleKey(col))); }
            };
            gridCols.ColumnHeaderMouseClick += (s, e) =>
            {
                if (e.Button != MouseButtons.Left || e.ColumnIndex < 0) return;
                ColumnProfile cp = gridCols.Columns[e.ColumnIndex].Tag as ColumnProfile;
                if (cp != null) { int col = cp.Col; this.BeginInvoke((Action)(() => ToggleKey(col))); }
            };
            gridCols.CellPainting += GridCols_CellPainting;
            gridCols.CellToolTipTextNeeded += (s, e) =>
            {
                if (e.ColumnIndex < 0) return;
                ColumnProfile cp = gridCols.Columns[e.ColumnIndex].Tag as ColumnProfile;
                if (cp == null) return;
                if (e.RowIndex == RowKey || e.RowIndex < 0) e.ToolTipText = cp.IsKey ? "눌러서 기준열에서 뺍니다." : "눌러서 기준열로 씁니다. (여러 개 고르면 조합)";
                else e.ToolTipText = string.Format("{0}열 {1}\n값 있음 {2:N0} · 빈 칸 {3:N0} · 수식 {4:N0}", cp.Letter, cp.Label, cp.Filled, cp.Empty, cp.Formula);
            };
            Label lblColsHint = new Label
            {
                Dock = DockStyle.Top,
                Height = 22,
                ForeColor = ColMuted,
                BackColor = Color.White,
                TextAlign = ContentAlignment.MiddleLeft,
                Text = "  열 머리글이나 '기준' 칸 클릭 = 기준열 넣기/빼기 (여러 개면 조합)   ·   좌우로 스크롤해 모든 열 확인",
                AutoEllipsis = true
            };
            pageCols.Controls.Add(gridCols);
            pageCols.Controls.Add(lblColsHint);

            gridData = NewGrid();
            gridData.Dock = DockStyle.Fill;
            gridData.VirtualMode = true;
            gridData.SelectionMode = DataGridViewSelectionMode.CellSelect;
            gridData.RowHeadersWidth = 52;
            gridData.CellValueNeeded += (s, e) =>
            {
                SheetProfile p = Current;
                if (p != null) e.Value = SheetState.Text(SheetState.Get(p.Values, e.RowIndex + 1, e.ColumnIndex + 1));
            };
            gridData.CellFormatting += GridData_CellFormatting;
            gridData.RowPostPaint += (s, e) =>
            {
                string n = (e.RowIndex + 1).ToString();
                Rectangle r = new Rectangle(e.RowBounds.Left, e.RowBounds.Top, gridData.RowHeadersWidth - 6, e.RowBounds.Height);
                TextRenderer.DrawText(e.Graphics, n, gridData.Font, r, ColMuted, TextFormatFlags.Right | TextFormatFlags.VerticalCenter);
            };
            gridData.ColumnHeaderMouseClick += (s, e) =>
            {
                if (e.Button == MouseButtons.Left && e.ColumnIndex >= 0) { int col = e.ColumnIndex + 1; this.BeginInvoke((Action)(() => ToggleKey(col))); }
            };
            lblDataHint = new Label
            {
                Dock = DockStyle.Top,
                Height = 22,
                ForeColor = ColMuted,
                BackColor = Color.White,
                TextAlign = ContentAlignment.MiddleLeft,
                Text = "  열 머리글 클릭 = 기준열 넣기/빼기   ·   남색 기준열 · 회색 머리글 · 분홍 채울 빈 칸 · 보라 글씨 수식",
                AutoEllipsis = true
            };
            pageData.Controls.Add(gridData);
            pageData.Controls.Add(lblDataHint);

            detail.Controls.AddRange(new Control[] { lblSheetTitle, lblStructure, lblKey, keyModes, lblHeader, numHeader, lblHeaderAuto, lblKeyStatus, tabs });

            // ---- bottom: fill mode + buttons ----
            Label lblMode = new Label { Text = "반영 방식", ForeColor = ColMuted, Location = new Point(22, 694), AutoSize = true };
            Panel modes = new Panel { Location = new Point(92, 689), Size = new Size(320, 26), BackColor = ColBg };
            rdoFill = new RadioButton { Text = "빈 칸만 채우기", Location = new Point(0, 3), AutoSize = true, Checked = !overwrite };
            rdoUpdate = new RadioButton { Text = "변경값도 업데이트", Location = new Point(130, 3), AutoSize = true, Checked = overwrite };
            modes.Controls.AddRange(new Control[] { rdoFill, rdoUpdate });
            lblModeHelp = new Label { Location = new Point(22, 720), Size = new Size(660, 18), AutoEllipsis = true };
            EventHandler modeChanged = (s, e) =>
            {
                lblModeHelp.Text = rdoUpdate.Checked ? HelpUpdate : HelpFill;
                lblModeHelp.ForeColor = rdoUpdate.Checked ? ColWarn : ColMuted;
            };
            rdoFill.CheckedChanged += modeChanged;
            rdoUpdate.CheckedChanged += modeChanged;
            modeChanged(null, EventArgs.Empty);
            tip.SetToolTip(rdoFill, HelpFill);
            tip.SetToolTip(rdoUpdate, HelpUpdate);

            SoftButton btnAuto = SecondaryButton("모두 자동으로", new Point(712, 694), new Size(118, 38));
            btnAuto.Click += (s, e) => ResetAll();
            tip.SetToolTip(btnAuto, "모든 시트의 기준열·머리글 행 지정을 지우고 자동 인식으로 되돌립니다.");
            SoftButton btnCancel = SecondaryButton("취소", new Point(840, 694), new Size(100, 38));
            btnCancel.Click += (s, e) => { this.DialogResult = DialogResult.Cancel; this.Close(); };
            SoftButton btnApply = new SoftButton
            {
                Text = "적용",
                Location = new Point(950, 694),
                Size = new Size(130, 38),
                BorderRadius = 19,
                NormalColor = ColPrimary,
                HoverColor = ColPrimaryHover,
                ForeColor = Color.White,
                Font = new Font("맑은 고딕", 9.5F, FontStyle.Bold)
            };
            btnApply.Click += (s, e) => Apply();
            tip.SetToolTip(btnApply, "시트별 기준열·머리글 행과 반영 방식을 메인 화면 설정에 반영합니다. (취합은 메인 화면에서 실행)");

            this.KeyPreview = true;
            this.KeyDown += (s, e) => { if (e.KeyCode == Keys.Escape) { this.DialogResult = DialogResult.Cancel; this.Close(); } };

            this.Controls.AddRange(new Control[] { title, subtitle });
            this.Controls.AddRange(cards);
            this.Controls.AddRange(new Control[] { sheetCard, detail, lblMode, modes, lblModeHelp, btnAuto, btnCancel, btnApply });
            this.ResumeLayout(false);
        }

        // ============================================================ state
        private SheetProfile Current
        {
            get { return currentIndex >= 0 && currentIndex < profiles.Count ? profiles[currentIndex] : null; }
        }

        private void SelectSheet(int index)
        {
            currentIndex = index;
            loading = true;
            try
            {
                if (gridSheets.Rows.Count > index && (gridSheets.CurrentRow == null || gridSheets.CurrentRow.Index != index))
                    gridSheets.CurrentCell = gridSheets.Rows[index].Cells[0];
                ShowSheetDetail(true);
            }
            finally { loading = false; }
        }

        // Re-profiles the current sheet with its new setting and refreshes every view that depends on it
        private void Recompute(SheetSetting setting)
        {
            SheetProfile p = Current;
            if (p == null) return;
            profiles[currentIndex] = BaseAnalyzer.Profile(p.Name, p.Values, p.Formula, p.Rows, p.Cols, setting, opt, p.Merges);
            loading = true;
            try
            {
                RefreshSheetRow(currentIndex);
                ShowSheetDetail(false);
                RefreshKpis();
            }
            finally { loading = false; }
        }

        private void SetKeyMode(SheetKeyMode mode)
        {
            SheetProfile p = Current;
            if (loading || p == null || p.Setting.KeyMode == mode) return;
            SheetSetting s = p.Setting.Clone();
            s.KeyMode = mode;
            // "직접 선택" starts from what is used now, so switching does not lose the detected key
            if (mode == SheetKeyMode.Columns) s.KeyCols = p.KeyCols != null ? (int[])p.KeyCols.Clone() : new int[0];
            Recompute(s);
            if (mode == SheetKeyMode.Columns) tabs.SelectedIndex = 0;
        }

        private void SetHeaderRow(int row)
        {
            SheetProfile p = Current;
            if (loading || p == null || p.Setting.HeaderRow == row) return;
            SheetSetting s = p.Setting.Clone();
            s.HeaderRow = row;
            Recompute(s);
        }

        private void ToggleKey(int col)
        {
            SheetProfile p = Current;
            if (p == null || col < 1 || col > p.Cols) return;
            List<int> keys = new List<int>();
            if (p.KeyMode) keys.AddRange(p.KeyCols);
            if (keys.Contains(col)) keys.Remove(col);
            else keys.Add(col);
            keys.Sort();
            SheetSetting s = p.Setting.Clone();
            if (keys.Count == 0)
            {
                // Unticking the last key means "no key column", not "detect again" (that would tick it straight back)
                s.KeyMode = SheetKeyMode.Position;
                s.KeyCols = new int[0];
            }
            else
            {
                s.KeyMode = SheetKeyMode.Columns;
                s.KeyCols = keys.ToArray();
            }
            Recompute(s);
        }

        private void ResetAll()
        {
            for (int i = 0; i < profiles.Count; i++)
            {
                SheetProfile p = profiles[i];
                if (p.Setting.IsDefault && p.Setting.KeyMode == SheetKeyMode.Auto) continue;
                profiles[i] = BaseAnalyzer.Profile(p.Name, p.Values, p.Formula, p.Rows, p.Cols, null, opt, p.Merges);
            }
            int keep = Math.Max(0, currentIndex);
            RefreshSheetList();
            RefreshKpis();
            if (profiles.Count > 0) SelectSheet(Math.Min(keep, profiles.Count - 1));
        }

        private void Apply()
        {
            Settings.Clear();
            foreach (SheetProfile p in profiles)
            {
                SheetSetting s = p.Setting.Clone();
                if (s.KeyMode == SheetKeyMode.Columns)
                {
                    // Same columns as the automatic choice: keep "자동" so the merge also keeps its merged-cell handling
                    if (s.KeyCols == null || s.KeyCols.Length == 0 || SameColumns(s.KeyCols, p.DetectedKeyCols))
                    {
                        s.KeyMode = SheetKeyMode.Auto;
                        s.KeyCols = new int[0];
                    }
                }
                if (!s.IsDefault) Settings[p.Name] = s;
            }
            OverwriteValues = rdoUpdate.Checked;
            this.DialogResult = DialogResult.OK;
            this.Close();
        }

        private static bool SameColumns(int[] a, int[] b)
        {
            if (a == null || b == null || a.Length != b.Length) return false;
            List<int> x = new List<int>(a), y = new List<int>(b);
            x.Sort();
            y.Sort();
            for (int i = 0; i < x.Count; i++) if (x[i] != y[i]) return false;
            return true;
        }

        // ============================================================ views
        private void RefreshKpis()
        {
            int withData = 0, rows = 0, empty = 0, fillable = 0, formula = 0, sample = 0, review = 0;
            foreach (SheetProfile p in profiles)
            {
                if (p.DataRows > 0) withData++;
                rows += p.DataRows;
                empty += p.EmptyCells;
                fillable += p.FillableCells;
                formula += p.FormulaCount;
                sample += p.SampleRowCount;
                if (p.NeedsKeyReview) review++;
            }
            SetKpi(kpiSheets, profiles.Count, ColPrimary);
            kpiSheetsCap.Text = string.Format("데이터가 있는 시트 {0}개", withData);
            SetKpi(kpiRows, rows, ColText);
            SetKpi(kpiEmpty, empty, ColorTranslator.FromHtml("#DB2777"));
            kpiEmptyCap.Text = fillable > 0 ? string.Format("채울 수 있는 칸의 {0:0.#}%", 100.0 * empty / fillable) : "채울 칸 없음";
            SetKpi(kpiFormula, formula, ColFormula);
            SetKpi(kpiSample, sample, ColorTranslator.FromHtml("#0891B2"));
            SetKpi(kpiReview, review, ColorTranslator.FromHtml("#D97706"));
            kpiReviewCap.Text = review > 0 ? "시트 목록의 ⚠ 표시 확인" : "모든 시트 기준열 정상";
        }

        private static void SetKpi(Label l, int value, Color accent)
        {
            l.Text = value.ToString("N0");
            l.ForeColor = value > 0 ? accent : ColorTranslator.FromHtml("#CBD5E1");
        }

        private void RefreshSheetList()
        {
            loading = true;
            try
            {
                gridSheets.Rows.Clear();
                for (int i = 0; i < profiles.Count; i++)
                {
                    gridSheets.Rows.Add("", "", "", "");
                    RefreshSheetRow(i);
                }
            }
            finally { loading = false; }
        }

        private void RefreshSheetRow(int i)
        {
            if (i < 0 || i >= gridSheets.Rows.Count) return;
            SheetProfile p = profiles[i];
            DataGridViewRow row = gridSheets.Rows[i];
            row.Cells[0].Value = p.Name;
            row.Cells[1].Value = p.DataRows.ToString("N0");
            string key = p.KeyMode ? KeyLetters(p.KeyCols) : (p.Setting.KeyMode == SheetKeyMode.Position ? "같은 위치" : "없음");
            row.Cells[2].Value = (p.NeedsKeyReview ? "⚠ " : "") + key;
            row.Cells[3].Value = p.ModeText();
            row.Cells[2].Style.ForeColor = p.NeedsKeyReview ? ColWarn : ColText;
            bool custom = p.Setting.KeyMode != SheetKeyMode.Auto || p.Setting.HeaderRow > 0;
            row.Cells[3].Style.ForeColor = custom ? ColPrimary : ColMuted;
            row.Cells[3].Style.Font = custom ? new Font(gridSheets.Font, FontStyle.Bold) : gridSheets.Font;
            if (p.DataRows == 0) row.Cells[0].Style.ForeColor = ColMuted;
        }

        private static string KeyLetters(int[] cols)
        {
            List<string> s = new List<string>();
            foreach (int c in cols) s.Add(ChangeItem.ColumnLetter(c));
            return string.Join("+", s.ToArray());
        }

        private void ShowNoSheets()
        {
            lblSheetTitle.Text = "시트가 없습니다";
            lblStructure.Text = "기준파일에서 읽을 수 있는 시트를 찾지 못했습니다.";
            rdoAuto.Enabled = rdoCols.Enabled = rdoPos.Enabled = numHeader.Enabled = false;
        }

        private void ShowSheetDetail(bool sheetChanged)
        {
            SheetProfile p = Current;
            if (p == null) return;

            lblSheetTitle.Text = p.Name;
            List<string> parts = new List<string>();
            parts.Add(p.HeaderText() + (p.HeaderAuto ? " (자동)" : ""));
            parts.Add(string.Format("데이터 {0:N0}행 × {1:N0}열", p.DataRows, p.Columns.Count));
            if (p.SerialCols.Count > 0)
            {
                List<int> serial = new List<int>(p.SerialCols);
                serial.Sort();
                List<string> names = new List<string>();
                foreach (int c in serial) names.Add(p.ColumnName(c));
                parts.Add("순번 열 " + string.Join(", ", names.ToArray()));
            }
            parts.Add(string.Format("수식 {0:N0}칸", p.FormulaCount));
            parts.Add(string.Format("샘플값 {0:N0}행", p.SampleRowCount));
            parts.Add(string.Format("채울 빈 칸 {0:N0}", p.EmptyCells));
            lblStructure.Text = string.Join("   ·   ", parts.ToArray());
            tip.SetToolTip(lblStructure, string.Join("\n", parts.ToArray()));

            rdoAuto.Checked = p.Setting.KeyMode == SheetKeyMode.Auto;
            rdoCols.Checked = p.Setting.KeyMode == SheetKeyMode.Columns;
            rdoPos.Checked = p.Setting.KeyMode == SheetKeyMode.Position;
            rdoAuto.Text = p.DetectedKeyCols != null
                ? (p.DetectedFromTyped ? "키 열 입력값 " : "자동 ") + "(" + KeyLetters(p.DetectedKeyCols) + ")"
                : "자동 (못 찾음)";
            numHeader.Value = Math.Max(numHeader.Minimum, Math.Min(numHeader.Maximum, p.Setting.HeaderRow));
            string autoHead = p.HeaderTop > 0 && p.HeaderTop < p.HeaderRow
                ? string.Format("{0}~{1}행", p.HeaderTop, p.HeaderRow)
                : p.HeaderRow + "행";
            lblHeaderAuto.Text = p.Setting.HeaderRow > 0 ? "직접 지정" : (p.HeaderRow > 0 ? "0 = 자동(" + autoHead + ")" : "0 = 자동");

            ShowKeyStatus(p);
            FillColumnGrid(p);
            if (sheetChanged) BindDataGrid(p);
            else RefreshDataHeaders(p);
        }

        private void ShowKeyStatus(SheetProfile p)
        {
            string text;
            Color color;
            if (p.DataRows == 0)
            {
                text = "머리글 아래에 데이터가 없습니다.";
                color = ColMuted;
            }
            else if (!p.KeyMode)
            {
                if (p.Setting.KeyMode == SheetKeyMode.Position)
                {
                    text = "기준열 없이 같은 위치(행·열)끼리 비교합니다. 수정본에서 행을 넣거나 지우면 그 아래 행은 채우지 않습니다.";
                    color = ColWarn;
                }
                else
                {
                    text = "⚠ 기준열을 찾지 못해 같은 위치끼리 비교합니다. 값이 모두 다른 열을 '기준' 칸에서 골라 주세요.";
                    color = ColWarn;
                }
            }
            else if (p.DuplicateKeyRows > 0 || p.BlankKeyRows > 0)
            {
                List<string> issues = new List<string>();
                if (p.DuplicateKeyRows > 0) issues.Add(string.Format("같은 기준값 {0:N0}행 (예: {1})", p.DuplicateKeyRows, p.DuplicateExample));
                if (p.BlankKeyRows > 0) issues.Add(string.Format("기준값이 빈 행 {0:N0}개", p.BlankKeyRows));
                text = "⚠ " + string.Join(" · ", issues.ToArray()) + " → 이 행들은 수정본과 맞춰지지 않을 수 있습니다. 열을 더 골라 조합해 보세요.";
                color = ColWarn;
            }
            else
            {
                text = string.Format("✓ 기준열 {0} — 기준값 {1:N0}개가 모두 달라 행을 정확히 찾을 수 있습니다.{2}",
                    p.KeyText(), p.UniqueKeys, p.KeyFillDown ? " (병합 칸은 위 값 이어받음)" : "");
                color = ColOk;
            }
            lblKeyStatus.Text = text;
            lblKeyStatus.ForeColor = color;
            tip.SetToolTip(lblKeyStatus, text);
        }

        private const int RowKey = 0, RowLabel = 1, RowFilled = 2, RowEmpty = 3, RowRate = 4, RowTags = 5;
        private static readonly string[] ColRowNames = { "기준", "머리글", "값 있음", "빈 칸", "채움률", "구분" };

        private void FillColumnGrid(SheetProfile p)
        {
            int first = gridCols.FirstDisplayedScrollingColumnIndex;
            gridCols.SuspendLayout();
            gridCols.Rows.Clear();
            gridCols.Columns.Clear();
            if (p.Columns.Count > 0)
            {
                Font bold = new Font(gridCols.Font, FontStyle.Bold);
                DataGridViewColumn[] list = new DataGridViewColumn[p.Columns.Count];
                for (int i = 0; i < p.Columns.Count; i++)
                {
                    ColumnProfile cp = p.Columns[i];
                    DataGridViewTextBoxColumn col = new DataGridViewTextBoxColumn
                    {
                        HeaderText = (cp.IsKey ? "🔑 " : "") + cp.Letter,
                        SortMode = DataGridViewColumnSortMode.NotSortable,
                        Width = 104,
                        Tag = cp
                    };
                    col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
                    if (cp.IsKey)
                    {
                        col.DefaultCellStyle.BackColor = ColPrimarySoft;
                        col.HeaderCell.Style.BackColor = ColPrimaryLine;
                        col.HeaderCell.Style.SelectionBackColor = ColPrimaryLine;
                        col.HeaderCell.Style.Font = bold;
                    }
                    col.ToolTipText = (cp.Label.Length > 0 ? cp.Label + "\n" : "") + (cp.IsKey ? "기준열 — 눌러서 뺍니다." : "눌러서 기준열로 씁니다.");
                    list[i] = col;
                }
                gridCols.Columns.AddRange(list);
                for (int r = 0; r < ColRowNames.Length; r++)
                {
                    int idx = gridCols.Rows.Add();
                    DataGridViewRow row = gridCols.Rows[idx];
                    row.HeaderCell.Value = ColRowNames[r];
                    if (r == RowLabel)
                    {
                        row.Height = 40;
                        row.DefaultCellStyle.WrapMode = DataGridViewTriState.True;
                    }
                    else if (r == RowKey) row.Height = 28;
                    else if (r == RowRate) row.Height = 38;
                }
                for (int i = 0; i < p.Columns.Count; i++)
                {
                    ColumnProfile cp = p.Columns[i];
                    List<string> tags = new List<string>();
                    if (cp.IsKey) tags.Add("기준열");
                    if (cp.IsSerial) tags.Add("순번");
                    if (cp.Formula > 0) tags.Add("수식 " + cp.Formula.ToString("N0"));
                    if (!cp.IsKey && cp.IsDetectedKey) tags.Add("자동 후보");
                    gridCols.Rows[RowKey].Cells[i].Value = cp.IsKey;
                    DataGridViewCell label = gridCols.Rows[RowLabel].Cells[i];
                    label.Value = cp.Label.Length > 0 ? cp.Label : "(머리글 없음)";
                    if (cp.Label.Length == 0) label.Style.ForeColor = ColMuted;
                    gridCols.Rows[RowFilled].Cells[i].Value = cp.Filled.ToString("N0");
                    DataGridViewCell empty = gridCols.Rows[RowEmpty].Cells[i];
                    empty.Value = cp.Empty.ToString("N0");
                    empty.Style.ForeColor = cp.Fillable && cp.Empty > 0 ? ColorTranslator.FromHtml("#DB2777") : ColMuted;
                    DataGridViewCell tag = gridCols.Rows[RowTags].Cells[i];
                    tag.Value = string.Join(", ", tags.ToArray());
                    tag.Style.ForeColor = cp.IsKey ? ColPrimary : ColMuted;
                }
            }
            gridCols.ResumeLayout();
            if (first >= 0 && first < gridCols.Columns.Count) gridCols.FirstDisplayedScrollingColumnIndex = first;
            gridCols.ClearSelection();
            try { gridCols.CurrentCell = null; } catch (InvalidOperationException) { }
        }

        private void BindDataGrid(SheetProfile p)
        {
            gridData.SuspendLayout();
            gridData.RowCount = 0;
            gridData.Columns.Clear();
            int cols = Math.Max(0, p.Cols);
            if (cols > 0)
            {
                DataGridViewColumn[] list = new DataGridViewColumn[cols];
                for (int c = 1; c <= cols; c++)
                {
                    list[c - 1] = new DataGridViewTextBoxColumn
                    {
                        SortMode = DataGridViewColumnSortMode.NotSortable,
                        FillWeight = 1,
                        Width = GuessWidth(p, c)
                    };
                }
                gridData.Columns.AddRange(list);
                gridData.RowCount = Math.Max(0, p.Rows);
                gridData.RowHeadersWidth = Math.Max(48, TextRenderer.MeasureText(p.Rows.ToString(), gridData.Font).Width + 24);
            }
            RefreshDataHeaders(p);
            gridData.ResumeLayout();
        }

        private void RefreshDataHeaders(SheetProfile p)
        {
            HashSet<int> keys = new HashSet<int>();
            if (p.KeyMode) foreach (int c in p.KeyCols) keys.Add(c);
            for (int c = 1; c <= gridData.Columns.Count; c++)
            {
                DataGridViewColumn col = gridData.Columns[c - 1];
                string label = p.Label(c);
                col.HeaderText = (keys.Contains(c) ? "🔑 " : "") + ChangeItem.ColumnLetter(c) + (label.Length > 0 ? " " + Shorten(label, 14) : "");
                col.ToolTipText = (label.Length > 0 ? label + "\n" : "") + (keys.Contains(c) ? "기준열 — 눌러서 뺍니다." : "눌러서 기준열로 씁니다.");
                col.HeaderCell.Style.BackColor = keys.Contains(c) ? ColPrimaryLine : ColorTranslator.FromHtml("#F3F3F3");
                col.HeaderCell.Style.Font = keys.Contains(c) ? new Font(gridData.Font, FontStyle.Bold) : gridData.Font;
            }
            gridData.Invalidate();
        }

        private static string Shorten(string s, int max)
        {
            return s.Length <= max ? s : s.Substring(0, max - 1) + "…";
        }

        private int GuessWidth(SheetProfile p, int c)
        {
            // Room for the bold "🔑 " prefix a key column gets, so the header never truncates when it becomes a key
            int best = TextRenderer.MeasureText("🔑 " + ChangeItem.ColumnLetter(c) + " " + Shorten(p.Label(c), 14), new Font(gridData.Font, FontStyle.Bold)).Width + 18;
            int limit = Math.Min(p.Rows, 60);
            for (int r = 1; r <= limit; r++)
            {
                string t = SheetState.Text(SheetState.Get(p.Values, r, c));
                if (t.Length == 0) continue;
                if (t.Length > 30) t = t.Substring(0, 30);
                best = Math.Max(best, TextRenderer.MeasureText(t, gridData.Font).Width + 14);
            }
            return Math.Max(56, Math.Min(220, best));
        }

        private void GridData_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            SheetProfile p = Current;
            if (p == null || e.RowIndex < 0 || e.ColumnIndex < 0) return;
            int r = e.RowIndex + 1, c = e.ColumnIndex + 1;
            bool isKey = p.KeyMode && Array.IndexOf(p.KeyCols, c) >= 0;
            bool header = p.HeaderRow > 0 && r <= p.HeaderRow;
            bool formula = p.Formula != null && r <= p.Formula.GetUpperBound(0) && c <= p.Formula.GetUpperBound(1) && p.Formula[r, c];
            Color back = Color.White;
            if (header) back = ColHeaderCell;
            else if (isKey) back = ColPrimarySoft;
            else if (r <= p.LastDataRow && !p.SerialCols.Contains(c) && !formula
                     && SheetState.Text(SheetState.Get(p.Values, r, c)).Length == 0 && IsTableColumn(p, c))
                back = ColEmptyCell;
            e.CellStyle.BackColor = back;
            e.CellStyle.SelectionBackColor = Blend(back, ColorTranslator.FromHtml("#BDD7EE"));
            e.CellStyle.ForeColor = formula ? ColFormula : (header ? ColMuted : ColText);
        }

        // Columns the dashboard lists (a label or some data); the used range's empty slack is not "to fill"
        private static bool IsTableColumn(SheetProfile p, int c)
        {
            foreach (ColumnProfile cp in p.Columns) if (cp.Col == c) return true;
            return false;
        }

        private void GridCols_CellPainting(object sender, DataGridViewCellPaintingEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0) return;
            if (e.RowIndex != RowKey && e.RowIndex != RowRate) return;
            ColumnProfile cp = gridCols.Columns[e.ColumnIndex].Tag as ColumnProfile;
            if (cp == null) return;
            e.PaintBackground(e.CellBounds, false);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            if (e.RowIndex == RowKey)
            {
                // A check box the user clicks to make the column a key (part of a combined key when several are on)
                int box = SoftGraphics.Px(16);
                Rectangle rb = new Rectangle(e.CellBounds.X + (e.CellBounds.Width - box) / 2, e.CellBounds.Y + (e.CellBounds.Height - box) / 2, box, box);
                using (GraphicsPath path = SoftGraphics.RoundedPath(rb, SoftGraphics.Px(4)))
                {
                    if (cp.IsKey)
                    {
                        using (SolidBrush b = new SolidBrush(ColPrimary)) g.FillPath(b, path);
                        using (Pen pen = new Pen(Color.White, SoftGraphics.Px(2)))
                        {
                            g.DrawLines(pen, new PointF[] {
                                new PointF(rb.X + rb.Width * 0.24f, rb.Y + rb.Height * 0.52f),
                                new PointF(rb.X + rb.Width * 0.43f, rb.Y + rb.Height * 0.72f),
                                new PointF(rb.X + rb.Width * 0.78f, rb.Y + rb.Height * 0.30f) });
                        }
                    }
                    else
                    {
                        using (SolidBrush b = new SolidBrush(Color.White)) g.FillPath(b, path);
                        using (Pen pen = new Pen(ColGreyBar, 1f)) g.DrawPath(pen, path);
                    }
                }
            }
            else
            {
                int pad = SoftGraphics.Px(6);
                int textH = SoftGraphics.Px(14);
                int barH = SoftGraphics.Px(8);
                int top = e.CellBounds.Y + (e.CellBounds.Height - barH - textH) / 2;
                Rectangle track = new Rectangle(e.CellBounds.X + pad, top, Math.Max(SoftGraphics.Px(20), e.CellBounds.Width - pad * 2), barH);
                using (GraphicsPath path = SoftGraphics.RoundedPath(track, barH / 2))
                {
                    using (SolidBrush b = new SolidBrush(ColTrack)) g.FillPath(b, path);
                    int w = (int)Math.Round(track.Width * cp.FillRate);
                    if (w > 0)
                    {
                        Region old = g.Clip;
                        g.SetClip(path, CombineMode.Intersect);
                        using (SolidBrush b = new SolidBrush(cp.Fillable ? ColPrimary : ColGreyBar))
                            g.FillRectangle(b, track.X, track.Y, Math.Max(SoftGraphics.Px(3), w), track.Height);
                        g.Clip = old;
                    }
                }
                Rectangle tr = new Rectangle(e.CellBounds.X, track.Bottom, e.CellBounds.Width, textH + SoftGraphics.Px(2));
                TextRenderer.DrawText(g, cp.Total > 0 ? (cp.FillRate * 100).ToString("0") + "%" : "-", gridCols.Font, tr, ColMuted,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
            }
            e.Paint(e.CellBounds, DataGridViewPaintParts.Border);
            e.Handled = true;
        }

        // Test hook: show a given sheet and tab so the UI test can capture it
        internal void ShowForTest(int sheet, int tab)
        {
            if (sheet >= 0 && sheet < profiles.Count) SelectSheet(sheet);
            if (tab >= 0 && tab < tabs.TabCount) tabs.SelectedIndex = tab;
        }

        // ============================================================ helpers
        private static Color Blend(Color a, Color b)
        {
            return Color.FromArgb((a.R + b.R) / 2, (a.G + b.G) / 2, (a.B + b.B) / 2);
        }

        private static DataGridView NewGrid()
        {
            Font gridFont = new Font("맑은 고딕", 9F);
            DataGridView g = new DataGridView
            {
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                AllowUserToOrderColumns = false,
                ShowCellToolTips = true,
                EnableHeadersVisualStyles = false,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                GridColor = ColorTranslator.FromHtml("#E2E8F0"),
                CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
                ColumnHeadersHeight = 26,
                RowHeadersWidthSizeMode = DataGridViewRowHeadersWidthSizeMode.DisableResizing,
                Font = gridFont
            };
            g.RowTemplate.Height = 24;
            DataGridViewCellStyle header = new DataGridViewCellStyle
            {
                BackColor = ColorTranslator.FromHtml("#F3F3F3"),
                ForeColor = ColorTranslator.FromHtml("#444444"),
                SelectionBackColor = ColorTranslator.FromHtml("#F3F3F3"),
                SelectionForeColor = ColorTranslator.FromHtml("#444444"),
                Alignment = DataGridViewContentAlignment.MiddleCenter,
                Font = gridFont
            };
            g.ColumnHeadersDefaultCellStyle = header;
            g.RowHeadersDefaultCellStyle = header.Clone();
            g.DefaultCellStyle.SelectionBackColor = ColorTranslator.FromHtml("#E0E7FF");
            g.DefaultCellStyle.SelectionForeColor = ColText;
            g.DefaultCellStyle.WrapMode = DataGridViewTriState.False;
            typeof(DataGridView).GetProperty("DoubleBuffered", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)
                .SetValue(g, true, null);
            return g;
        }

        private static DataGridViewTextBoxColumn TextCol(string header, float fill, DataGridViewContentAlignment align = DataGridViewContentAlignment.MiddleLeft, int width = 0)
        {
            DataGridViewTextBoxColumn c = new DataGridViewTextBoxColumn { HeaderText = header, SortMode = DataGridViewColumnSortMode.NotSortable };
            c.DefaultCellStyle.Alignment = align;
            if (fill > 0) c.FillWeight = fill;
            if (width > 0) c.Width = width;
            return c;
        }

        private static Label SectionTitle(string text, int x, int y)
        {
            return new Label
            {
                Text = text,
                Font = new Font("맑은 고딕", 10F, FontStyle.Bold),
                ForeColor = ColText,
                BackColor = Color.White,
                Location = new Point(x, y),
                AutoSize = true
            };
        }

        private static SoftButton SecondaryButton(string text, Point location, Size size)
        {
            return new SoftButton
            {
                Text = text,
                Location = location,
                Size = size,
                BorderRadius = 12,
                NormalColor = ColorTranslator.FromHtml("#F1F5F9"),
                HoverColor = ColBorder,
                BorderColor = ColorTranslator.FromHtml("#CBD5E1"),
                BorderThickness = 1,
                ForeColor = ColText,
                Font = new Font("맑은 고딕", 9.5F, FontStyle.Bold)
            };
        }

        private static SoftPanel KpiCard(int x, int y, int w, string label, Color accent, out Label value, string caption)
        {
            Label cap;
            SoftPanel card = KpiCard(x, y, w, label, accent, out value, out cap);
            cap.Text = caption;
            return card;
        }

        private static SoftPanel KpiCard(int x, int y, int w, string label, Color accent, out Label value, out Label caption)
        {
            SoftPanel card = new SoftPanel { Location = new Point(x, y), Size = new Size(w, 98), BorderRadius = 18 };
            Label l = new Label { Text = label, ForeColor = ColMuted, BackColor = Color.White, Location = new Point(14, 12), Size = new Size(w - 24, 18), AutoEllipsis = true };
            value = new Label
            {
                Text = "0",
                Font = new Font("맑은 고딕", 20F, FontStyle.Bold),
                ForeColor = accent,
                BackColor = Color.White,
                Location = new Point(12, 32),
                Size = new Size(w - 20, 36)
            };
            caption = new Label
            {
                Font = new Font("맑은 고딕", 8.5F),
                ForeColor = ColMuted,
                BackColor = Color.White,
                Location = new Point(14, 72),
                Size = new Size(w - 24, 18),
                AutoEllipsis = true
            };
            card.Controls.AddRange(new Control[] { l, value, caption });
            return card;
        }
    }
}
