using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace ExcelDiffAggregator
{
    // In-app user manual dialog opened from the top-right "사용방법" button (or F1)
    public class ManualDialog : Form
    {
        private static readonly Color ColBg = ColorTranslator.FromHtml("#F8FAFC");
        private static readonly Color ColSurface = Color.White;
        private static readonly Color ColPrimary = ColorTranslator.FromHtml("#6366F1");
        private static readonly Color ColPrimaryHover = ColorTranslator.FromHtml("#4F46E5");
        private static readonly Color ColPrimarySoft = ColorTranslator.FromHtml("#EEF2FF");
        private static readonly Color ColPrimaryBorder = ColorTranslator.FromHtml("#C7D2FE");
        private static readonly Color ColText = ColorTranslator.FromHtml("#0F172A");
        private static readonly Color ColMuted = ColorTranslator.FromHtml("#64748B");
        private static readonly Color ColBorder = ColorTranslator.FromHtml("#E2E8F0");
        private static readonly Color ColWarnBg = ColorTranslator.FromHtml("#FFFBEB");
        private static readonly Color ColWarnBorder = ColorTranslator.FromHtml("#FDE68A");
        private static readonly Color ColWarnText = ColorTranslator.FromHtml("#92400E");

        public ManualDialog()
        {
            this.SuspendLayout();
            this.AutoScaleDimensions = new SizeF(96F, 96F);
            this.AutoScaleMode = AutoScaleMode.Dpi;
            this.Text = "머지부스터 사용방법 (매뉴얼)";
            this.ClientSize = new Size(780, 620);
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.ShowIcon = false;
            this.StartPosition = FormStartPosition.CenterParent;
            this.BackColor = ColBg;
            this.Font = new Font("맑은 고딕", 9F);

            Label lblTitle = new Label
            {
                Text = "머지부스터 (Merge Booster) 사용방법",
                Font = new Font("맑은 고딕", 14.5F, FontStyle.Bold),
                ForeColor = ColText,
                Location = new Point(22, 14),
                AutoSize = true
            };
            Label lblSub = new Label
            {
                Text = "원본 양식을 안전하게 지키면서 여러 수정본 엑셀을 한 번에 취합하는 핵심 순서와 기능 안내입니다.",
                ForeColor = ColMuted,
                Location = new Point(24, 46),
                Size = new Size(732, 20),
                AutoEllipsis = true
            };

            TabControl tabs = new TabControl
            {
                Location = new Point(22, 76),
                Size = new Size(736, 480)
            };
            tabs.TabPages.Add(BuildQuickStartTab());
            tabs.TabPages.Add(BuildLayoutTab());
            tabs.TabPages.Add(BuildOptionsTab());
            tabs.TabPages.Add(BuildTroubleshootTab());

            Label lblTip = new Label
            {
                Text = "팁: 메인 화면에서 각 옵션 위에 마우스를 올리면 상세 설명이 표시됩니다. (단축키 F1)",
                Font = new Font("맑은 고딕", 8.5F),
                ForeColor = ColMuted,
                Location = new Point(24, 576),
                Size = new Size(580, 20),
                AutoEllipsis = true
            };

            SoftButton btnClose = new SoftButton
            {
                Text = "닫기",
                Location = new Point(658, 568),
                Size = new Size(100, 36),
                BorderRadius = 12,
                NormalColor = ColorTranslator.FromHtml("#F1F5F9"),
                HoverColor = ColBorder,
                BorderColor = ColorTranslator.FromHtml("#CBD5E1"),
                BorderThickness = 1,
                ForeColor = ColText,
                Font = new Font("맑은 고딕", 9.5F, FontStyle.Bold)
            };
            btnClose.Click += (s, e) => this.Close();
            this.KeyPreview = true;
            this.KeyDown += (s, e) => { if (e.KeyCode == Keys.Escape) this.Close(); };

            this.Controls.AddRange(new Control[] { lblTitle, lblSub, tabs, lblTip, btnClose });
            this.ResumeLayout(false);
        }

        private static TabPage NewScrollTab(string title)
        {
            return new TabPage(title)
            {
                BackColor = ColBg,
                AutoScroll = true,
                Padding = new Padding(10)
            };
        }

        private TabPage BuildQuickStartTab()
        {
            TabPage page = NewScrollTab("1. 빠른 시작");
            int y = 12;

            y = AddBanner(page, y,
                "안전 원칙: 원본 보호 + 자동 백업 + 반영 전 미리보기",
                "기본 설정에서는 원본에 이미 값이 있는 칸·수식·머리글·기준열·순번 열은 절대 바꾸지 않고 빈 칸만 채웁니다.\n" +
                "취합 직전 원본 폴더에 자동 백업 파일이 생성되며, 반영 전 미리보기 창에서 수정될 칸을 직접 검토/제외할 수 있습니다.",
                false);

            y = AddSectionCard(page, y, "1단계 · 원본(기준) 엑셀 파일 지정",
                "• [찾아보기...]를 누르거나 탐색기에서 원본 엑셀 파일(.xlsx / .xlsm / .xls)을 1번 카드에 끌어다 놓습니다.\n" +
                "• 선택 후 [기준파일 분석]을 누르면 시트별 머리글, 기준열, 빈 칸 현황을 미리 확인하고 수정할 수 있습니다.\n" +
                "• [백업 복원]을 누르면 취합 전 자동 생성된 백업(최근 10개 보관) 중 하나를 골라 원본을 되돌릴 수 있습니다.");

            y = AddSectionCard(page, y, "2단계 · 취합 대상 수정본 엑셀 파일 추가",
                "• [파일 추가]를 누르거나 여러 수정본 파일을 2번 카드에 한 번에 끌어다 놓습니다. (체크된 파일만 취합)\n" +
                "• 목록 위에서 아래 순서대로 순차 취합되며, [▲ 위로] / [▼ 아래로] 버튼으로 순서를 조정할 수 있습니다.\n" +
                "• 수정본마다 제목 행 개수가 다르거나 열 순서가 일부 바뀌어도 머리글을 기준으로 자동 정렬합니다.");

            AddSectionCard(page, y, "3단계 · 미리보기 확인 및 취합 실행",
                "• 필요할 때만 3번 카드(세부 옵션)의 [열기 ▾]를 눌러 옵션을 바꾸고, 하단의 [순차 취합 실행]을 누릅니다.\n" +
                "• '반영 전 미리보기' 창에서 파란색(채움)·주황색(충돌) 칸을 확인하고, 원치 않는 항목은 체크 해제할 수 있습니다.\n" +
                "• [선택 항목 반영]을 누르면 원본 저장 후 '취합 결과' 대시보드와 변경 내역 보고서(.xlsx)가 생성됩니다.");

            return page;
        }

        private TabPage BuildLayoutTab()
        {
            TabPage page = NewScrollTab("2. 기준파일 분석 · 자동 인식");
            int y = 12;

            y = AddSectionCard(page, y, "머리글 행 자동 인식 (다단 · 세로 병합 머리글 지원)",
                "• '머리글 행'을 0으로 두면 시트마다 제목 행을 건너뛰고 실제 열 이름이 있는 머리글 블록을 자동으로 찾습니다.\n" +
                "• 4~6행처럼 세로로 병합된 머리글이나 '2026년 > 계/남/여' 같은 다단 병합 머리글도 하나의 머리글 블록으로 인식합니다.\n" +
                "• 머리글 행과 그 위쪽 영역은 취합 시 수정되지 않도록 자동으로 보호됩니다.\n" +
                "• 인식이 어긋난 시트는 [기준파일 분석] 대시보드에서 '머리글 행' 번호를 직접 지정할 수 있습니다.");

            y = AddSectionCard(page, y, "기준열(키 열) 자동 인식 및 조합 선택",
                "• '키 열'을 비워 두면 값이 모두 겹치지 않는 열(예: 사번, 기관명)을 자동으로 기준열로 선택합니다.\n" +
                "• 단독 기준열이 없으면 '시도 + 시군구', '입주기관명 + 업무명'처럼 인접 열 조합을 찾아 행을 맞춥니다.\n" +
                "• 앞쪽 기준열이 세로 병합되어 아래 칸이 비어 있어도 위쪽 값을 이어받아 정확히 매칭합니다.\n" +
                "• [기준파일 분석]의 '열별 빈칸 현황' 또는 '데이터 미리보기'에서 열 머리글을 눌러 기준열을 직접 넣거나 뺄 수 있습니다.\n" +
                "• 기준열이 없는 표는 '기준열 없음(같은 위치)'을 선택하면 행 번호 기준으로 비교하며, 행이 밀린 경우 건너뜁니다.");

            AddSectionCard(page, y, "순번 열 · 샘플값 · 수식 칸 자동 처리",
                "• 순번(1, 2, 3…) 열: 제출자마다 번호가 달라질 수 있어 자동으로 감지해 덮어쓰지 않습니다.\n" +
                "• 샘플값 행: 양식에 남아 있는 예시값(예: '박oo(6)', '010-0000-0000')이 포함된 행은 빈 칸 모드에서도 실제 수정값으로 교체합니다.\n" +
                "• 수식 칸: '수식 칸 보호'가 켜져 있으면 원본의 '=SUM(...)' 등 수식 셀을 절대 덮어쓰지 않습니다.");

            return page;
        }

        private TabPage BuildOptionsTab()
        {
            TabPage page = NewScrollTab("3. 옵션 · 충돌 규칙");
            int y = 12;

            y = AddSectionCard(page, y, "반영 방식 (빈 칸만 채우기 vs 변경값도 업데이트)",
                "• 빈 칸만 채우기 (기본): 원본의 빈 칸만 채우고 이미 값이 있는 칸은 유지합니다. 여러 기관 회신을 모을 때 권장합니다.\n" +
                "• 변경값도 업데이트: 원본에 이미 값이 있더라도 수정본과 다르면 새 값으로 갱신합니다.\n" +
                "  (단, 두 모드 모두 머리글·기준열·순번·수식 칸은 보호하며, 수정본의 빈 칸으로 원본 값을 지우거나 새 행을 추가하지 않습니다.)");

            y = AddSectionCard(page, y, "충돌 처리 규칙 (여러 수정본이 같은 칸에 다른 값을 보낼 때)",
                "• 마지막 파일 우선 (덮어쓰기): 목록에서 아래쪽에 있는 파일의 값으로 최종 반영합니다.\n" +
                "• 첫 번째 파일 우선 (최초값 보존): 먼저 반영된 수정본의 값을 유지하고 뒤 파일의 다른 값은 건너뜁니다.\n" +
                "• 사용자 선택 대화상자 (팝업): 충돌이 생길 때마다 기존 값과 새 값을 직접 비교해 선택합니다.");

            y = AddSectionCard(page, y, "비교 시트 · 비교 규칙 · 제외 열",
                "• 비교 시트: '(전체 시트 자동 인식)'을 두면 원본의 모든 시트를 수정본의 같은 이름/머리글 시트와 맞춰 취합합니다.\n" +
                "• 비교 규칙: '공백 무시'(띄어쓰기·줄바꿈 차이 무시), '대소문자 무시', '숫자 값 비교 · 허용 오차'(예: 1,000 = 1000)를 설정합니다.\n" +
                "• 제외 열: 수정본이 달라도 원본 값을 그대로 둘 열(예: 비고, 담당자)을 쉼표로 입력할 수 있습니다.");

            AddSectionCard(page, y, "음영 표시 · 변경 메모 · 보고서",
                "• 음영 표시 / 변경 메모: 새로 채워진 셀에 선택한 파스텔 색상 음영과 '어느 파일에서 언제 반영됐는지' 메모를 남깁니다.\n" +
                "• 변경 내역 보고서: 원본 폴더에 '원본이름_취합내역_날짜_시간.xlsx' 파일을 만들어 반영·보호·충돌·건너뜀 내역을 저장합니다.");

            return page;
        }

        private TabPage BuildTroubleshootTab()
        {
            TabPage page = NewScrollTab("4. 결과 · 복원 · 문제 해결");
            int y = 12;

            y = AddSectionCard(page, y, "취합 결과 대시보드 & 원본 초기화",
                "• 취합이 끝나면 요약 카드(채운 칸·원본 보호·충돌·원본에 없는 행·기준 불일치 행)와 파일별 결과 차트가 표시됩니다.\n" +
                "• [변경 내역 보고서 열기]를 누르면 셀 단위 상세 이력과 시트별 인식 결과를 엑셀로 바로 확인할 수 있습니다.\n" +
                "• [원본 메모 & 음영 일괄 제거]: 취합 때 표시된 음영과 메모만 골라서 제거합니다. (원본 기존 서식/메모는 보존)");

            y = AddBanner(page, y,
                "주의: DRM(문서보안) 파일 및 실행 중인 엑셀",
                "• 취합 중에는 숨겨진 Excel 인스턴스로 파일을 처리하므로, 작업 중인 원본/수정본 파일은 저장 후 닫고 실행하는 것이 안전합니다.\n" +
                "• 사내 DRM이 걸린 파일도 PC에 Excel이 설치되어 있으면 자동으로 열려 정상 취합됩니다.",
                true);

            AddSectionCard(page, y, "자주 발생하는 상황별 해결 방법",
                "• '기준 불일치 행' 또는 '원본에 없는 행'이 많이 뜰 때 → [기준파일 분석]에서 기준열(키 열)과 머리글 행이 올바른지 확인하세요.\n" +
                "• 병합된 머리글 때문에 빈 행 경고('키 열이 비어 있는 데이터 행')가 뜰 때 → '머리글 행'을 0(자동)으로 두면 병합 범위 끝까지 인식합니다.\n" +
                "• 취합 결과를 되돌리고 싶을 때 → 1번 카드의 [백업 복원] 버튼으로 취합 직전 백업본을 즉시 복구할 수 있습니다.");

            return page;
        }

        private static int AddBanner(Control parent, int y, string heading, string body, bool warn)
        {
            int w = 696;
            SoftPanel panel = new SoftPanel
            {
                Location = new Point(10, y),
                BorderRadius = 14,
                BackColor = warn ? ColWarnBg : ColPrimarySoft,
                BorderColor = warn ? ColWarnBorder : ColPrimaryBorder
            };
            Label lblH = new Label
            {
                Text = heading,
                Font = new Font("맑은 고딕", 9.5F, FontStyle.Bold),
                ForeColor = warn ? ColWarnText : ColPrimaryHover,
                BackColor = panel.BackColor,
                Location = new Point(16, 12),
                Size = new Size(w - 32, 20)
            };
            Size bodySize = MeasureWrapped(body, new Font("맑은 고딕", 8.8F), w - 32);
            Label lblB = new Label
            {
                Text = body,
                Font = new Font("맑은 고딕", 8.8F),
                ForeColor = warn ? ColorTranslator.FromHtml("#B45309") : ColText,
                BackColor = panel.BackColor,
                Location = new Point(16, 36),
                Size = new Size(w - 32, bodySize.Height + 4)
            };
            panel.Size = new Size(w, 48 + bodySize.Height);
            panel.Controls.AddRange(new Control[] { lblH, lblB });
            parent.Controls.Add(panel);
            return y + panel.Height + 10;
        }

        private static int AddSectionCard(Control parent, int y, string heading, string body)
        {
            int w = 696;
            SoftPanel card = new SoftPanel
            {
                Location = new Point(10, y),
                BorderRadius = 14,
                BackColor = ColSurface,
                BorderColor = ColBorder
            };
            Label lblH = new Label
            {
                Text = heading,
                Font = new Font("맑은 고딕", 9.5F, FontStyle.Bold),
                ForeColor = ColPrimary,
                BackColor = ColSurface,
                Location = new Point(16, 12),
                Size = new Size(w - 32, 20)
            };
            Font bodyFont = new Font("맑은 고딕", 8.8F);
            Size bodySize = MeasureWrapped(body, bodyFont, w - 32);
            Label lblB = new Label
            {
                Text = body,
                Font = bodyFont,
                ForeColor = ColText,
                BackColor = ColSurface,
                Location = new Point(16, 36),
                Size = new Size(w - 32, bodySize.Height + 6)
            };
            card.Size = new Size(w, 50 + bodySize.Height);
            card.Controls.AddRange(new Control[] { lblH, lblB });
            parent.Controls.Add(card);
            return y + card.Height + 10;
        }

        private static Size MeasureWrapped(string text, Font font, int maxWidth)
        {
            return TextRenderer.MeasureText(text, font, new Size(maxWidth, 0),
                TextFormatFlags.WordBreak | TextFormatFlags.TextBoxControl | TextFormatFlags.NoPrefix);
        }
    }
}
