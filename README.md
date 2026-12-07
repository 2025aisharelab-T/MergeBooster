# 머지부스터 (Merge Booster) v3.5

> **2026년 「말하는 대로, 바이브 코딩 페스타」 출품작**
> - **배포 형태**: `Local` (Windows 단일 실행 파일 `MergeBooster/MergeBooster.exe`)
> - **GitHub 저장소**: `https://github.com/2025aisharelab-T/MergeBooster`
> - **공모 영역**: AI를 활용한 행정혁신 · 업무 현장 문제 해결 실천 과제

여러 소속기관·부서에서 회신한 다수의 엑셀 수정본을 **원본 양식·기존 값·수식을 안전하게 보호**하면서 하나의 기준 엑셀 파일로 자동 취합하는 행정업무 지원 데스크톱 프로그램입니다.

---

## 1. 추진 배경 및 문제 인식

행정 현장에서는 비상연락망, 현황 조사, 시설·재난안전 점검표, 인사·교육 명단 등 공통 엑셀 양식을 수십 개 기관·부서에 배포한 뒤 회신 파일을 하나로 취합하는 업무가 빈번합니다. 그러나 실제 취합 과정에서는 다음과 같은 반복적 고충이 발생합니다.

| 현장 문제 | 기존 수작업·일반 도구의 한계 | 머지부스터의 해결 방식 |
| :--- | :--- | :--- |
| **행 밀림 · 양식 변형** | 회신 기관마다 제목 행 추가·삭제, 열 순서 변경, 순번 재부여로 복사·붙여넣기 시 엉뚱한 행에 덮어쓰기 발생 | 머리글 이름 기반 열 매칭 + 단독/조합 기준열 자동 탐지 + 순번 열 자동 보호 |
| **복잡한 병합 머리글** | `4~6행` 세로 병합이나 다단 병합 머리글(`2026년01월 > 계/남/여`)에서 데이터 시작 행을 오인 | Excel `MergeArea` 기반 `HeaderMergeMap`으로 병합 머리글 전체 블록 자동 인식 |
| **원본 값·수식 훼손** | 이미 입력된 원본 값이나 합계 수식(`=SUM`)을 실수로 덮어쓰거나, 예시값(`박oo(6)`)을 구분하지 못함 | 기본 **빈 칸만 채우기** 모드 + 수식 칸 보호 + 예시값(샘플 행) 자동 감지 교체 |
| **사내 DRM 보안 제약** | 기관 DRM 암호화 엑셀은 웹 도구·클라우드 AI·일반 Python 파서로 열 수 없음 | 로컬 PC에 설치된 Microsoft Excel COM과 직접 연동해 DRM 파일도 안전하게 처리 |
| **출처 추적 및 복구 부담** | 여러 기관이 같은 셀을 다르게 수정했을 때 충돌 파악·출처 추적·원복이 어려움 | 반영 전 미리보기 + 충돌 정책 3종 + 음영·출처 메모 + 변경 내역 보고서(`.xlsx`) + 자동 백업·복원 |

---

## 2. 핵심 기능

1. **양식 자동 인식 (`LayoutDetector` · `HeaderMergeMap`)**
   - 시트 상단 병합 영역을 분석해 제목 행을 건너뛰고, 세로·다단 병합 머리글을 하나의 머리글 블록으로 보호합니다.
   - 값이 고유한 단독 기준열 또는 인접 조합 기준열(예: `입주기관명 + 업무명`)을 자동 선택하며, 세로 병합된 앞쪽 기준열은 위쪽 값을 이어받아 매칭합니다.
2. **기준파일 사전 분석 대시보드 (`BaseDashboardDialog`)**
   - 취합 전 시트별 머리글, 열별 빈 칸 현황, 수식·샘플값, 기준열 중복/누락 여부를 점검하고 클릭 한 번으로 시트별 기준열·머리글 행을 지정할 수 있습니다.
3. **반영 전 미리보기 & 충돌 제어 (`PreviewDialog` · `ConflictDialog`)**
   - 원본에 쓰기 전에 변경 예정·충돌 셀을 엑셀 표/목록으로 미리 검토하고 개별 항목을 체크 해제해 제외할 수 있습니다.
   - 충돌 처리 규칙 3종(마지막 파일 우선 / 첫 번째 파일 우선 / 사용자 선택 팝업)을 지원합니다.
4. **취합 결과 대시보드 & 변경 내역 보고서 (`ResultDashboardDialog`)**
   - 5대 KPI 카드(채운 칸·원본 보호·충돌·원본에 없는 행·기준 불일치 행), 긴 파일명도 잘리지 않는 파일별 결과 차트, 셀 단위 변경 내역 보고서(`_취합내역_날짜_시간.xlsx`)를 제공합니다.
5. **안전장치 & 심플한 UX (`BackupManager` · `ExcelSession` · `ManualDialog`)**
   - 취합 직전 자동 백업(`_backup_날짜_시간.xlsx`, 최근 10개 로테이션) 및 원클릭 복원, 취합 음영·메모만 선택 제거.
   - 독립된 숨겨진 Excel 세션 + COM 30초 재시도 필터 + 반영 직전 4중 안전검증(`LiveCellRefusal`).
   - 드래그 앤 드롭, 수정본 순서 이동(`▲/▼`), 원본 중복 추가 방지, 세부 옵션·터미널 로그 접기/펼치기, 우측 상단 내장 `사용방법`(`F1`).

---

## 3. 로컬 실행 환경 및 설치·실행 방법

> 공고문 기준 **로컬(Local) 동작 프로그램**으로, 별도 설치 과정이나 추가 런타임·외부 DLL 설치 없이 단일 실행 파일만으로 바로 실행됩니다.

### 실행 환경 (필수 요구사항)
- **운영체제**: Windows 10 / 11 (64-bit)
- **런타임**: .NET Framework 4.x (Windows 기본 내장)
- **필수 프로그램**: Microsoft Excel (로컬 설치 버전, DRM 엑셀 연동에 사용)

### 설치 및 실행 방법
1. 저장소를 내려받거나(Clone / ZIP 다운로드) [MergeBooster/MergeBooster.exe](MergeBooster/MergeBooster.exe) 파일을 원하는 폴더에 복사합니다.
2. `MergeBooster.exe`를 더블클릭해 실행합니다. (로켓 아이콘·창 아이콘·내장 매뉴얼이 `.exe`에 모두 포함되어 있어 단일 파일만으로 정상 동작합니다.)

### 핵심 업무 흐름 실행 순서 (1분 시연 가이드)
1. **원본(기준) 파일 지정**: 1번 카드에 `[찾아보기...]` 또는 탐색기 드래그 앤 드롭으로 기준 엑셀 파일(`.xlsx`/`.xlsm`/`.xls`)을 지정합니다.
   - *(선택)* `[기준파일 분석]` 버튼을 눌러 시트별 머리글·기준열·빈 칸 현황을 사전 확인합니다.
2. **수정본 파일 추가**: 2번 카드에 `[파일 추가]` 또는 드래그 앤 드롭으로 각 부서·기관 회신 파일들을 추가합니다. 필요 시 `[▲ 위로]` / `[▼ 아래로]`로 취합 순서를 조정합니다.
3. **취합 실행 및 결과 확인**: 하단 `[선택한 수정본 파일(들) 순차 취합 실행]`을 클릭합니다.
   - `반영 전 미리보기` 창에서 변경 예정 셀을 확인하고 `[반영]`을 누릅니다.
   - 완료 후 `취합 결과` 대시보드에서 파일별·시트별 반영 결과를 확인하고 `[변경 내역 보고서 열기]`로 상세 이력을 점검합니다.
   - 필요 시 `[백업 복원]`으로 취합 직전 상태로 즉시 복구하거나 `[원본 메모 & 음영 일괄 제거]`로 표시를 정리할 수 있습니다.

---

## 4. 소스 빌드 및 자동화 테스트 (개발자용)

별도 Visual Studio 설치 없이 Windows 기본 내장 `csc.exe`(.NET Framework 4)로 바로 빌드 및 테스트할 수 있습니다.

```bat
:: 1) 단일 실행 파일 빌드 (MergeBooster.exe 및 MergeBooster\MergeBooster.exe 생성)
scripts\build_exe.bat

:: 2) 오프라인 단위·양식인식·원본보호·대시보드 테스트 (67건 통과, 실패 0건)
scripts\run_tests.bat offline
scripts\run_tests.bat dashboard

:: 3) UI 화면 렌더링 검증 (test_temp\test_temp\ui\*.png 생성)
scripts\run_tests.bat ui

:: 4) 제출용 PDF 매뉴얼 생성 (Microsoft Edge Headless 사용)
scripts\generate_manual_pdfs.bat
```

---

## 5. 폴더 구조 및 제출 문서

```text
MergeBooster/
  └── MergeBooster.exe                 # 무설치 배포용 단일 실행 파일 (v3.5.0.0)
src/cs/
  ├── AssemblyInfo.cs                  # 제품·버전 메타데이터 (v3.5.0.0)
  ├── Program.cs / MainForm.cs         # DPI 인식 진입점 및 심플 접기/펼치기 메인 UI
  ├── LayoutDetector.cs                # 병합 머리글(HeaderMergeMap)·기준열·순번·샘플값 자동 인식
  ├── ExcelDiffEngine.cs               # 메모리 사전 분석·충돌 제어·4중 안전 반영·보고서 생성
  ├── ExcelSession.cs                  # 독립 Excel 세션 생명주기 관리 및 COM 재시도 필터
  ├── BaseAnalyzer.cs                  # 기준파일 시트·열·키 품질 사전 프로파일링
  ├── BaseDashboardDialog.cs           # 기준파일 분석 대시보드 UI
  ├── PreviewDialog.cs                 # 반영 전 엑셀 표/목록 미리보기 및 개별 선택 UI
  ├── ResultDashboardDialog.cs         # 취합 결과 KPI·파일별 가독성 차트 대시보드 UI
  ├── BackupManager.cs                 # 자동 백업 생성·로테이션(최근 10개)·원클릭 복원
  └── ManualDialog.cs                  # 오프라인 4탭 내장 사용방법 창 (F1)
tests/                                 # 양식 인식·원본 보호·대시보드·UI 렌더링 자동화 테스트
scripts/                               # 빌드·테스트·PDF 매뉴얼 생성 배치 스크립트
docs/manuals/                          # 바이브 코딩 페스타 설명자료 및 사용자 매뉴얼 HTML/이미지
```

- **제출 설명자료 (4쪽 PDF)**: `MergeBooster_바이브코딩페스타_설명자료.pdf` (원본 HTML: [docs/manuals/vibe_festa_submission.html](docs/manuals/vibe_festa_submission.html))
- **사용자 매뉴얼**: [docs/manuals/quick_guide.html](docs/manuals/quick_guide.html), [docs/manuals/user_manual.html](docs/manuals/user_manual.html)
