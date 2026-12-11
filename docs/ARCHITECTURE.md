# JBAM Architecture

## 계층

| Layer | Path | Responsibility |
|-------|------|----------------|
| UI | `UI/Forms`, `UI/Controls` | WinForms 이벤트, MaterialSkin + Metro 컨트롤 (Krypton 제거) |
| Services | `Services/` | 검증, 차트 집계, FRM 연결, SQLite 결과 저장 |
| Models | `Models/` | FRM BIM 그룹 등 DTO |
| Core | `Core/` | `Define` 상수·도메인 타입 |
| Infrastructure | `Infrastructure/` | SQLite, Log, Excel/유틸 |

## Bunifu → MetroFramework

| 이전 | 이후 |
|------|------|
| `BunifuDataGridView` / `FastBunifuDGV` | `JBAM.UI.Controls.FastMetroGrid` (`MetroGrid`) |
| `BunifuRadialGauge` | `JBAM.UI.Controls.MetroRadialGauge` |
| Bunifu DLL HintPath / licenses.licx | 제거 |

## 서비스 경계

- `VerificationService`: CMP vs S5D 매칭
- `ChartService`: OK 결과 집계 + 게이지 바인딩
- `FrmLinkService`: FRM SQL 연결·사이트 코드
- `ResultRepository`: 검증 결과/원시 데이터 INSERT
- `JBamLicense` (`Services/License`): JLic.Core 로 `BAM` 앱·Admin/SDS/SCS 그룹 검증

`MainForm`은 UI 오케스트레이터로 유지하며, 위 서비스에 위임한다.

## 라이선스

| 항목 | 내용 |
|------|------|
| DLL | `lib/JLic.Core/JLic.Core.dll` |
| 파일 | `Lic\jlab.lic` (출력 폴더로 복사) |
| API | `LicenseApi.Verify("BAM", path)` |
| 그룹 | Admin, SDS, SCS |

## 리소스 용량

저장소가 무거웠던 주원인은 기능 코드가 아니라 `MainForm.resx` 에 임베드된 과대 이미지였다.

| 이전 | 조치 |
|------|------|
| `btnQuery` / `btnOneStopVerify` 아이콘 2400×2400 (~2.5MB×2) | 제거 (텍스트 버튼) |
| 상태 원 1658×1658 | 32×32 생성 이미지로 교체 |
| 미사용 `YeZiGongChangAoYeHei-2.ttf` (~1.8MB) | 삭제 |
| 중복 로고 ico/png | `Resources/app.ico`·`app.png` 하나로 통일 |
