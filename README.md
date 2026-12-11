# JBAM

WinForms (.NET Framework 4.7.2) JBAM 프로젝트.

이 저장소는 `charlesKorea/jcs-codes-260718`의 `jBAM/01. Current Source Code`에서 분리·복사한 독립 소스입니다.

## 아키텍처

```
UI/                 화면·컨트롤 (MainForm, FastMetroGrid, MetroRadialGauge)
Services/           도메인 로직 (검증, 차트, FRM 연결, 결과 저장)
Models/             DTO / 엔티티
Core/               상수·공통 정의 (Define)
Infrastructure/     SQLite, 로그, Util(엑셀/헬퍼)
```

## UI 스택

- **MetroFramework** (`MetroModernUI`): 버튼·그리드·콤보·날짜·게이지
- MaterialSkin: 폼/카드 스킨
- Bunifu / Krypton 의존성 제거 완료

## 기동

- 라이선스 OK 이후 `InitializeComponent` 실패는 `Log\yyyyMMdd.log` / `Log\startup_error.log` 에 남는다.
- 실행 시 `Log` 폴더에서 **7일 이상** 된 `*.log` 를 삭제한다.
- 콤보/날짜는 MaterialForm 호환을 위해 표준 WinForms 컨트롤을 쓴다(Metro 버튼·그리드·게이지는 유지).

## 용량

기능 대비 저장소가 커 보였던 이유는 `MainForm.resx`에 임베드된 2400px 버튼 아이콘·과대 상태 이미지·미사용 폰트 때문이다.  
해당 리소스는 경량 대체/삭제했고, 앱 아이콘은 `Resources/app.ico` 만 유지한다.

## 라이선스 (JLic)

상세(Excel 샘플·권한): [`docs/LICENSE.ko.md`](docs/LICENSE.ko.md)


jsearchmk 와 동일하게 `JLic.Core` 로 `Lic\jlab.lic` 를 검증한다.

- 앱 코드: `BAM`
- 허용 그룹: Admin, SDS, SCS
- 만료일·MAC 은 파일/서명 기준으로 JLic 가 확인 (하드코딩 만료일·TripleDES 줄 단위 검증 제거)
- 배포 필수: `JBAM.exe` + `JLic.Core.dll` + `Lic\jlab.lic`
- 배포 금지: `JLicManager.exe`, `Keys\issuer.keys`
