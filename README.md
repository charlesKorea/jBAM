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

- **MetroFramework** (`MetroModernUI`): 버튼·그리드·방사형 게이지 대체
- MaterialSkin / Krypton: 기존 스킨 유지
- Bunifu 의존성 제거 완료
