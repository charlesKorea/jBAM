# JBAM 라이선스 (JLic) — Excel 입력 샘플 · 권한

발급기: `JLicManager.exe` (charlesKorea/JLic)  
검증: `JLic.Core` + `Lic\jlab.lic`  
JBAM 앱 코드: **`BAM`** (또는 AccessApps `AL` / `ALL` = 전 앱 허용)

## Excel 입력 샘플

열린 엑셀에 붙여 넣고 JLicManager를 실행하거나, CSV로 저장해 취합한다.

| MACAddress | UserName | AuthorizedGroup | AccessApps | ExpireDate |
|---|---|---|---|---|
| AA-BB-CC-DD-EE-FF | 홍길동 | SDS | BAM\|PT | 2026-12-31 |
| 11:22:33:44:55:66 | 김관리 | Admin | ALL | 2026-12-31 |
| 22-33-44-55-66-77 | 최전체 | SDS | AL | 2026-12-31 |
| CCDDEEFF0011 | 박협력 | 2차 | JP\|PT | 2026-06-30 |
| ff ee dd cc bb aa | 이SCS | SCS | SP\|BAM | *(비움=만료 없음)* |

한글 헤더도 동일하다.

| 맥주소 | 이름 | 권한 | 앱 | 만료일 |
|---|---|---|---|---|
| AA-BB-CC-DD-EE-FF | 홍길동 | SDS | BAM\|PT | 2026-12-31 |
| 11:22:33:44:55:66 | 김관리 | Admin | ALL | 2026-12-31 |

원본 템플릿: JLic 저장소 `Templates/license-users.csv`, `license-users.ko.csv`

### 열 의미 · 인정 헤더

| 의미 | 영문/한글 헤더 예 |
|------|-------------------|
| MAC | MACAddress, MAC, 맥주소 |
| 이름 | UserName, 이름 |
| 권한 | AuthorizedGroup, Group, 권한 |
| 앱 | AccessApps, Apps, 앱 |
| 만료 | ExpireDate, 만료일 |

- MAC: `-` `:` 공백 유무 무관. 가능하면 셀 서식 **텍스트**
- 앱 구분: `|` `/` `,` `;` (`BAM|PT`)
- 만료: `2026-12-31` 또는 `20261231`. 비우면 해당 사용자 만료 없음

## 권한 그룹 (AuthorizedGroup)

| 그룹 | 의미 | JBAM 사용 |
|------|------|-----------|
| **Admin** | 관리자 | 허용 |
| **SDS** | SDS | 허용 |
| **SCS** | SCS | 허용 |
| **2차** | 협력/2차 (PocTrace 등에서 기능 제한) | **거부** |

JBAM(`JBamLicense`)은 Admin / SDS / SCS 만 통과한다. `2차`는 MAC·앱이 맞아도 JBAM 실행 불가.

## 앱 코드 (AccessApps)

| 코드 | 의미 |
|------|------|
| **AL** | **전 앱 허용** (와일드카드) |
| **ALL** | **전 앱 허용** (와일드카드) |
| **BAM** | jBAM |
| JP | JPorter |
| SP | Scheduler.Platform |
| PT | PocTrace (Viewer/Web/철거/노즐) |

JBAM 통과: AccessApps에 **`BAM`** 이 있거나, **`AL` / `ALL`** 이 있으면 된다.

## JBAM 통과 조건 요약

1. `Lic\jlab.lic` 존재 + 서명 유효  
2. 이 PC MAC이 목록에 있음  
3. 사용자 만료일 미경과  
4. AccessApps에 `BAM` **또는** `AL`/`ALL`  
5. 권한 그룹이 Admin 또는 SDS 또는 SCS  

## 배포

```
JBAM.exe
JLic.Core.dll
Lic\jlab.lic
```

넣지 말 것: `JLicManager.exe`, `Keys\issuer.keys`
