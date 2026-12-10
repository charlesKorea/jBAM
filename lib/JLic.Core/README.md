# JLic.Core.dll

JBAM 이 `Lic\jlab.lic` 를 검증할 때 쓰는 DLL이다. 복호화, HMAC, RSA 서명 확인만 있다. 발급기 개인키는 없다.

- jsearchmk `lib/JLic.Core` 와 동일한 배포본
- 검증 키 `Embedded/client.keys` 가 DLL 안에 들어 있다
- 배포: `JBAM.exe` + `JLic.Core.dll` + `Lic\jlab.lic`
- `JLicManager.exe` 와 `Keys\issuer.keys` 는 넣지 않는다
