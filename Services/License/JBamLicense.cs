using System;
using JLic;

namespace JBAM.Services.License
{
    /// <summary>
    /// JLic.Core 로 서명된 jlab.lic 를 검증한다.
    /// 예전 TripleDES 줄 단위 MAC 대조와 하드코딩 만료일은 쓰지 않는다.
    /// 앱 코드는 BAM. 그룹은 Admin, SDS, SCS 만 통과한다.
    /// 만료일은 파일 안 사용자 만료일이다.
    /// </summary>
    public static class JBamLicense
    {
        public const string AppCode = "BAM";

        public static bool AllowsGroup(string group)
        {
            return LicenseCatalog.HasGroup(group, "Admin", "SDS", "SCS");
        }

        public static LicenseResult VerifyAt(string licensePath)
        {
            try
            {
                LicenseResult lic = LicenseApi.Verify(AppCode, licensePath);
                if (lic == null)
                    return LicenseResult.Fail(LicenseErrorCode.FileInvalid, "라이선스 결과가 없습니다.");
                if (!lic.Success)
                    return lic;
                if (!AllowsGroup(lic.Group))
                {
                    return LicenseResult.Fail(LicenseErrorCode.AppDenied,
                        "이 그룹은 JBAM 을 사용할 수 없습니다. Admin, SDS, SCS 만 허용됩니다.");
                }
                return lic;
            }
            catch (Exception ex)
            {
                return LicenseResult.Fail(LicenseErrorCode.FileInvalid, ex.Message);
            }
        }

        public static LicenseResult VerifyDefault()
        {
            return VerifyAt(null);
        }
    }
}
