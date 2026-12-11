using System;
using System.Linq;
using JLic;

namespace JBAM.Services.License
{
    /// <summary>
    /// JLic.Core 로 서명된 jlab.lic 를 검증한다.
    /// 예전 TripleDES 줄 단위 MAC 대조와 하드코딩 만료일은 쓰지 않는다.
    /// 앱: AccessApps 에 BAM 이 있거나, AL/ALL(전 앱 허용)이면 통과.
    /// 그룹은 Admin, SDS, SCS 만 통과한다.
    /// 만료일은 파일 안 사용자 만료일이다.
    /// </summary>
    public static class JBamLicense
    {
        public const string AppCode = "BAM";

        public static bool AllowsGroup(string group)
        {
            return LicenseCatalog.HasGroup(group, "Admin", "SDS", "SCS");
        }

        /// <summary>
        /// AccessApps 에 AL 또는 ALL 이 있으면 모든 앱 허용.
        /// 아니면 BAM 이 포함되어야 한다.
        /// </summary>
        public static bool AllowsApps(string[] apps)
        {
            if (apps == null || apps.Length == 0)
                return false;

            if (HasAllAppsGrant(apps))
                return true;

            return LicenseCatalog.HasAnyApp(apps, AppCode);
        }

        public static bool HasAllAppsGrant(string[] apps)
        {
            if (apps == null)
                return false;
            return apps.Any(a =>
                !string.IsNullOrWhiteSpace(a)
                && (a.Trim().Equals("AL", StringComparison.OrdinalIgnoreCase)
                    || a.Trim().Equals("ALL", StringComparison.OrdinalIgnoreCase)));
        }

        public static LicenseResult VerifyAt(string licensePath)
        {
            try
            {
                // 앱 코드는 Core 에 넘기지 않는다.
                // Core 의 BAM 전용 검사가 AL/ALL 전 앱 허용을 막기 때문이다.
                LicenseResult lic = LicenseApi.Verify(null, licensePath);
                if (lic == null)
                    return LicenseResult.Fail(LicenseErrorCode.FileInvalid, "라이선스 결과가 없습니다.");
                if (!lic.Success)
                    return lic;

                if (!AllowsApps(lic.Apps))
                {
                    return LicenseResult.Fail(LicenseErrorCode.AppDenied,
                        "이 앱(BAM)에 대한 권한이 없습니다. AccessApps 에 BAM 또는 AL/ALL 이 필요합니다.");
                }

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
