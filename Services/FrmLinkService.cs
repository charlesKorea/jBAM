using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;
using MetroFramework;
using MaterialSkinTemplate;

namespace JBAM.Services
{
    /// <summary>
    /// FRM SQL Server 연결 및 사이트/프로젝트 코드 해석.
    /// </summary>
    public class FrmLinkService
    {
        private readonly Util _util;
        private readonly LogClass _log;
        private SqlConnection _conn;

        public SqlConnection Connection => _conn;

        public FrmLinkService(Util util, LogClass log)
        {
            _util = util;
            _log = log;
        }

        public bool TryConnect(IWin32Window owner, string dbName = "WEBDB", bool silent = false)
        {
            const string dbUrl = "109.156.31.172";
            const string dbId = "sdsadmin";
            const string dbPassword = "1qaz3edc4rfv%";

            string strconn = string.Format(
                " Data Source={0};" +
                "Initial Catalog={1};" +
                "Persist Security Info=false;Integrated Security=false;User ID={2};" +
                "Password={3};" +
                "enlist=true;Connection Timeout=1;" +
                "MultiSubnetFailover=True;Pooling=False;",
                dbUrl, dbName, dbId, dbPassword);

            try
            {
                _conn = new SqlConnection(strconn);
                _log.WriteLog($"[SQL] Try to access db...IP:{dbUrl} Name:{dbName} UserID:{dbId} Pwd:{dbPassword}");
                _conn.Open();
                _log.WriteLog($"[SQL] Connection State: {_conn.State}");

                if (_conn.State == ConnectionState.Open)
                    return true;

                if (!silent)
                {
                    MetroMessageBox.Show(owner,
                        "Can't access FRM DB Server, Please Check your DB Safer",
                        "DB Access Errror",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                }
                return false;
            }
            catch (Exception ex)
            {
                _log.WriteLog($"[SQL][Try Access] catch error {ex.Message}");
                if (!silent)
                {
                    MetroMessageBox.Show(owner,
                        "Can't access FRM DB Server, Please Check your DB Safer",
                        "DB Access Errror",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                }
                return false;
            }
        }

        public string GetDbName(string title)
        {
            if (_util.IsStringContains(title, "_TEN_")) return "A1";
            if (_util.IsStringContains(title, "P4-1")) return "P4-1";
            if (_util.IsStringContains(title, "P4-2")) return "P4-2";
            if (_util.IsStringContains(title, "P4-3")) return "P4-3";
            if (_util.IsStringContains(title, "P4-4")) return "P4-4";
            if (_util.IsStringContains(title, "NRD")) return "NRD";
            if (_util.IsStringContains(title, "C2")) return "C2";
            if (_util.IsStringContains(title, "C3")) return "C3";
            if (_util.IsStringContains(title, "C4")) return "C4";
            if (_util.IsStringContains(title, "C5")) return "C5";
            if (_util.IsStringContains(title, "X2-1")) return "X2";
            if (_util.IsStringContains(title, "X2-2")) return "X2_2";
            if (_util.IsStringContains(title, "M-PJT")) return "X1";
            return "ERROR";
        }

        public string GetProjectCode(string title)
        {
            if (_util.IsStringContains(title, "_TEN_")) return "A1";
            if (_util.IsStringContains(title, "P4-1")) return "P4-1";
            if (_util.IsStringContains(title, "P4-2")) return "P4-2";
            if (_util.IsStringContains(title, "P4-3")) return "P4-3";
            if (_util.IsStringContains(title, "P4-4")) return "P4-4";
            if (_util.IsStringContains(title, "NRD")) return "NRD";
            if (_util.IsStringContains(title, "C2")) return "C2";
            if (_util.IsStringContains(title, "C3")) return "C3";
            if (_util.IsStringContains(title, "C4")) return "C4";
            if (_util.IsStringContains(title, "C5")) return "C5";
            if (_util.IsStringContains(title, "X2-1")) return "X2";
            if (_util.IsStringContains(title, "X2-2")) return "X2-2";
            if (_util.IsStringContains(title, "M-PJT")) return "X1";
            return "ERROR";
        }

        public string GetKeyNameFromFileTitle(string title)
        {
            int nStartIndex = 0;

            if (_util.IsStringContains(title, "X2"))
                nStartIndex = title.LastIndexOf(@"X2") + 3;
            else if (_util.IsStringContains(title, "M-PJT"))
                nStartIndex = title.LastIndexOf(@"M-PJT");
            else if (_util.IsStringContains(title, "_TEN_"))
                nStartIndex = title.LastIndexOf(@"TEN");

            return nStartIndex != 0 ? title.Substring(nStartIndex) : title;
        }
    }
}
