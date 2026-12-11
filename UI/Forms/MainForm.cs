using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;

//For UI Skin
using MaterialSkin.Controls;
using MaterialSkin;
using System.Diagnostics;
using System.IO;
using DataTable = System.Data.DataTable;
using Application = System.Windows.Forms.Application;
using Font = System.Drawing.Font;
using JBAM.UI.Controls;
using JBAM.Services;
using JBAM.Models;

using System.Data.SQLite;
using System.Reflection;
using System.Globalization;
using MetroFramework;
using Microsoft.Office.Interop.Excel;
using System.Data.SqlClient;

using Dapper;
using System.Collections;
using static System.Windows.Forms.AxHost;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;

namespace MaterialSkinTemplate
{
    public partial class MainForm : MaterialForm
    {
        //전역변수 선인
        private MaterialSkinManager materialSkinManager;

        private Util util = new Util();
        private LogClass log;
        private SQLite sQLite = new SQLite();

        private List<InstanceRawData> queryResultInstanceList = new List<InstanceRawData>();

        public List<CheckFileData> m_checkFiles = new List<CheckFileData>();
        private List<ChartResultData> m_chartData = new List<ChartResultData>();

        public System.Globalization.CultureInfo specificCulture = System.Globalization.CultureInfo.GetCultureInfo("ko-KR");//("zh-CN");//("ko-KR");

        //For chart variables
        int sumOfTotalFiles = 0, sumOfTotalCount = 0, sumOfTotalChanged = 0, sumOfTotalMisMatched = 0, sumOfTotalInsChanged = 0, sumOfTotalConChanged = 0;
        double actualChanged = 0;

        private JLicenceUser lic = new JLicenceUser();

        private SqlConnection _conn;
        private FrmLinkService _frmLinkService;
        private VerificationService _verificationService;
        private ResultRepository _resultRepository;
        private readonly ChartService _chartService = new ChartService();

        /// <summary>라이선스·InitializeComponent 성공 시에만 true. false 면 Program 이 Run 하지 않는다.</summary>
        public bool IsStartupReady { get; private set; }

        public MainForm()
        {
            // 라이선스 OK 이후 Init 실패를 남기기 위해 UI 초기화 전에 로그를 연다.
            LogSet set = new LogSet();
            set.fWriteOn = true;
            set.fWriteTemp = true;
            set.LogPath = Application.StartupPath + "\\Log\\";
            log = new LogClass(set);
            log.WriteLog("[Startup] MainForm ctor begin");

            // 만료일·MAC·BAM 앱·그룹은 JLic.Core 가 jlab.lic 에서 검증한다.
            if (!util.GetLicenseVerifiedUser(null, out lic))
            {
                string detail = string.IsNullOrEmpty(util.LastLicenseError)
                    ? "Not Valid License! Please contact comi.jang@samsung.com"
                    : util.LastLicenseError;
                log.WriteLog("[Startup] license failed: " + detail);
                util.PopUp_Error(detail);
                IsStartupReady = false;
                return;
            }

            log.WriteLog("[Startup] license ok user=" + lic.UserName + " group=" + lic.AuthorizedGroup);

            try
            {
                log.WriteLog("[Startup] InitializeComponent begin");
                InitializeComponent();
                log.WriteLog("[Startup] InitializeComponent ok");
            }
            catch (Exception ex)
            {
                log.WriteLog("[Startup] InitializeComponent FAILED: " + ex);
                util.PopUp_Error("화면 초기화 실패 (WinForms/컨트롤):\n" + ex.Message + "\n\nLog 폴더를 확인하세요.");
                IsStartupReady = false;
                return;
            }

            try
            {
                //Mateial Skin 설정
                materialSkinManager = MaterialSkinManager.Instance;
                materialSkinManager.EnforceBackcolorOnAllComponents = false;
                materialSkinManager.AddFormToManage(this);
                materialSkinManager.Theme = MaterialSkinManager.Themes.DARK;
                materialSkinManager.ColorScheme = new ColorScheme(Primary.Teal500,
                    Primary.Indigo400,
                    Primary.Indigo500,
                    Accent.Pink200,
                    TextShade.WHITE);
                log.WriteLog("[Startup] MaterialSkin ok");

                _frmLinkService = new FrmLinkService(util, log);
                _verificationService = new VerificationService(
                    IsMatched,
                    IsMatchedLN,
                    util.IsStringContains,
                    msg => log.WriteLog(msg),
                    util.PopUp_Error);
                _resultRepository = new ResultRepository(
                    sQLite,
                    util,
                    msg => log.WriteLog(msg),
                    util.PopUp_Error);

                // Metro grid font
                dgvResult.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 10, FontStyle.Regular);
                dgvResult.DefaultCellStyle.Font = new Font("Segoe UI", 10, FontStyle.Regular);

                lbBuild.Text = $"Build Version {DateTime.Now.ToShortDateString()} jLabs Samsung SDS 2025";

                DateTime current = DateTime.Now;
                var greeting = "你好";
                if (current.Hour > 6 && current.Hour < 12) greeting = "早上好！";
                else if (current.Hour >= 12 && current.Hour < 13) greeting = "中午好！";
                else greeting = "下午好！";

                lbGreeting.Text = $"{greeting} {lic.UserName}  님";

                var isFRMOn = IsLinkSuccess("WEBDB", true);
                ControlCirclePictureVisibilities(isFRMOn);
                radioFRMGo.Checked = isFRMOn;
                radioExcelGo.Checked = !isFRMOn;

                IsStartupReady = true;
                log.WriteLog("[Startup] MainForm ready");
            }
            catch (Exception ex)
            {
                log.WriteLog("[Startup] post-init FAILED: " + ex);
                util.PopUp_Error("기동 후처리 실패:\n" + ex.Message);
                IsStartupReady = false;
            }
        }

        #region FRM Data Link 관련 함수

        private void ControlCirclePictureVisibilities(bool isOn)
        {
            if (isOn)
            {
                pictureBoxGreenCircle.Visible = true;
                pictureBoxRedCircle.Visible = false;
            }
            else
            {
                pictureBoxGreenCircle.Visible = false;
                pictureBoxRedCircle.Visible = true;
            }
        }

        private bool IsLinkSuccess(string DBName = "WEBDB", bool fInit = false)
        {
            bool ok = _frmLinkService.TryConnect(this, DBName, fInit);
            _conn = _frmLinkService.Connection;
            return ok;
        }

        private string GetFRMDBName(string title) => _frmLinkService.GetDbName(title);

        private string GetFRMProjectCode(string title) => _frmLinkService.GetProjectCode(title);

        private string GetKeyNameFromFileTitle(string title) => _frmLinkService.GetKeyNameFromFileTitle(title);

        private void GetFRMBIMGroupData(CheckFileData file)
        {
            //1. 5D 노즐 데이터 수집
            var frmConfiguraitonItems = new List<FRM_BIM_GROUP_DATA>();

            //서안 FRM DBName은 project별로 나누어야 한다
            if (!IsLinkSuccess(GetFRMDBName(file.filename)))
            {
                MetroMessageBox.Show(this, "Can't access FRM DB Server, Please Check your DB Safer", "DB Access Errror", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            //24.08.29
            //P4-1_SUSLO_PXX_12F-0_Central_1로는 검색이 안되므로 length 조정이 필요
            //var fileKeyName = GetKeyNameFromFileTitle(file.filename);
            var bimGroupName = file.filekey.Substring(0, file.filekey.Length - 5);
            string target = "_central";
            int targetIndex = file.filekey.IndexOf(target, 0, StringComparison.OrdinalIgnoreCase);
            if (targetIndex != -1) // _central이 존재하는 경우
                bimGroupName = file.filekey.Substring(0, targetIndex);
            bimGroupName = util.GetBIMFileKey(file.filename, true);
            log.WriteLog($"[FRM LINK] bim group key 이름 추출 값 : {bimGroupName} FromUTIL: {util.GetBIMFileKey(file.filename, true)} ");


            // PXX 25.08.15 : test 성공
            // AFF 


            //공통 query 관련 변수
            DataSet ds = new DataSet();
            string query = "";
            //24.12.23
            var capaValidation = "";
            if (!util.IsStringContains(file.filename, "capa"))
                capaValidation = " and name NOT like '%capa%' ";

            //인스턴스는 무조건 있어야 하므로 인스턴스부터 확인
            //instance report 용 쿼리 
            query = $@" SELECT data. bimgroupname as BIMGroupName,
                               case
                                   when bimid is null or bimid = ''
                                   then data.revitId
                                   else bimid
                               end as InstanceID,
                               case
                                    when bimid is null or bimid = ''
                                    then 
                                       CASE 
                                            WHEN data.prop LIKE '%ID|||%' THEN
                                                CASE 
                                                    WHEN CHARINDEX('|||', Prop, CHARINDEX('ID|||', Prop) + 5) > 0 THEN
                                                        SUBSTRING(Prop, 
                                                                 CHARINDEX('ID|||', Prop) + 5, 
                                                                 CHARINDEX('|||', Prop, CHARINDEX('ID|||', Prop) + 5) - CHARINDEX('ID|||', Prop) - 5)
                                                    ELSE
                                                        SUBSTRING(Prop, CHARINDEX('ID|||', Prop) + 5, LEN(Prop))
                                                END
                                            ELSE NULL
                                        END
                                    else bimid        
                               end as BIMID,
                               data.instancename as InstanceName,
                               data.tag as Tag,
                               case when data.lateralnum ='' then null else data.lateralnum end as LateralNumber,
                               data.x as X, data.y as Y, data.z as Z
                               from    
                                    (select confdata.name as bimgroupname, webdb.webdev5d.GetDotNetHashCode(o.instanceid) as revitId, o.bimid as bimid,  o.instanceid as instanceid,  o.name as instancename, dpi.serializedproperties as prop, o.tag as tag ,
                                    round(o.px*1000,2,-1) as x, round(o.pz*1000,2,-1) as y , round(o.py*1000,2,-1) as z , o.lateralnumber as lateralnum, o.idx
                                    from objectinstancelog o, objectlog ol, dynamicpropertiesInstancelog dpi,
                                        (select configurationid, name from configurationlog where name like '%{bimGroupName}%'
                                        {capaValidation}
		                                and operationtype <2) confdata,
                                        configurationitemlog cfi
                                        where o.instanceid = cfi.objectid
                                        and o.OBJECTID = ol.OBJECTID    
                                        and o.instanceid = dpi.ownerid
                                        and cfi.configurationid = confdata.configurationid
                                        and o.operationtype < 2
                                        and ol.operationtype < 2
                                        and cfi.operationtype <2
                                        and dpi.operationtype <2
                                    ) data
                              order by 1,2";

            log.WriteLog(query);
            IEnumerable<FRM_BIM_GROUP_DATA> ServerData = _conn.Query<FRM_BIM_GROUP_DATA>(query);
            if (ServerData == null || ServerData.Count() == 0)
            {
                log.WriteLog("No Instance Data"); 
                MetroMessageBox.Show(this, $"No 5D Group data in FRM! {bimGroupName}", "No Group Data Error", MessageBoxButtons.OK, MessageBoxIcon.Error);                
                return;
            }
            frmConfiguraitonItems = ServerData.ToList();

            //log.WriteLog($"Get FRM Instance Query Data  {ServerData.Count()} EA : {frmConfiguraitonItems.Count} EA");

            //데이터 간 맵핑
            var configForInstances = new MappingConfig<FRM_BIM_GROUP_DATA, InstanceRawData>()
                .Map(frm => frm.InstanceID, ir => ir.instanceId)
                .Map(frm => frm.BIMID, ir => ir.originalRevitID)
                .Map(frm => frm.InstanceName, ir => ir.instanceName)
                .Map(frm => frm.LateralNumber, ir => ir.ln)
                .Map(frm => frm.Tag, ir => ir.tag);
            file.s5dInstanceSet = frmConfiguraitonItems.Map(configForInstances);
            log.WriteLog($"Get Instance Data : {file.s5dInstanceSet.Count} EA");

            //날 배관도 포함해야 한다
            query = $@" SELECT data. bimgroupname as BIMGroupName,
                               case
                                   when bimid is null OR bimid = ''
                                   then data.revitId
                                   else bimid
                               end as InstanceID,
                               case
                                    when bimid is null OR bimid = ''
                                    then 
                                       CASE 
                                            WHEN data.prop LIKE '%ID|||%' THEN
                                                CASE 
                                                    WHEN CHARINDEX('|||', Prop, CHARINDEX('ID|||', Prop) + 5) > 0 THEN
                                                        SUBSTRING(Prop, 
                                                                 CHARINDEX('ID|||', Prop) + 5, 
                                                                 CHARINDEX('|||', Prop, CHARINDEX('ID|||', Prop) + 5) - CHARINDEX('ID|||', Prop) - 5)
                                                    ELSE
                                                        SUBSTRING(Prop, CHARINDEX('ID|||', Prop) + 5, LEN(Prop))
                                                END
                                            ELSE NULL
                                        END
                                    else bimid        
                               end as BIMID,
                               case when data.lateralnum ='' then null else data.lateralnum end as LateralNumber,
                               data.x as X, data.y as Y, data.z as Z
                               from    
                                    (select confdata.name as bimgroupname, webdb.webdev5d.GetDotNetHashCode(p.pipeid) as revitId, p.bimid as bimid, dpi.serializedproperties as prop,
                                    round(p.px*1000,2,-1) as x, round(p.pz*1000,2,-1) as y , round(p.py*1000,2,-1) as z, p.lateralnumber as lateralnum
                                    from dynamicpropertiesInstancelog dpi, pipelog p,
                                        (select configurationid, name from configurationlog where name like '%{bimGroupName}%'
                                        {capaValidation}
		                                and operationtype <2) confdata,
                                        configurationitemlog cfi
                                        where 
                                        cfi.configurationid = confdata.configurationid
                                        and cfi.operationtype <2
                                        and dpi.operationtype <2
                                        and p.operationtype <2
                                        and p.pipeid = cfi.objectid
                                        --and cfi.itemtype = 22 (22날배관, 24덕트)
                                        and p.pipeid = dpi.ownerid
                                        --and dpi.serializedproperties like '%ID|||%'
                                    ) data
                              order by 3,2";

            log.WriteLog(query);
            ServerData = _conn.Query<FRM_BIM_GROUP_DATA>(query);
            var frmConfiguraitonPipeItems = ServerData.ToList();
            log.WriteLog($"Get FRM Instance 날배관 Query Data  {ServerData.Count()} EA ");

            //데이터 간 맵핑
            var configForPipes = new MappingConfig<FRM_BIM_GROUP_DATA, InstanceRawData>()
                .Map(frm => frm.InstanceID, ir => ir.instanceId)
                .Map(frm => frm.BIMID, ir => ir.originalRevitID)
                .Map(frm => frm.LateralNumber, ir => ir.ln);
            var pipeList = frmConfiguraitonPipeItems.Map(configForPipes);

            file.s5dInstanceSet.AddRange(pipeList);

            log.WriteLog($"Get 날배관 이후의 Instance Data : {file.s5dInstanceSet.Count} EA");

            //커넥터가 있는 bim 공종만 커넥터 쪽 쿼리한다
            if (file.cmpConAdd + file.cmpConDel + file.cmpConMod > 0) //connector 변화가 있는 경우
            {
                query = $@" SELECT data. bimgroupname as BIMGroupName,
                               case
                                   when bimid is null
                                   then data.revitId
                                   else bimid
                               end as InstanceID,
                               CASE 
                                   WHEN bimid is null
                                   THEN CAST(SUBSTRING(data.idx, 1, CHARINDEX('(', data.idx) - 1) as nvarchar)
                                        + CASE WHEN ISNUMERIC(RIGHT(cpi.bimdesigninfo, 3)) = 1 THEN RIGHT(cpi.bimdesigninfo, 3) ELSE '000' END
                                   ELSE CONCAT(data.bimid, 
                                        CASE WHEN ISNUMERIC(RIGHT(cpi.bimdesigninfo, 3)) = 1 THEN RIGHT(cpi.bimdesigninfo, 3) ELSE '000' END)
                               END AS NozzleUniqueID,
                               CASE WHEN ISNUMERIC(RIGHT(cpi.bimdesigninfo, 3)) = 1 THEN RIGHT(cpi.bimdesigninfo, 3) ELSE '000' END AS NozzleNo,                              
                               cpi.instanceid as ConnectorGUID,
                               data.bimid as BIMID ,
                               data.idx as S5DID,
                               data.instancename as InstanceName,
	                           cpi.TAG as ConnectorTag,
                               data.tag as Tag,
                               case when data.lateralnum ='' then null else data.lateralnum end as LateralNumber,
                               case when cpi.bimdesigninfo is null then '' else cpi.bimdesigninfo end as BDI,
                               data.INFORMATION,
                               data.x as X, data.y as Y, data.z as Z
                               from    
                                    (select confdata.name as bimgroupname, webdb.webdev5d.GetDotNetHashCode(o.instanceid) as revitId, o.bimid as bimid,  o.instanceid as instanceid,  o.name as instancename, o.tag as tag ,
                                    round(o.px*1000,2,-1) as x, round(o.pz*1000,2,-1) as y , round(o.py*1000,2,-1) as z , o.lateralnumber as lateralnum, o.idx, cp.INFORMATION, cp.POINTID
                                    from objectinstancelog o, objectlog ol, connectionpointlog cp,
                                        (select configurationid, name from configurationlog where name like '%{bimGroupName}%'
                                        {capaValidation}
		                                and operationtype <2) confdata,
                                        configurationitemlog cfi
                                        where o.instanceid =cfi.objectid
                                        and o.OBJECTID = ol.OBJECTID
                                        and o.OBJECTID = cp.OBJECTID            
                                        and cfi.configurationid = confdata.configurationid
                                        and o.operationtype < 2
                                        and ol.operationtype < 2
                                        and cp.operationtype < 2
                                        and cfi.operationtype <2
	                                    and o.name like '%nozzle%'
                                        and cp.INFORMATION = 'nozzle'
                                    ) data
                              left outer join CONNECTIONPOINTINSTANCELOG cpi
                                    on data.instanceid=cpi.ownerid
                                    and data.POINTID = cpi.POCID
                                    and cpi.tag <>''
                                    and cpi.OPERATIONTYPE <2
                                    --and ISNUMERIC(RIGHT(cpi.bimdesigninfo, 3)) = 1
                              order by 1,2";

                log.WriteLog(query);

                ServerData = _conn.Query<FRM_BIM_GROUP_DATA>(query);

                //Nozzle Data 추출 => Connector Report
                // 번호 없음/000·UniqueID 비숫자 행은 매핑에서 제외 (jSearchmk FrmNozzleValidity 와 동일한 방어)
                var frmConfiguraitonConnectorsItems = (ServerData ?? Enumerable.Empty<FRM_BIM_GROUP_DATA>())
                    .Where(IsValidFrmNozzleForMapping)
                    .ToList();
                int skippedNozzles = (ServerData?.Count() ?? 0) - frmConfiguraitonConnectorsItems.Count;
                if (skippedNozzles > 0)
                    log.WriteLog($"[FRM LINK] skipped invalid nozzles: {skippedNozzles} EA (NozzleNo 000/empty or non-numeric UniqueID)");

                //데이터 간 맵핑 — string→long 은 안전 변환 사용 (18149357ort FormatException 방지)
                var configForConnecots = new MappingConfig<FRM_BIM_GROUP_DATA, ConnectorRawData>()
                    .MapStringToLong(frm => frm.InstanceID, cr => cr.instanceId)
                    .MapStringToLong(frm => frm.NozzleUniqueID, cr => cr.uniqueID)
                    .Map(frm => frm.NozzleNo, cr => cr.nozzleNum, ParseNozzleNoSafe)
                    .Map(frm => frm.BDI, cr => cr.bdi);
                file.s5dConnectorSet = frmConfiguraitonConnectorsItems.Map(configForConnecots);
                log.WriteLog($"Get Connector Data : {file.s5dConnectorSet.Count} EA");
            }            
        }

        private static bool IsValidFrmNozzleForMapping(FRM_BIM_GROUP_DATA row)
        {
            if (row == null) return false;
            string no = row.NozzleNo == null ? string.Empty : row.NozzleNo.Trim();
            if (string.IsNullOrEmpty(no) || no == "000") return false;
            if (!long.TryParse(row.NozzleUniqueID, out long uid) || uid <= 0) return false;
            if (!long.TryParse(row.InstanceID, out long iid) || iid <= 0) return false;
            return true;
        }

        private static int ParseNozzleNoSafe(string nozzleNo)
        {
            if (string.IsNullOrWhiteSpace(nozzleNo)) return 0;
            return int.TryParse(nozzleNo.Trim(), out int n) ? n : 0;
        }

        #endregion

        private void TabControl_SelectedIndexChanged(object sender, EventArgs e)
        {
            //tcMenu.SelectedIndex 0부터 시작, 이 값으로 tab 변경을 파악
            switch (TabControl.SelectedIndex)
            {
                case Define.MENU_INPUT: { } break;
                case Define.MENU_CHART:
                    {
                        LoadChartData(Define.ALL);

                        if (m_chartData.Count > 0)
                        {
                            LoadCount();
                            DrawChart();
                            DrawDropDownList(ddPjt);
                        }
                        else
                        {
                            util.PopUp_Error("No Data!");
                        }
                    }
                    break;
                case Define.MENU_QUERY: 
                    {
                        QueryDrawDropDownList();
                    } 
                    break;
                case Define.MENU_SETTING: 
                    {
                        //btnSyncEDMBIMCount.Visible = false;
                    } break;
                case Define.MENU_FILEQUERY: 
                    {
                        LoadChartData(Define.ALL);

                        lbFileQueryGuide.Text = "▼ If you double click On 'filekey', then you can download raw data as excel file";

                        if (m_chartData.Count > 0)
                        {
                            LoadCount();
                            DrawDataGridView();
                            DrawDropDownList(ddFileQueryLine);
                        }
                        else
                        {
                            util.PopUp_Error("No Data!");
                        }
                    } 
                    break;
            }
        }

        private void DrawDataGridView()
        {
            DataTable dataTable = new DataTable();

            #region Make Header Columns
            dataTable.Columns.AddRange(MakeDataTableHeader(Define.FileQueryHeader));
            #endregion

            #region Make Body Rows
            int index = 1;
            foreach (var x in m_chartData)
            {
                if (!string.IsNullOrEmpty(x.pjt))
                    dataTable.Rows.Add(index++, x.pjt, x.filekey, x.changedPer, x.totalCount, x.totalChanged, x.totalMismatched, x.instanceChanged, x.conncetorChanged, x.result, x.updateDate);
            }
            #endregion

            dgvFileQuery.DataSource = dataTable;

            lbGreeting.Text = $"Rows: {dataTable.Rows.Count}";
        }

        #region Varify Data Page

        #region Button Click Actions

        private void btnCMP_Click(object sender, EventArgs e)
        {
            Stopwatch sw = new Stopwatch();

            if (SwCmpFileLoadDump.Checked)
            {
                util.OpenExcelFolderDialog(System.Windows.Forms.Application.StartupPath, out string folderpath);

                sw.Start();

                Cursor.Current = Cursors.WaitCursor;

                //설정 폴더 내 모든 CompareResult 엑셀 파일명
                string[] excelFiles = Directory.GetFiles(folderpath + "\\", "*CompareResult*.*")
                    .Where(file => (file.ToLower().EndsWith("xls") || file.ToLower().EndsWith("xlsx"))
                        && !file.ToLower().Contains("$")
                        && !file.ToUpperInvariant().Contains("(TOTAL)")
                        && !file.ToUpperInvariant().Contains("_TOTAL"))
                    .ToArray();

                //속도 개선
                Parallel.ForEach(excelFiles, (path) =>
                {
                    ReadCompareResult(path, Path.GetFileName(path));
                });

                log.WriteLog($"Parallel.ForEach TIME {sw.Elapsed.TotalSeconds} with {excelFiles.Length} files");

                Cursor.Current = Cursors.Default;
            }
            else
            {
                util.OpenExcelFileDialog(out string filepath, out string filename, Application.StartupPath);

                sw.Start();

                Cursor.Current = Cursors.WaitCursor;

                ReadCompareResult(filepath, filename);

                Cursor.Current = Cursors.Default;
            }

            if (m_checkFiles.Count > 0)
            {
                lbLog.Text = $"Completed of reading compare result file within {util.SetRoundDoube(sw.Elapsed.TotalSeconds)} sec";
                UpdateDgvAfterReadCmpFile(m_checkFiles);
            }
        }

        private void btnINS_Click(object sender, EventArgs e)
        {
            Stopwatch sw = new Stopwatch();
            int length = 0;
            if (SwCmpFileLoadDump.Checked)
            {
                util.OpenExcelFolderDialog(Application.StartupPath, out string folderpath);

                sw.Start(); Cursor.Current = Cursors.WaitCursor;

                //설정 폴더 내 모든 CompareResult 엑셀 파일명
                string[] excelFiles = Directory.GetFiles(folderpath + "\\", "*instance report*.*").Where(file => (file.ToLower().EndsWith("xls") || file.ToLower().EndsWith("xlsx")) &&
                !file.ToLower().Contains("$")).ToArray();

                length = excelFiles.Length;

                //여기서 엑셀이 아닌 파일은 걸러짐
                foreach (string path in excelFiles)
                {
                    //백업 혹은 JEX로 결과물이 나온 파일은 제외
                    if (util.IsStringContains(path, "~$") || util.IsStringContains(path, "CompareResult") || util.IsStringContains(path, "connector"))
                        continue;

                    ReadIR(path, Path.GetFileName(path));
                }

                Cursor.Current = Cursors.Default;
            }
            else
            {
                util.OpenExcelFileDialog(out string filepath, out string filename, Application.StartupPath);

                sw.Start(); Cursor.Current = Cursors.WaitCursor;

                ReadIR(filepath, filename);

                length = 1;

                Cursor.Current = Cursors.Default;
            }

            if (length > 0)
            {
                lbLog.Text = $"Completed of reading s5d Instance report file within {util.SetRoundDoube(sw.Elapsed.TotalSeconds)} sec";
            }
        }

        private void btnCON_Click(object sender, EventArgs e)
        {
            Stopwatch sw = new Stopwatch();
            int length = 0;

            if (SwCmpFileLoadDump.Checked)
            {
                util.OpenExcelFolderDialog(Application.StartupPath, out string folderpath);

                sw.Start(); Cursor.Current = Cursors.WaitCursor;

                //설정 폴더 내 모든 CompareResult 엑셀 파일명
                string[] excelFiles = Directory.GetFiles(folderpath + "\\", "*Connector report*.*").Where(file => (file.ToLower().EndsWith("xls") || file.ToLower().EndsWith("xlsx")) &&
                !file.ToLower().Contains("$")).ToArray();

                length = excelFiles.Length;

                //여기서 엑셀이 아닌 파일은 걸러짐
                foreach (string path in excelFiles)
                {
                    //백업 혹은 JEX로 결과물이 나온 파일은 제외
                    if (util.IsStringContains(path, "~$") || util.IsStringContains(path, "CompareResult") || util.IsStringContains(path, "instance"))
                        continue;

                    ReadCR(path, Path.GetFileName(path));
                }

                Cursor.Current = Cursors.Default;
            }
            else
            {
                util.OpenExcelFileDialog(out string filepath, out string filename, Application.StartupPath);

                sw.Start();

                Cursor.Current = Cursors.WaitCursor;

                ReadCR(filepath, filename);

                length = 1;

                Cursor.Current = Cursors.Default;
            }

            if (length > 0)
            {
                lbLog.Text = $"Completed of reading s5d Connector report file within {util.SetRoundDoube(sw.Elapsed.TotalSeconds)} sec";
            }
        }

        private void btnVerify_Click(object sender, EventArgs e)
        {
            if (m_checkFiles.Count == 0)
            {
                util.PopUp_Error("Should read compare result file FIRST!");
                return;
            }

            foreach (var d in m_checkFiles)
            {
                if (!d.fCheckEndFlag)
                {
                    if (!VerifyData(d))
                    {
                        util.PopUp_Error("Should read instance or connector file FIRST!");
                        return;
                    }

                    d.fCheckEndFlag = true;
                }
            }

            UpdateDgvAfterVerify(m_checkFiles);

            UpdateListViewForNG(m_checkFiles);

            //내가 할 때는 test 목적이니 db 업데이트 무시
            if (!lic.AuthorizedGroup.Equals("Admin"))
            {
                DB_UpdateResultData(m_checkFiles);

                DB_InsertRawData(m_checkFiles);
            }
            else
            {
                MetroMessageBox.Show(this, "test 데이터는 db 업데이트 없음");
            }

            MetroMessageBox.Show(this, "业务完成！");
        }

        #endregion

        #region Read Excel Data Process

        private int FindCmpCol(SheetReadData srd, params string[] names)
        {
            if (srd?.str_load_values == null || srd.validColumIndex?.ValidIndexList == null)
                return -1;

            int colCount = srd.validColumIndex.ValidIndexList.Count;
            for (int i = 0; i < colCount; i++)
            {
                string header = srd.str_load_values[0, i];
                if (string.IsNullOrEmpty(header)) continue;
                foreach (string name in names)
                {
                    if (string.IsNullOrEmpty(name)) continue;
                    if (header.Equals(name, StringComparison.OrdinalIgnoreCase))
                        return i;
                }
            }
            return -1;
        }

        private static string CmpCell(SheetReadData srd, int row, int col)
        {
            if (col < 0 || srd?.str_load_values == null) return string.Empty;
            if (row < 0 || row >= srd.str_load_values.GetLength(0)) return string.Empty;
            if (col >= srd.str_load_values.GetLength(1)) return string.Empty;
            return srd.str_load_values[row, col] ?? string.Empty;
        }

        private List<ConnectorRawData> CmpSrd2ConList(SheetReadData srd, string[] header, string state)
        {
            var list = new List<ConnectorRawData>();

            // 신형 Smart Lib 열이 끼어 있어도 헤더 이름으로 찾도록 CmpDetailConHeaders 사용
            string[] readHeaders = Define.MOD.Equals(state) ? Define.CmpDetailConHeaders : header;

            if (util.SetValidSheetHeaders(srd, readHeaders) &&
                util.FindValidColumnIndex(srd) &&
                util.CastObject2String(srd))
            {
                int idxId = FindCmpCol(srd, Define.INSTANCE_ID);
                int idxName = FindCmpCol(srd, Define.INSTANCE_NAME);
                int idxDia = FindCmpCol(srd, Define.DIAMETER);
                int idxBdi = FindCmpCol(srd, Define.BIM_NOZ_BDI);
                int idxInfo = FindCmpCol(srd, Define.BIM_NOZ_INFO);

                if (idxId < 0)
                {
                    log.WriteLog("[CmpSrd2ConList] Instance Id column not found");
                    return list;
                }

                int maxRow = srd.nValidMaxRow > 1 ? srd.nValidMaxRow : srd.str_load_values.GetLength(0);
                for (int i = 1; i < maxRow; i++)
                {
                    if (!long.TryParse(CmpCell(srd, i, idxId), out long id) || id <= 0)
                        continue;

                    if (Define.MOD.Equals(state))
                    {
                        list.Add(new ConnectorRawData(id, CmpCell(srd, i, idxName), state,
                            util.Convert5DMM2Int(CmpCell(srd, i, idxDia)),
                            CmpCell(srd, i, idxBdi),
                            CmpCell(srd, i, idxInfo)));
                    }
                    else
                    {
                        list.Add(new ConnectorRawData(id, CmpCell(srd, i, idxName), state));
                    }
                }
            }

            return list;
        }

        private List<InstanceRawData> CmpSrd2InsList(SheetReadData srd, string[] header, string state)
        {
            var list = new List<InstanceRawData>();

            // 신형 시트는 Outfit이 XYZ보다 앞에 올 수 있어 고정 인덱스 대신 헤더 매칭
            string[] readHeaders = Define.MOD.Equals(state) ? Define.CmpDetailInsHeaders : header;

            if (util.SetValidSheetHeaders(srd, readHeaders) &&
                util.FindValidColumnIndex(srd) &&
                util.CastObject2String(srd))
            {
                int idxId = FindCmpCol(srd, Define.INSTANCE_ID);
                int idxName = FindCmpCol(srd, Define.INSTANCE_NAME);
                int idxX = FindCmpCol(srd, Define.COORDINATE_X, Define.OLD_COORDINATE_X);
                int idxY = FindCmpCol(srd, Define.COORDINATE_Y, Define.OLD_COORDINATE_Y);
                int idxZ = FindCmpCol(srd, Define.COORDINATE_Z, Define.OLD_COORDINATE_Z);
                int idxOutfit = FindCmpCol(srd, Define.OUTFIT);
                int idxLn = FindCmpCol(srd, Define.LATERAL_NUMBER);
                int idxTag = FindCmpCol(srd, Define.TAG, Define.EQ_CODE);
                int idxUt = FindCmpCol(srd, Define.UTILITY);
                int idxChanged = FindCmpCol(srd, Define.CHANGED, Define.CHANGED_PCT);

                if (idxId < 0)
                {
                    log.WriteLog("[CmpSrd2InsList] Instance Id column not found");
                    return list;
                }

                int maxRow = srd.nValidMaxRow > 1 ? srd.nValidMaxRow : srd.str_load_values.GetLength(0);
                for (int i = 1; i < maxRow; i++)
                {
                    string idText = CmpCell(srd, i, idxId);
                    if (!long.TryParse(idText, out long id) || id <= 0)
                        continue;

                    if (Define.MOD.Equals(state))
                    {
                        list.Add(new InstanceRawData(idText,
                            CmpCell(srd, i, idxName), state,
                            util.ConvertDataRowToDouble(CmpCell(srd, i, idxX)),
                            util.ConvertDataRowToDouble(CmpCell(srd, i, idxY)),
                            util.ConvertDataRowToDouble(CmpCell(srd, i, idxZ)),
                            CmpCell(srd, i, idxOutfit),
                            CmpCell(srd, i, idxLn),
                            CmpCell(srd, i, idxTag),
                            CmpCell(srd, i, idxUt), "0", "",
                            CmpCell(srd, i, idxChanged)));
                    }
                    else
                    {
                        list.Add(new InstanceRawData(idText, CmpCell(srd, i, idxName), state));
                    }
                }
            }

           return list;
        }

        private void CRSrd2List(SheetReadData srd, string[] header, out List<ConnectorRawData> list) //Define.S5DIRNeedReadHeader
        {
            list = new List<ConnectorRawData>();

            //lbLog.Text = "Connector Report converting...";

            if (util.SetValidSheetHeaders(srd, header) &&
                util.FindValidColumnIndex(srd) &&
                util.CastObject2String(srd))
            {
                //Connector report 필터가 꼬여 있어도 찾을 수 있게 코딩한다.
                int idx_id = -1, idx_name = -1, idx_bdi = -1, idx_info = -1, idx_size = -1;
                for (int i = 0; i < srd.validColumIndex.ValidIndexList.Count; i++)
                {
                    if (idx_id == -1 && srd.str_load_values[0, i].Equals(header[(int)S5D_CON_INDEX.INSTANCE_ID])) idx_id = i;
                    else if (idx_name == -1 && srd.str_load_values[0, i].Equals(header[(int)S5D_CON_INDEX.INSTANCE_NAME])) idx_name = i;
                    else if (idx_bdi == -1 && srd.str_load_values[0, i].Equals(header[(int)S5D_CON_INDEX.BDI])) idx_bdi = i;
                    else if (idx_info == -1 && srd.str_load_values[0, i].Equals(header[(int)S5D_CON_INDEX.INFO])) idx_info = i;
                    else if (idx_size == -1 && srd.str_load_values[0, i].Equals(header[(int)S5D_CON_INDEX.SIZE])) idx_size = i;
                }

                int MaxRow = srd.str_load_values.GetLength(0);
                //lbLog.Text = "Connector Report converting...(Completed Indexing)";

                for (int i = 1; i < MaxRow; i++) //i는 1부터 시작 header 제외
                {
                    //instance id가 없는 takeoff류는 제외된다
                    if (long.TryParse(srd.str_load_values[i, idx_id], out long id) && id > 0)
                    {
                        list.Add(new ConnectorRawData(id,
                            srd.str_load_values[i, idx_name],
                            "-",
                            util.Convert5DMM2Int(srd.str_load_values[i, idx_size]),
                            srd.str_load_values[i, idx_bdi],
                            srd.str_load_values[i, idx_info]));
                    }
                }
            }
        }

        private void IRSrd2List(SheetReadData srd, string[] header, out List<InstanceRawData> list) //Define.S5DIRNeedReadHeader
        {
            list = new List<InstanceRawData>();

            //lbLog.Text = "Instance Report converting...";

            if (util.SetValidSheetHeaders(srd, header) &&
                util.FindValidColumnIndex(srd) &&
                util.CastObject2String(srd))
            {
                //instance report 필터가 꼬여 있어도 찾을 수 있게 코딩한다.
                int idx_ins_id = -1, idx_ins_name = -1, idx_ins_rvt_id = -1, idx_ins_origin = -1, idx_ins_ln = -1, idx_ins_ut = -1, idx_ins_x = -1, idx_ins_y = -1, idx_ins_z = -1,
                    idx_ins_tag = -1;
                for (int i = 0; i < srd.validColumIndex.ValidIndexList.Count; i++)
                {
                    if (idx_ins_id == -1 && srd.str_load_values[0, i].Equals(header[(int)S5D_INS_INDEX.INSTANCE_ID])) idx_ins_id = i;
                    else if (idx_ins_name == -1 && srd.str_load_values[0, i].Equals(header[(int)S5D_INS_INDEX.INSTANCE_NAME])) idx_ins_name = i;
                    else if (idx_ins_rvt_id == -1 && srd.str_load_values[0, i].Equals(header[(int)S5D_INS_INDEX.ID])) idx_ins_rvt_id = i;
                    else if (idx_ins_origin == -1 && srd.str_load_values[0, i].Equals(header[(int)S5D_INS_INDEX.ORIGIN])) idx_ins_origin = i;
                    else if (idx_ins_ln == -1 && srd.str_load_values[0, i].Equals(header[(int)S5D_INS_INDEX.LATERAL_NUMBER])) idx_ins_ln = i;
                    else if (idx_ins_ut == -1 && srd.str_load_values[0, i].Equals(header[(int)S5D_INS_INDEX.UTILITY])) idx_ins_ut = i;
                    else if (idx_ins_x == -1 && srd.str_load_values[0, i].Equals(header[(int)S5D_INS_INDEX.COORDINATE_X])) idx_ins_x = i;
                    else if (idx_ins_y == -1 && srd.str_load_values[0, i].Equals(header[(int)S5D_INS_INDEX.COORDINATE_Y])) idx_ins_y = i;
                    else if (idx_ins_z == -1 && srd.str_load_values[0, i].Equals(header[(int)S5D_INS_INDEX.COORDINATE_Z])) idx_ins_z = i;
                    else if (idx_ins_tag == -1 && srd.str_load_values[0, i].Equals(header[(int)S5D_INS_INDEX.TAG])) idx_ins_tag = i;
                }

                int MaxRow = srd.str_load_values.GetLength(0);
                //lbLog.Text = "Instance Report converting...(Completed Indexing)";

                for (int i = 1; i < MaxRow; i++) //i는 1부터 시작 header 제외
                {
                    //instance id가 없는 takeoff류는 제외된다
                    //25.08.15
                    //id를 long타입이 아닌 string으로 변경 
                    if (long.TryParse(srd.str_load_values[i, idx_ins_id], out long id) && id > 0)
                    {
                        //int.TryParse(srd.str_load_values[i, idx_ins_rvt_id], out int rvtID);

                        list.Add(new InstanceRawData(srd.str_load_values[i, idx_ins_id],
                            srd.str_load_values[i, idx_ins_name],
                            "-",
                            util.Convert5DMM2Double(srd.str_load_values[i, idx_ins_x]),
                            util.Convert5DMM2Double(srd.str_load_values[i, idx_ins_y]),
                            util.Convert5DMM2Double(srd.str_load_values[i, idx_ins_z]),
                            "-",
                            srd.str_load_values[i, idx_ins_ln],
                            srd.str_load_values[i, idx_ins_tag],
                            srd.str_load_values[i, idx_ins_ut],
                            srd.str_load_values[i, idx_ins_rvt_id],
                            srd.str_load_values[i, idx_ins_origin]));
                    }
                }
            }
        }

        private void ReadCompareResult(string path, string filename)
        {
            if (!util.IsStringContains(path, "CompareResult"))
            {
                util.PopUp_Error("NOT valid compare result file");
                return;
            }

            // 폴더 총괄표(TOTAL)는 7시트 상세 포맷이 아님
            if (util.IsStringContains(filename, "(TOTAL)") || util.IsStringContains(filename, "_TOTAL"))
            {
                log.WriteLog($"[CompareResult] skip folder summary file: {filename}");
                return;
            }

            List<ConnectorRawData> cList = new List<ConnectorRawData>();
            List<InstanceRawData> iList = new List<InstanceRawData>();

            // 구형(By SDS JCS) / 신형(비교결과 WritePair) 자동 판별 로드
            List<SheetReadData> srdList = new List<SheetReadData>();
            if (!util.LoadCompareResultWorkbook(path, 7, srdList, out string schema))
            {
                util.PopUp_Error($"Invalid Compare Result File!\n{path}");
                return;
            }

            SheetReadData reportSrd = srdList[0];
            if (reportSrd == null)
            {
                util.PopUp_Error($"Invalid First Sheet of Compare Result File!\n{path}");
                return;
            }

            if (!util.TryReadCompareSummaryCounts(reportSrd, schema,
                out int insCount, out int conCount,
                out int addInsCount, out int delInsCount, out int modInsCount,
                out int addConCount, out int delConCount, out int modConCount))
            {
                util.PopUp_Error($"Read Excel File Error! Invalid summary counts!\nschema:{schema}\n{path}");
                return;
            }

            log.WriteLog($"[DEBUG] schema:{schema} insCount:{insCount}, conCount:{conCount}, addIns:{addInsCount}, delIns:{delInsCount}, modIns:{modInsCount}, addCon:{addConCount}, delCon:{delConCount}, modCon:{modConCount}");

            if (insCount == 0 && (addInsCount + delInsCount + modInsCount) == 0)
            {
                util.PopUp_Error($"Read Excel File Error! Invalid Instance Count! ZERO\nschema:{schema}");
                return;
            }

            // 신형에서 curr=0 이어도 변경 건수가 있으면 상세는 읽는다
            if (insCount == 0)
                insCount = addInsCount + delInsCount + modInsCount;

            if (delInsCount > 0)
                iList.AddRange(CmpSrd2InsList(srdList[(int)CMP_RESULT_SHEET_INDEX.DEL_INS], Define.DELnADDInsHeader, Define.DEL));
            if (addInsCount > 0)
                iList.AddRange(CmpSrd2InsList(srdList[(int)CMP_RESULT_SHEET_INDEX.ADD_INS], Define.DELnADDInsHeader, Define.ADD));
            if (modInsCount > 0)
                iList.AddRange(CmpSrd2InsList(srdList[(int)CMP_RESULT_SHEET_INDEX.MOD_INS], Define.ModifyInsHeader, Define.MOD));
            if (delConCount > 0)
                cList.AddRange(CmpSrd2ConList(srdList[(int)CMP_RESULT_SHEET_INDEX.DEL_CON], Define.DELnADDInsHeader, Define.DEL));
            if (addConCount > 0)
                cList.AddRange(CmpSrd2ConList(srdList[(int)CMP_RESULT_SHEET_INDEX.ADD_CON], Define.DELnADDInsHeader, Define.ADD));
            if (modConCount > 0)
                cList.AddRange(CmpSrd2ConList(srdList[(int)CMP_RESULT_SHEET_INDEX.MOD_CON], Define.ModifyConHeader, Define.MOD));

            CheckFileData fd = new CheckFileData(filename);
            fd.totalCount = Math.Max(insCount + conCount, 1);
            fd.cmpInsAdd = addInsCount;
            fd.cmpInsDel = delInsCount;
            fd.cmpInsMod = modInsCount;
            fd.cmpConAdd = addConCount;
            fd.cmpConDel = delConCount;
            fd.cmpConMod = modConCount;
            fd.totalCmpChanged = addInsCount + delInsCount + modInsCount + addConCount + delConCount + modConCount;
            fd.changedPer = Math.Ceiling((double)fd.totalCmpChanged / fd.totalCount);
            fd.cmpInstanceSet = iList;
            fd.cmpConnectorSet = cList;

            lock (m_checkFiles)
            {
                if (!m_checkFiles.Any(x => x.filename.Equals(fd.filename)))
                {
                    m_checkFiles.Add(fd);
                    log.WriteLog($"m_checkFiles add cmpfile key:{fd.filekey} schema:{schema}");
                }
            }
        }

        private void ReadIR(string path, string filename)
        {
            if (!util.IsStringContains(path, "instance"))
            {
                util.PopUp_Error("NOT valid instance report file");
                return;
            }

            //lbLog.Text = $"Reading Excel File {path}";

            if (!util.GetClosedExcelSRD(path, 1, 1, out SheetReadData srd))
            {
                util.PopUp_Error($"Invalid Instance report File!\n{path}");
                return;
            }

            IRSrd2List(srd, Define.S5DIRNeedReadHeader, out List<InstanceRawData> list);

            log.WriteLog($"ReadIR filename{filename}=>KEY:{util.GetBIMFileKey(filename)}");

            var rvt_ins = m_checkFiles.Find(x => util.GetBIMFileKey(filename).Equals(x.filekey));
            if (rvt_ins != null)
            {
                log.WriteLog($"ReadIR Save List {util.GetBIMFileKey(filename)} => {rvt_ins.filekey}");
                rvt_ins.s5dInstanceSet = list;
                log.WriteLog($"Success {filename} Save of s5d instance set in {rvt_ins.filekey}!");
            }
            else
            {
                log.WriteLog($"ReadIR Could Not find key file on m_checkFiles! target key: {util.GetBIMFileKey(filename)}");

                foreach (var a in m_checkFiles)
                    log.WriteLog($"[debug] {a.filekey}");
            }
        }

        private void ReadCR(string path, string filename)
        {
            if (!util.IsStringContains(path, "connector"))
            {
                util.PopUp_Error("NOT valid connector report file");
                return;
            }

            //lbLog.Text = $"Reading Excel File {path}";

            if (!util.GetClosedExcelSRD(path, 1, 1, out SheetReadData srd))
            {
                util.PopUp_Error($"Invalid Connector report File!\n{path}");
                return;
            }

            CRSrd2List(srd, Define.S5DCRNeedReadHeader, out List<ConnectorRawData> list);

            var rvt_ins = m_checkFiles.Find(x => util.GetBIMFileKey(filename).Equals(x.filekey));
            if (rvt_ins != null)
            {
                rvt_ins.s5dConnectorSet = list;
            }
        }

        #endregion

        #region Update DataGridView
        private void UpdateDgvAfterReadCmpFile(List<CheckFileData> list)
        {
            DataTable dataTable = new DataTable();

            #region Make Header Columns
            int nIndex = 0;
            
            DataColumn[] headerColumns = new DataColumn[]
                {
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++],
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++],
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++],
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++], //TOTAL
                        DataType = typeof(int),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++], //RESULT
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++], //CMP_COUNT
                        DataType = typeof(int),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++], //S5D_COUNT
                        DataType = typeof(int),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++],
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++],//INS_MOD
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++],
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++],
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++],//CON_MOD
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++], //RESULT
                        DataType = typeof(string),
                    }
                };
            #endregion

            dataTable.Columns.AddRange(headerColumns);

            #region Make Body Rows
            foreach (var rvt_ins in list)
            {
                dataTable.Rows.Add(rvt_ins.filekey,
                    rvt_ins.pjt,
                    rvt_ins.changedPer.ToString() + "%",
                    rvt_ins.totalCount,
                    rvt_ins.result,
                    rvt_ins.totalCmpChanged,
                    rvt_ins.totalS5dMisMatched,
                    $"{rvt_ins.cmpInsAdd}/?",
                    $"{rvt_ins.cmpInsDel}/?",
                    $"{rvt_ins.cmpInsMod}/?",
                    $"{rvt_ins.cmpConAdd}/?",
                    $"{rvt_ins.cmpConDel}/?",
                    $"{rvt_ins.cmpConMod}/?"
                    );
            }
            #endregion

            dgvResult.DataSource = dataTable;
        }

        private void btnDownResult_Click(object sender, EventArgs e)
        {
            util.DataGridView_Out2OpenExcel(dgvResult);
        }

        private void btnDownNG_Click(object sender, EventArgs e)
        {
            util.DataGridView_Out2OpenExcel(dgvNGList);
        }

        private void UpdateDgvAfterVerify(List<CheckFileData> list)
        {
            DataTable dataTable = new DataTable();

            #region Make Header Columns
            int nIndex = 0;
            DataColumn[] headerColumns = new DataColumn[]
                {
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++],
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++],
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++],
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++], //TOTAL
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++],
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++], //S5D_COUNT
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++],
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++],
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++],//INS_MOD
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++],
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++],
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++],//CON_MOD
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.DataHeader[nIndex++], //RESULT
                        DataType = typeof(string),
                    }
                };
            #endregion

            dataTable.Columns.AddRange(headerColumns);

            #region Make Body Rows
            foreach (var rvt_ins in list)
            {
                dataTable.Rows.Add(rvt_ins.filekey,
                    rvt_ins.pjt,
                    rvt_ins.changedPer.ToString() + "%",
                    rvt_ins.totalCount,
                    rvt_ins.result,
                    rvt_ins.totalCmpChanged,
                    rvt_ins.totalS5dMisMatched,
                    $"{rvt_ins.cmpInsAdd}/{rvt_ins.s5dInsAddMisMatched}",
                    $"{rvt_ins.cmpInsDel}/{rvt_ins.s5dInsDelMisMatched}",
                    $"{rvt_ins.cmpInsMod}/{rvt_ins.s5dInsModMisMatched}",
                    $"{rvt_ins.cmpConAdd}/{rvt_ins.s5dConAddMisMatched}",
                    $"{rvt_ins.cmpConDel}/{rvt_ins.s5dConDelMisMatched}",
                    $"{rvt_ins.cmpConMod}/{rvt_ins.s5dConModMisMatched}"
                    );
            }
            #endregion

            dgvResult.DataSource = dataTable;
        }
        #endregion

        #region Verify Process

        private bool IsMatched(string a, string b)
        {
            if (string.IsNullOrEmpty(a) || string.IsNullOrEmpty(b)) return true;

            if (a.Equals(b)) return true;

            return false;
        }

        private bool IsMatchedLN(string a, string b)
        {
            if (string.IsNullOrEmpty(a) || string.IsNullOrEmpty(b)) return true;

            if (util.IsStringContains(a, b)) return true;

            return false;
        }

        //25.08.13
        //검증용 함수
        //instance report와 connector report를 꼭 엑셀로 받아서 대응해야하나? => 시간이 오래걸리는 pain point
        //직접 frm db를 통해 instance report와 connector report를 가져오는 방향으로 수정 IDEA
        //대조할 때 보는 item만 가져오면 되니 그것부터 파악

        private bool VerifyData(CheckFileData fd)
        {
            return _verificationService.Verify(fd);
        }

        
        private void DB_InsertRawData(List<CheckFileData> list)
        {
            _resultRepository.InsertRawData(list);
        }

        private void DB_UpdateResultData(List<CheckFileData> list)
        {
            _resultRepository.UpdateResultData(list);
            util.PopUp_Warning("Done!");
        }

        private void UpdateListViewForNG(List<CheckFileData> list)
        {
            DataTable dataTable = new DataTable();

            #region Make Header Columns
            int nIndex = 0;

            DataColumn[] headerColumns = new DataColumn[]
                {
                    new DataColumn()
                    {
                        ColumnName = Define.SingleInsCheckHeader[nIndex++],
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.SingleInsCheckHeader[nIndex++],
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.SingleInsCheckHeader[nIndex++],
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.SingleInsCheckHeader[nIndex++],
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.SingleInsCheckHeader[nIndex++], //STATE
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.SingleInsCheckHeader[nIndex++],
                        DataType = typeof(string),
                    },
                    new DataColumn()
                    {
                        ColumnName = Define.SingleInsCheckHeader[nIndex++], //REMARK
                        DataType = typeof(string),
                    }
                };
            #endregion

            dataTable.Columns.AddRange(headerColumns);

            #region Make Body Rows
            foreach (var rvt_ins in list)
            {
                foreach (var i in rvt_ins.InstanceNGList)
                {
                    dataTable.Rows.Add(rvt_ins.filekey,
                        i.instanceId, 
                        i.originalRevitID,
                        i.instanceName,
                        i.state,
                        i.verifyResult,
                        i.changed);
                }

                foreach (var c in rvt_ins.ConnectorNGList)
                {
                    dataTable.Rows.Add(rvt_ins.filekey,
                        c.instanceId,
                        c.uniqueID,
                        c.instanceName,
                        c.state,
                        c.verifyResult,
                        c.changed);
                }
            }
            #endregion

            LabelNGtableInfo.Text = $"{dataTable.Rows.Count} Rows";

            dgvNGList.DataSource = dataTable;
        }

        #endregion

        #region ONE Stop Process
        private bool IsFRMLinking()
        {
            return radioFRMGo.Checked && pictureBoxGreenCircle.Visible;
        }
        
        private void btnOneStopVerify_Click(object sender, EventArgs e)
        {
            Stopwatch sw = new Stopwatch();

            util.OpenExcelFolderDialog(Application.StartupPath, out string folderpath);
            if (string.IsNullOrEmpty(folderpath) || !Directory.Exists(folderpath))
                return;

            sw.Start();
            Cursor.Current = Cursors.WaitCursor;

            try
            {
                //설정 폴더 내 모든 CompareResult 엑셀 (폴더 TOTAL 요약 제외)
                string[] excelFiles = Directory.GetFiles(folderpath + "\\", "*CompareResult*.*")
                    .Where(file => (file.ToLower().EndsWith("xls") || file.ToLower().EndsWith("xlsx"))
                        && !file.ToLower().Contains("~$")
                        && !file.ToUpperInvariant().Contains("(TOTAL)")
                        && !file.ToUpperInvariant().Contains("_TOTAL"))
                    .ToArray();

                Parallel.ForEach(excelFiles, (path) =>
                {
                    try
                    {
                        ReadCompareResult(path, Path.GetFileName(path));
                    }
                    catch (Exception ex)
                    {
                        log.WriteLog($"[One Stop] CompareResult read failed: {path} / {ex.Message}");
                    }
                });

                lbLog.Text = $"Completed of reading compare result file within {util.SetRoundDoube(sw.Elapsed.TotalSeconds)} sec";
                UpdateDgvAfterReadCmpFile(m_checkFiles);
                log.WriteLog($"[One Stop] Read Completed of 'compare result' files:{m_checkFiles.Count} ea");

                int length = 0;
                if (IsFRMLinking())
                {
                    foreach (var file in m_checkFiles)
                    {
                        try
                        {
                            GetFRMBIMGroupData(file);
                        }
                        catch (Exception ex)
                        {
                            log.WriteLog($"[One Stop] FRM link failed key:{file.filekey} / {ex.Message}");
                            util.PopUp_Error($"FRM 연동 오류 ({file.filekey}):\n{ex.Message}");
                            return;
                        }
                    }
                }
                else
                {
                    excelFiles = Directory.GetFiles(folderpath + "\\", "*instance report*.*")
                        .Where(file => (file.ToLower().EndsWith("xls") || file.ToLower().EndsWith("xlsx")) && !file.ToLower().Contains("$"))
                        .ToArray();
                    length = excelFiles.Length;
                    if (length < m_checkFiles.Count)
                        log.WriteLog($"[One Stop] Read Instance Report 의심! Count 불일치! length:{length} vs cmp files:{m_checkFiles.Count}");

                    Parallel.ForEach(excelFiles, (path) =>
                    {
                        try { ReadIR(path, Path.GetFileName(path)); }
                        catch (Exception ex) { log.WriteLog($"[One Stop] IR failed: {path} / {ex.Message}"); }
                    });

                    lbLog.Text = $"Completed of reading s5d Instance report file within {util.SetRoundDoube(sw.Elapsed.TotalSeconds)} sec";
                    log.WriteLog($"[One Stop] Read Completed of 'instance report' files:{m_checkFiles.Count(i => i.s5dInstanceSet.Count != 0)} ea");
                }

                if (!IsFRMLinking())
                {
                    excelFiles = Directory.GetFiles(folderpath + "\\", "*Connector report*.*")
                        .Where(file => (file.ToLower().EndsWith("xls") || file.ToLower().EndsWith("xlsx")) && !file.ToLower().Contains("$"))
                        .ToArray();
                    length = excelFiles.Length;
                    if (length < m_checkFiles.Count)
                        log.WriteLog($"[One Stop] Read Connector Report 의심! Count 불일치! length:{length} vs cmp files:{m_checkFiles.Count}");

                    Parallel.ForEach(excelFiles, (path) =>
                    {
                        try { ReadCR(path, Path.GetFileName(path)); }
                        catch (Exception ex) { log.WriteLog($"[One Stop] CR failed: {path} / {ex.Message}"); }
                    });

                    lbLog.Text = $"Completed of reading s5d Connector report file within {util.SetRoundDoube(sw.Elapsed.TotalSeconds)} sec";
                    log.WriteLog($"[One Stop] Read Completed of 'connector report' files:{m_checkFiles.Count(i => i.s5dConnectorSet.Count != 0)} ea");
                }

                btnVerify_Click(null, null);
            }
            catch (Exception ex)
            {
                log.WriteLog($"[One Stop] fatal: {ex.Message}\n{ex.StackTrace}");
                util.PopUp_Error($"ONE STOP 오류:\n{ex.Message}");
            }
            finally
            {
                Cursor.Current = Cursors.Default;
            }
        }
        #endregion

        #endregion

        private void QueryDrawDropDownList()
        {
            ddQueryPjt.Items.Clear();

            var query = $@" select DISTINCT pjt from {Define.TABLE_NAME_RESULT}";
            DataTable dt = sQLite.SelectWithFullCommandText(query).Tables[0];
            if (dt != null && dt.Rows.Count > 0)
            {
                foreach (DataRow dr in dt.Rows)
                {
                    if (dr != null)
                    {
                        ddQueryPjt.Items.Add(dr[0]);
                    }
                }
            }

            if (ddQueryPjt.Items.Count > 0)
                ddQueryPjt.SelectedIndex = 0;
            else
                util.PopUp_Error("NO DATA");

            ddState.Items.Clear();

            string selectedPjt = ddQueryPjt.SelectedItem.ToString();
            string targetTable = Define.TABLE_NAME_X1;
            if (selectedPjt.Equals(Define.PJT_X2_PH1)) targetTable = Define.TABLE_NAME_X21;
            else if (selectedPjt.Equals(Define.PJT_X2_PH2)) targetTable = Define.TABLE_NAME_X22;

            query = $@" select DISTINCT state from {targetTable}";
            dt = sQLite.SelectWithFullCommandText(query).Tables[0];
            ddState.Items.Add("All");
            if (dt != null && dt.Rows.Count > 0)
            {
                foreach (DataRow dr in dt.Rows)
                {
                    if (dr != null)
                    {
                        ddState.Items.Add(dr[0]);
                    }
                }
            }

            if (ddState.Items.Count > 0)
                ddState.SelectedIndex = 0;
        }

        private DataColumn[] MakeDataTableHeader(string[] header)
        {
            int nIndex = 0;
            DataColumn[] headerColumns = new DataColumn[header.Length];

            //NO
            headerColumns[0] = new DataColumn()
            {
                ColumnName = header[nIndex++],
                DataType = typeof(int),
            };

            for (int i = 1; i < header.Length; i++)
            {
                headerColumns[i] = new DataColumn()
                {
                    ColumnName = header[nIndex++],
                    DataType = typeof(string),
                };
            }

            return headerColumns;
        }

        private void btnQuery_Click(object sender, EventArgs e)
        {
            queryResultInstanceList.Clear();

            if (ddQueryPjt.Items.Count == 0)
            {
                util.PopUp_Error("NO DATA!");
                return;
            }              

            string selectedPjt = ddQueryPjt.SelectedItem.ToString();
            string targetTable = Define.TABLE_NAME_X1;
            if (selectedPjt.Equals(Define.PJT_X2_PH1)) targetTable = Define.TABLE_NAME_X21;
            else if (selectedPjt.Equals(Define.PJT_X2_PH2)) targetTable = Define.TABLE_NAME_X22;
            var query = $@" select filekey, id, originalRevitID, name, state, verifyResult, changed, UpdateTime  from {targetTable}";

            string filekey = tbFileKey.Text;
            string insId = tbInstanceID.Text;
            string revitId = tbRevitID.Text;
            string selectedState = ddState.SelectedItem.ToString();
            string date = string.Empty;
            if (dtDate.Value.ToShortDateString() != DateTime.Today.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture))
                date = dtDate.Value.ToShortDateString();

            if (!selectedState.Equals("All")||
                !string.IsNullOrEmpty(filekey) ||
                !string.IsNullOrEmpty(insId) ||
                !string.IsNullOrEmpty(revitId) ||
                !string.IsNullOrEmpty(date))
            {
                query += " where ";

                if (!string.IsNullOrEmpty(filekey)) 
                    query += $" filekey like'%{filekey}%' ";

                if (!string.IsNullOrEmpty(insId))
                {
                    if (!string.IsNullOrEmpty(filekey))
                        query += " and ";

                    query += $" (cast(originalRevitID as text)) like '%{insId}%' ";
                }
                if (!string.IsNullOrEmpty(revitId))
                {
                    if (!string.IsNullOrEmpty(filekey) || !string.IsNullOrEmpty(insId))
                        query += " and ";

                    query += $" (cast(id as text)) like '%{revitId}%' ";
                } 
                if (!selectedState.Equals("All"))
                {
                    if (!string.IsNullOrEmpty(filekey) || !string.IsNullOrEmpty(insId) || !string.IsNullOrEmpty(revitId))
                        query += " and ";

                    query += $" state = '{selectedState}' ";
                }
                if (!string.IsNullOrEmpty(date))
                {
                    if (!string.IsNullOrEmpty(filekey) || !string.IsNullOrEmpty(insId) || !string.IsNullOrEmpty(revitId) ||
                        !selectedState.Equals("All"))
                        query += " and ";

                    query += $" UpdateTime >= '{date}' ";
                }
            }

            DataTable dataTable = new DataTable();

            #region Make Header Columns
            dataTable.Columns.AddRange(MakeDataTableHeader(Define.SingleInsQueryHeader));
            #endregion

            DataTable dt = sQLite.SelectWithFullCommandText(query).Tables[0];
            #region Make Body Rows
            int index = 1;
            foreach (DataRow i in dt.Rows)
            {
                if (string.IsNullOrEmpty(util.ConvertDataRowToString(i[1]))) continue;

                dataTable.Rows.Add(index++, i[0], i[1], i[2], i[3], i[4], i[5], i[6], i[7]);
            }
            #endregion

            dgvQueryResult.DataSource = dataTable;

            lbGreeting.Text = $"Rows: {dataTable.Rows.Count}";
        }

        private void btnDownloadQueryResult_Click(object sender, EventArgs e)
        {
            //util.DataGridView_Out2OpenExcel(dgvQueryResult);
            util.DataGridView_Out2OpenExcelAdvanced(dgvQueryResult);
        }

        private void panel4_Paint(object sender, PaintEventArgs e)
        {

        }

        private void btnClear_Click(object sender, EventArgs e)
        {
            tbFileKey.Text = "";
            tbInstanceID.Text = "";
            tbRevitID.Text = "";

            ddState.SelectedIndex = 0;
        }

        private void btnCraft_Click(object sender, EventArgs e)
        {
            string[] header = { "Instance Name", "Position X", "Position Y", "Position Z" };
            util.GetSRDFromSingleOpenExcelWithHeaders(3, header, out SheetReadData srd);

            ProcessCraft(srd, util.GetOpenExcelfilename());

            util.PopUp_Warning($"WORK DONE!");
        }

        private void ProcessCraft(SheetReadData srd, string txtfilename)
        {
            List<string> nameList = new List<string>();

            StreamWriter writer = File.CreateText($"{txtfilename}.txt");
            for (int r = 1; r < srd.str_load_values.GetLength(0); r++) //r,0:header
            {
                int c = 0;
                string name = util.GetEmptyNullDefaultString(srd.str_load_values[r, c++]);
                string x = util.GetEmptyNullDefaultString(srd.str_load_values[r, c++]);
                string y = util.GetEmptyNullDefaultString(srd.str_load_values[r, c++]);
                string z = util.GetEmptyNullDefaultString(srd.str_load_values[r, c++]);

                if (!util.IsEmptyValue(name))
                {
                    writer.WriteLine("-INSERT");
                    writer.WriteLine(name);
                    writer.WriteLine($"{x},{y},{z}");
                    writer.WriteLine($"1");
                    writer.WriteLine($"1");
                    writer.WriteLine($"0");

                    if (!nameList.Any(a=>a.Equals(name)))
                        nameList.Add(name);
                }
            }

            writer.Close();

            string mydocPath = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            string copyDwgFilePath = mydocPath + "\\sample.dwg";

            if (File.Exists(copyDwgFilePath))
            {
                foreach (var name in nameList)
                {
                    string targetFilePath = $"{mydocPath}\\{name}.dwg";
                    File.Copy(copyDwgFilePath, targetFilePath, true);
                }
            }
            else
                util.PopUp_Error($"No Sample Dwg in {copyDwgFilePath}");
        }

        private void btnForCloseFileCraftCAD_Click(object sender, EventArgs e)
        {
            util.OpenExcelFileDialog(out string filepath, out string filename, Application.StartupPath);
            string[] header = { "Instance Name", "Position X", "Position Y", "Position Z" };
            Cursor.Current = Cursors.WaitCursor;
            if (!util.IsStringContains(filename, "CompareResult"))
            {
                util.PopUp_Error("No CompareResult keyword in filename!");
                return;
            }

            if (util.GetSRDFromSingleClosedExcelWithHeaders(3, filepath, header, out SheetReadData srd))
            {
                ProcessCraft(srd, filename);
                Cursor.Current = Cursors.Default;
            }            

            util.PopUp_Warning($"WORK DONE!");
        }

        private void btnForCloseFolderCraftCAD_Click(object sender, EventArgs e)
        {
            util.OpenExcelFolderDialog(Application.StartupPath, out string folderpath);

            Cursor.Current = Cursors.WaitCursor;

            //설정 폴더 내 모든 CompareResult 엑셀 파일명
            string[] excelFiles = Directory.GetFiles(folderpath + "\\", "*CompareResult*.*").Where(file => (file.ToLower().EndsWith("xls") || file.ToLower().EndsWith("xlsx")) &&
                !file.ToLower().Contains("~$")).ToArray();

            string[] header = { "Instance Name", "Position X", "Position Y", "Position Z" };
            foreach (var filepath in excelFiles)
            {
                if (util.GetSRDFromSingleClosedExcelWithHeaders(3, filepath, header, out SheetReadData srd))
                {
                    ProcessCraft(srd, util.GetFileNameFromFilePath(filepath));
                }
            }
            util.PopUp_Warning($"WORK DONE!");

            Cursor.Current = Cursors.Default;
        }

        #region Chart Data Page

        private void ddPjt_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (m_chartData.Count > 0)
            {
                LoadChartData(ddPjt.SelectedItem.ToString());
                DrawChart();
            }
        }

/*
#if SVDI
        public string dataSource = $@"PRAGMA cache_size = 10000 synchronous = OFF; PRAGMA journal_mode = WAL; Data Source={Define.FILEPATH_FOR_MODELING}{Define.DB_NAME_RESULT_CHECK}";
#else
        public string dataSource = $@"PRAGMA cache_size = 10000 synchronous = OFF; PRAGMA journal_mode = WAL; Data Source={Application.StartupPath}{Define.DB_NAME_RESULT_CHECK}";
#endif
*/
        private void btnSyncEDMBIMCount_Click(object sender, EventArgs e)
        {
            string logText = "--EDM BIM Converted Count Data SYNC Start--\n";

            log.WriteLog(logText);

            Stopwatch sw = new Stopwatch();
            sw.Start();

            sQLite.DeleteAll(Define.MODELING_TABLE_REF_BIM_COUNT);
            //log.WriteLog($"sqlPrimitive.DeleteAll; {sw.Elapsed.TotalMilliseconds} msec"); sw.Restart();

            //EDM 엑셀 -> srdList 변환
            List<string> sheetNames = new List<string>();
            //sheetNames.Add("TEN(27ea)");
            sheetNames.Add("X1");
            sheetNames.Add("PH1");
            sheetNames.Add("PH2");

            string[] header = { 
                "BIM Name", "Type", "Instances", "Connectors", "Total", "转换数量(参考）"
            };

            if (!util.GetSRDListFromSingleOpenEDM(sheetNames, header, WRITE_MODE.FOLLOW_VALID_HEADER_COL, out List<SheetReadData> srdList))
            {
                util.PopUp_Error("Error to read Excel data!");
                return;
            }

            //srdlist -> DB
            List<string> valueList = new List<string>();
            for (int srdIdx = 0; srdIdx < srdList.Count; srdIdx++)
            {
                string line = "X1"; //"A1(TEN)";
                if (srdIdx == 1) line = "X2 PH1";
                else if (srdIdx == 2) line = "X2 PH2";

                for (int r = 1; r < srdList[srdIdx].str_load_values.GetLength(0); r++) //r,0:header
                {
                    int c = 0;

                    string filename = util.GetEmptyNullDefaultString(srdList[srdIdx].str_load_values[r, c++]);
                    string type = util.GetEmptyNullDefaultString(srdList[srdIdx].str_load_values[r, c++]);
                    string filekey = util.GetBIMFileKey(filename);
                    string instance = util.GetEmptyNullDefaultString(srdList[srdIdx].str_load_values[r, c++]);
                    string connector = util.GetEmptyNullDefaultString(srdList[srdIdx].str_load_values[r, c++]);
                    string total = util.GetEmptyNullDefaultString(srdList[srdIdx].str_load_values[r, c++]);
                    string refCount = util.GetEmptyNullDefaultString(srdList[srdIdx].str_load_values[r, c++]);

                    if (util.IsEmptyValue(filename) || util.IsEmptyValue(filekey)) continue;

                    string str = $"'{line}'," +
                                $"'{filename}'," +
                                $"'{filekey}'," +
                                $"'{type}'," +
                                $"'{instance}'," +
                                $"'{connector}'," +
                                $"'{refCount}'," +
                                $"'-'," +
                                $"'{DateTime.Today.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture)}'"; //CultureInfo.InvariantCulture

                    valueList.Add(str);
                }
            }

            sQLite.InsertList(Define.MODELING_TABLE_REF_BIM_COUNT, valueList);

            logText += $"Insert Table {Define.MODELING_TABLE_REF_BIM_COUNT} with {valueList.Count} rows\n";
            valueList.Clear();
            sw.Restart();

            MessageBox.Show("Insert All Finished!");

            log.WriteLog($"{logText} Completed!");
        }

        private void ddFileQueryLine_SelectedIndexChanged(object sender, EventArgs e)
        {
            string selectedPjt = ddFileQueryLine.SelectedItem.ToString();

            LoadChartData(selectedPjt);
            DrawDataGridView();
        }

        private void btnDownFileQuery_Click(object sender, EventArgs e)
        {
            util.DataGridView_Out2OpenExcelAdvanced(dgvFileQuery);
        }

        private void dgvFileQuery_CellContentDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            var filename = dgvFileQuery.SelectedRows[0].Cells[2].Value.ToString();
            //util.PopUp_Error(filename);
            var pjt = dgvFileQuery.SelectedRows[0].Cells[1].Value.ToString();

            var targetTable = Define.TABLE_NAME_X1;
            if (pjt.Equals(Define.PJT_X2_PH1)) targetTable = Define.TABLE_NAME_X21;
            else if (pjt.Equals(Define.PJT_X2_PH2)) targetTable = Define.TABLE_NAME_X22;

            var query = $"select * from {targetTable} where filekey = '{filename}'";

            var ds = sQLite.SelectWithFullCommandText(query);

            if (ds != null && ds.Tables[0] != null)
                util.DataGridView_Out2OpenExcelUsingDataTable(ds.Tables[0]);
        }

        private void btnForRenameDAE_Click(object sender, EventArgs e)
        {
            util.OpenExcelFolderDialog(Application.ExecutablePath, out string folderPath);

            //설정 폴더 내 모든 CompareResult 엑셀 파일명
            string[] daeFiles = Directory.GetFiles(folderPath + "\\", "*.dae").Where(file => (file.ToLower().EndsWith("dae")) &&
                !file.ToLower().Contains("~$")).ToArray();

            foreach (var daeName in daeFiles)
            {
                string originalName = daeName;
                string nameWithoutComma = originalName.Replace(",", "").Replace("[", "").Replace("]", "");

                string daefilename = Path.Combine(folderPath, nameWithoutComma);

                File.Move(daeName, daefilename);
            }

            util.PopUp_Warning($"WORK DONE with {daeFiles.Length} DAE files!");
        }

        private void pictureBox3_Click(object sender, EventArgs e)
        {

        }

        private void RadioFRMGo_CheckedChanged(object sender, EventArgs e)
        {
            if (radioFRMGo.Checked)
            {
                var isFRMOn = IsLinkSuccess();
                ControlCirclePictureVisibilities(isFRMOn);
                radioFRMGo.Checked = isFRMOn;
                radioExcelGo.Checked = !isFRMOn;
            }
        }

        private void LoadCount()
        {
            //initialize values
            sumOfTotalFiles = 0;
            sumOfTotalCount = 0;
            sumOfTotalChanged = 0;
            sumOfTotalMisMatched = 0;
            sumOfTotalInsChanged = 0;
            sumOfTotalConChanged = 0;
            actualChanged = 0;

            // calcurate each result data
            foreach (var c in m_chartData)
            {
                sumOfTotalFiles++;
                sumOfTotalCount += c.totalCount;
                sumOfTotalChanged += c.totalChanged;
                sumOfTotalMisMatched += c.totalMismatched;
                sumOfTotalInsChanged += c.instanceChanged;
                sumOfTotalConChanged += c.conncetorChanged;
            }
            actualChanged = Math.Ceiling((double)(sumOfTotalChanged / sumOfTotalCount));
        }

        private void DrawDropDownList(System.Windows.Forms.ComboBox box)
        {
            box.Items.Clear();

            // set drop down data
            var pjtList = m_chartData.Select(x => x.pjt).Distinct().ToArray();
            box.Items.Add(Define.ALL);
            box.Items.AddRange(pjtList);
            box.SelectedIndex = 0;
        }

        private void DrawChart()
        {
            var metrics = _chartService.Calculate(m_chartData);
            log.WriteLog($"[DrawChart] totalFiles:{metrics.TotalFiles} totalCount:{metrics.TotalCount} totalActualApplied:{metrics.TotalActualApplied} totalCost:{metrics.TotalCost} " +
                $"sumOfTotalFiles:{sumOfTotalFiles} ");

            _chartService.BindGauges(
                metrics,
                sumOfTotalFiles,
                sumOfTotalCount,
                sumOfTotalChanged,
                rgConvertedFiles,
                rgConvertedCount,
                rgActualApplied,
                rgConvertedCost,
                rgActualChanged);
        }

        private int GetRefBIMCount(string filename, int org)
        {
            return _resultRepository.GetRefBimCount(filename, org);
        }

        private void LoadChartData(string pjt)
        {
            m_chartData.Clear();

            var query = $@" select * from {Define.TABLE_NAME_RESULT}";
            if (!pjt.Equals(Define.ALL))
                query += $@" where Pjt = '{pjt}'";

            DataTable dt = sQLite.SelectWithFullCommandText(query).Tables[0];
            if (dt != null && dt.Rows.Count > 0)
            {
                foreach (DataRow dr in dt.Rows)
                {
                    if (dr != null)
                    {
                        int index = 0;
                        //25.01.14 이미 filekey로 정제되어 있음
                        string filekey = util.ConvertDataRowToString(dr[1]);//util.GetBIMFileKey(util.ConvertDataRowToString(dr[1])); 
                        m_chartData.Add(new ChartResultData()
                        {
                            pjt = util.ConvertDataRowToString(dr[index++]),
                            filekey = util.ConvertDataRowToString(dr[index++]),
                            changedPer = util.ConvertDataRowToInt(dr[index++]),
                            totalCount = GetRefBIMCount(filekey, util.ConvertDataRowToInt(dr[index++])),
                            totalChanged = util.ConvertDataRowToInt(dr[index++]),
                            totalMismatched = util.ConvertDataRowToInt(dr[index++]),
                            instanceChanged = util.ConvertDataRowToInt(dr[index++]),
                            conncetorChanged = util.ConvertDataRowToInt(dr[index++]),
                            result = util.ConvertDataRowToString(dr[index++]),
                            updateDate = util.ConvertDataRowToString(dr[index++])
                        }); 
                    }
                }
            }
        }

        #endregion
    }

}
