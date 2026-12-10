using System;
using System.Collections.Generic;
//using System.Data.Entity.Core.Common.CommandTrees.ExpressionBuilder;
using System.IO;
using System.Linq;
using System.Runtime.Serialization.Formatters.Binary;
//using System.Windows.Media.Media3D;

namespace MaterialSkinTemplate
{
    public class Define
    {
        //Ver
        public const string APP_VER = "V.TEST.A";

        //State
        public const string DEL = "DEL";
        public const string ADD = "ADD";
        public const string MOD = "MOD";

        //데이터 읽어올 때 사용하는 텍스트 값
        public const string INSTANCE_ID = "Instance Id";
        public const string INSTANCE_NAME = "Instance Name";
        public const string UTILITY = "Utility";
        public const string MATERIAL = "Material";
        public const string EQ_CODE = "Tag";
        public const string LATERAL_NUMBER = "Lateral Number";
        public const string COORDINATE_X = "Position X";
        public const string COORDINATE_Y = "Position Y";
        public const string COORDINATE_Z = "Position Z";

        public const string OLD_COORDINATE_X = "Coordinate X";
        public const string OLD_COORDINATE_Y = "Coordinate Y";
        public const string OLD_COORDINATE_Z = "Coordinate Z";

        //connector 쪽은 s5d와 jSearch간 헤더 값이 틀림을 감안
        //띄어쓰기 감안 S: 쪽 제외
        public const string S5D_CON_BIM_ID = "S: BIM (Instance) ID";
        public const string S5D_CON_NAME = "S: Connector Name";
        public const string S5D_NOZ_BDI = "S: BIM Design Info";
        public const string S5D_CON_CNTAG = "S: Connection Tag";
        public const string S5D_NOZ_INFO = "S: ConnectorInfo";
        public const string S5D_NOZ_CTTAG = "S: Connector Tag";
        public const string S5D_POS_X = "S: Connector Position X";
        public const string S5D_POS_Y = "S: Connector Position Y";
        public const string S5D_POS_Z = "S: Connector Position Z";
        public const string S5D_C_NAME = "S: Name";
        public const string S5D_CON_GUID = "S: Connector GUID";
        public const string S5D_CON_DEST_ID = "S: Destination ID";
        public const string S5D_CON_SIZE = "S: Size";
        public const string S5D_CON_INFO = "S: ConnectorInfo";

        public const string BIM_NOZ_INFO = "Information";
        public const string BIM_NOZ_BDI = "BIM Design Info(Nozzle)";
        public const string BIM_POS_X = "Coordinate X";
        public const string BIM_POS_Y = "Coordinate Y";
        public const string BIM_POS_Z = "Coordinate Z";

        public const string POS_X = "X";
        public const string POS_Y = "Y";
        public const string POS_Z = "Z";

        //데이터 쓸 때 사용하는 텍스트 값
        public const string NO = "No";
        public const string CMP_TYPE = "Type";
        public const string COMPARE_RESULT = "Diff";
        public const string S5D_NAME = "5D Name";
        public const string BIM_NAME = "BIM Name";
        public const string S5D_LN = "5D Lateral Number";
        public const string BIM_LN = "BIM Lateral Number";
        public const string S5D_TAG = "5D Tag";
        public const string BIM_TAG = "BIM Tag";
        public const string S5D_UT = "5D UT";
        public const string BIM_UT = "BIM UT";
        public const string S5D_X = "5D X";
        public const string BIM_X = "BIM X";
        public const string S5D_Y = "5D Y";
        public const string BIM_Y = "BIM Y";
        public const string S5D_Z = "5D Z";
        public const string BIM_Z = "BIM Z";
        public const string S5D_BDI = "5D BDI";
        public const string BIM_BDI = "BIM BDI";
        public const string S5D_INFO = "5D Info";
        public const string BIM_INFO = "BIM Info";

        public const string INSTANCE = "Instances";
        public const string CONNECTOR = "Connectors";
        public const string NOZZLES = "Nozzles";
        public const string QUALITY_POINT = "Quality";
        public const string CHECK_DATE = "Checked Date";
        public const string CHECK_DURATION = "Checked Time";
        public const string CHECK_OBJECTS = "Checked Objects";
        public const string CHECK_ITEMS = "Checked Items";
        public const string ISSUE_ITMES = "Issued Items";
        public const string ISSUE_COUNTS = "Issued Count";
        public const string FUNC_NO = "Item No";
        public const string FUNC_DESCRIPTION = "Item Name";

        public const string PROJECT = "Project";
        public const string IFIMSNo = "IFIMSNo";
        public const string FT_CODE = "FT Code";
        public const string LATERALNUMBER = "LATERALNUMBER";
        public const string FMCS_TAG = "FMCS TAG";
        public const string UT_GROUP = "Utility Group";//UTILITY
        public const string VALUE = "VALUE";
        public const string MAX = "MAX";
        public const string MIN = "MIN";
        public const string USL = "USL";
        public const string UWL = "UWL";
        public const string LWL = "LWL";
        public const string LSL = "LSL";
        public const string LCL = "LCL";
        public const string S5D_SPEC = "5D SPEC";
        public const string RESULT = "RESULT";

        public const string SUB_DIV1 = "Sub Division1";
        public const string SUB_DIV2 = "Sub Division2";
        public const string MODULE = "Module";
        public const string MAKER = "Maker";
        public const string MODEL = "Model";
        public const string SIZE = "Size";
        public const string INVALID = "Invalid";
        public const string POC_NAME = "POC Name";

        public const string LINK = "Link";
        public const string CONNETION_TAG = "Connection Tag";
        public const string CONNECTOR_TAG = "Connector Tag";

        //Layout 문서 헤더값
        public const string LINE = "Line";
        public const string TYPE = "공정";
        public const string CON_CODE = "건설Code";
        public const string EQID = "EQID";
        public const string IN_DATE = "반입일";
        public const string OBJ_NAME = "OBJECT NAME";
        public const string CHARGER = "담당자\n연락처";
        public const string FINAL_REQDATE = "최종신청일";
        public const string FINAL_AUTHDATE = "최종인증일";
        public const string FINAL_RESULT = "최종결과";
        public const string FINAL_REASON = "최종사유";
        public const string REMAIN_FLAG = "잔여인증여부";

        public const string DISTIGUISH = "구분";
        public const string COMPANY = "설계업체";
        public const string HU_END_DATE = "설계사 완료일";
        public const string SDS_END_DATE = "SDS 검토일";
        public const string REMARK = "Remark";
        public const string AUTH_COUNT = "인증 횟수";

        public const string SETTING_FINAL_REQDATE = "S.최종신청일";
        public const string SETTING_FINAL_AUTHDATE = "S.최종인증일";
        public const string SETTING_FINAL_RESULT = "S.최종결과";
        public const string SETTING_FINAL_REASON = "S.최종사유";
        public const string SETTING_REMAIN_FLAG = "S.잔여인증여부";
        public const string SETTING_OVER_DATE = "반입 경과일";
        public const string SETTING_AUTH_COUNT = "S.인증 횟수";

        public const string BIM_FILE_NAME = "BIM 파일명";
        public const string BIM_REQUEST_AI_DATE = "변환 요청일";
        public const string BIM_COMPLETE_DATE = "변환 완료일";
        public const string BIM_COUNT = "변환 수량";
        public const string BIM_REMARKS = "변경내용";

        public const string MARKING_REQ_DATE1 = "신청일\n(1차)";
        public const string MARKING_AUTH_DATE1 = "인증일\n(1차)";
        public const string MARKING_RESULT1 = "Pass/Fail\n(1차)";
        public const string MARKING_REQ_DATE2 = "신청일\n(2차)";
        public const string MARKING_AUTH_DATE2 = "인증일\n(2차)";
        public const string MARKING_RESULT2 = "Pass/Fail\n(2차)";
        public const string MARKING_REQ_DATE3 = "신청일\n(3차)";
        public const string MARKING_AUTH_DATE3 = "인증일\n(3차)";
        public const string MARKING_RESULT3 = "Pass/Fail\n(3차)";
        public const string MARKING_REQ_DATE4 = "신청일\n(4차)";
        public const string MARKING_AUTH_DATE4 = "인증일\n(4차)";
        public const string MARKING_RESULT4 = "Pass/Fail\n(4차)";

        public const string SETTING_REQ_DATE1 = "S.신청일\n(1차)";
        public const string SETTING_AUTH_DATE1 = "S.인증일\n(1차)";
        public const string SETTING_RESULT1 = "S.Pass/Fail\n(1차)";
        public const string SETTING_REQ_DATE2 = "S.신청일\n(2차)";
        public const string SETTING_AUTH_DATE2 = "S.인증일\n(2차)";
        public const string SETTING_RESULT2 = "S.Pass/Fail\n(2차)";
        public const string SETTING_REQ_DATE3 = "S.신청일\n(3차)";
        public const string SETTING_AUTH_DATE3 = "S.인증일\n(3차)";
        public const string SETTING_RESULT3 = "S.Pass/Fail\n(3차)";

        public const string NOZZLE_NO = "Nozzle No";
        public const string EQP_ID = "EQP ID";
        public const string BIM_ID = "BIM ID";
        //SQLite DB Name
        public const string DB_NAME_RESULT_CHECK = "jbmm.sds";

        //DB_NAME_RESULT_CHECK Tables
        public const string TABLE_NAME_RESULT = "CheckResult";

        public const string TABLE_NAME_X1 = "X1DiffRawData";
        public const string TABLE_NAME_X21 = "X21DiffRawData";
        public const string TABLE_NAME_X22= "X22DiffRawData";

        public const string JDBC_TABLE_NAME_BIM_X1 = "x1_bim_mgm";
        public const string JDBC_TABLE_NAME_BIM_X2_1 = "x2_1_bim_mgm";
        public const string JDBC_TABLE_NAME_BIM_X2_2 = "x2_2_bim_mgm";
        public const string JDBC_TABLE_NAME_BIM_A1 = "a1_bim_mgm";
        public const string JDBC_TABLE_NAME_BIM_MANUAL = "manual_bim_mgm";
        public const string JDBC_TABLE_NAME_LAYOUT_MAIN = "layout_main";
        public const string JDBC_TABLE_NAME_LAYOUT_SUB = "layout_sub";
        public const string JDBC_TABLE_NAME_SETTING = "setting";
        public const string JDBC_TABLE_NAME_DBINFO = "db_base_info";
        public const string filename_DB_MODELING = "modeling2.sds";
        public const string filename_DB_PRIMITIVE = "primitive.sds";
        public const string MODELING_TABLE_NAME_HU_RESULT = "HUResult";
        public const string MODELING_TABLE_NAME_PRIMITIVE_DATA = "PrimitiveData";
        public const string MODELING_TABLE_NAME_REGISTER = "Register";
        public const string MODELING_TABLE_NAME_SETTING = "Setting";
        public const string MODELING_TABLE_NAME_RAW_CON = "POC";
        public const string MODELING_TABLE_NAME_RAW_INS = "RawIns";
        public const string MODELING_TABLE_REF_BIM_COUNT = "RefBIMCount";

        public const string filename_DB_FW_MODELING = "fwmodeling.sds";

        public const string S_UT_GROUP = "S: Utility Group";
        public const string S_TAG = "S: Tag";
        public const string S_CON_GUID = "S: Connector GUID";
        public const string S_CON_NAME = "S: Connector Name";
        public const string S_CON_USE = "S: Connector Use";
        public const string S_STATUS = "Status";
        public const string S_NAME = "S: Name";
        public const string T_TAG = "T: Tag";
        public const string T_CON_TAG = "T: Connection Tag";
        public const string S_CON_UT = "S: Connected Utility";
        public const string T_CON_UT = "T: Connected Utility";
        public const string T_UT = "T: Utility";
        public const string S_UT = "S: Utility";
        public const string T_LN = "T: Lateral Number";
        public const string S_CONNETOR_TAG = "S: Connector Tag";
        public const string ISSUE = "이슈사항 기입\nISSUE内容";
        public const string HOOKUP_NUMBER = "Hookup Number";
        public const string S_MODULE_NAME = "S: Module Name";
        public const string S_POC_NO = "S: POC No";
        public const string S_SUBDIVISION1 = "S: Subdivision 1";
        public const string S_SUBDIVISION2 = "S: Subdivision 2";
        public const string T_DIVISION = "T: Division";
        public const string T_SUBDIVISION1 = "T: Subdivision 1";
        public const string T_SUBDIVISION2 = "T: Subdivision 2";
        public const string T_NAME = "T: Name";
        public const string FEEDBACK = "피드백 내용";
        public const string S_CONCODE = "S: Construction Code";
        public const string S_GUID = "S: GUID";
        public const string T_GUID = "T: GUID";
        public const string S_CON_SIZE = "S: Size";
        public const string T_MODULENAME = "T: Module Name";
        public const string T_POC_NO = "T: POC No";

        public const string HU_COMPAYNY = "설계사";
        public const string POC_CNT = "POC수량";
        public const string PASS = "PASS";
        public const string FAIL = "FAIL";

        public const string KOR = "ko-KR";
        public const string ENG = "en-US";
        public const string CHN = "zh-CN";

        public const string UNLINKED = "미연결";

        public const string TAG = "Tag";
        public const string OUTFIT = "W x D x H";
        public const string STATE = "State";

        public const string ID = "ID";

        public const string ORIGIN = "Origin";
                
        public const string filename = "FileKey";
        public const string CMP_COUNT = "Changed(BIM)";
        public const string S5D_COUNT = "NG(S5D)";
        public const string INS_ADD = "Add(i)";
        public const string INS_DEL = "Del(i)";
        public const string INS_MOD = "Mod(i)";
        public const string CON_ADD = "Add(c)";
        public const string CON_DEL = "Del(c)";
        public const string CON_MOD = "Mod(c)";

        public const string CHANGED_LN = "LN";
        public const string CHANGED_VL = "VL";
        public const string CHANGED_TG = "TG";
        public const string CHANGED_PX = "PX";
        public const string CHANGED_PY = "PY";
        public const string CHANGED_PZ = "PZ";
        public const string CHANGED_UT = "UT";

        public const string DIAMETER = "Diameter";

        public const string PJT_A1 = "A1";
        public const string PJT_X1 = "X1";
        public const string PJT_X2_PH1 = "X2-PH1";
        public const string PJT_X2_PH2 = "X2-PH2";

        public const string CHANGED = "Changed";
        public const string CHANGED_PCT = "Changed(%)";
        public const string DETAILS = "Details";
        public const string TOTAL = "Total";

        /// <summary>jSearchmk 구형 CompareResult (By SDS JCS 요약).</summary>
        public const string CMP_SCHEMA_LEGACY = "legacy";
        /// <summary>jSearchmk 신형 CompareResult (CompareExcelSummaryWriter).</summary>
        public const string CMP_SCHEMA_MODERN = "modern";

        public const int MENU_INPUT = 0;
        public const int MENU_CHART = 1;
        public const int MENU_QUERY = 2;
        public const int MENU_SETTING = 3;
        public const int MENU_CRAFT = 3;
        public const int MENU_FILEQUERY = 4;

        public const string ALL = "ALL";

        public const string FILEKEY = "FileKey";
        public const string REVIT_ID = "Revit ID";

        public const string UPDATED_TIME = "DATE";

#if SVDI
        public const string FILEPATH_FOR_MODELING = "X:\\SDS\\555. Common\\Modeling\\";
#else
        public const string FILEPATH_FOR_MODELING = "D:\\SDS\\555. Common\\Modeling\\";
#endif

        public static string[] DataHeader = {
            filename,
            LINE,
            CHANGED,
            TOTAL,
            RESULT,
            CMP_COUNT,
            S5D_COUNT,
            INS_ADD,
            INS_DEL,
            INS_MOD,
            CON_ADD,
            CON_DEL,
            CON_MOD
        };

        public static string[] SingleInsCheckHeader = {
            filename,
            INSTANCE_ID,
            BIM_ID,
            INSTANCE_NAME,
            STATE,
            RESULT,
            REMARK
        };

        public static string[] SingleInsQueryHeader = {
            NO,
            FILEKEY,
            REVIT_ID,
            INSTANCE_ID,
            INSTANCE_NAME,
            STATE,
            RESULT,
            CHANGED,
            UPDATED_TIME
        };

        public static string[] FileQueryHeader = {
            NO,
            PROJECT,
            FILEKEY,
            "Changed(%)",
            "BIM Count",
            "Changed",
            "MisMatched",
            "InsChanged",
            "ConChanged",
            "Result",
            "UpdateDate"
        };

        public static string[] S5DIRNeedReadHeader = {
            INSTANCE_ID,
            INSTANCE_NAME,
            ID,
            ORIGIN,
            LATERAL_NUMBER,
            UTILITY,
            COORDINATE_X, 
            COORDINATE_Y,
            COORDINATE_Z,
            TAG
        };

        public static string[] S5DCRNeedReadHeader = {
            S5D_CON_BIM_ID,
            S5D_C_NAME,
            S5D_NOZ_BDI,
            S5D_CON_SIZE,
            S5D_CON_INFO
        };

        public static string[] DELnADDInsHeader = {
            INSTANCE_ID,
            INSTANCE_NAME
        };

        public static string[] ModifyInsHeader = {
            INSTANCE_ID,
            INSTANCE_NAME,
            COORDINATE_X,
            COORDINATE_Y,
            COORDINATE_Z,
            OUTFIT,
            LATERAL_NUMBER,
            TAG,
            UTILITY,
            CHANGED,
            CHANGED_PCT,
            DETAILS
        };

        public static string[] ModifyConHeader = {
            INSTANCE_ID,
            INSTANCE_NAME,
            COORDINATE_X,
            COORDINATE_Y,
            COORDINATE_Z,
            DIAMETER,
            BIM_NOZ_BDI,
            BIM_NOZ_INFO,
            CHANGED,
            CHANGED_PCT,
            DETAILS
        };

        /// <summary>신·구형 Compare 상세 시트에서 공통으로 찾는 헤더(이름 매칭용).</summary>
        public static string[] CmpDetailInsHeaders = {
            INSTANCE_ID,
            INSTANCE_NAME,
            COORDINATE_X,
            COORDINATE_Y,
            COORDINATE_Z,
            OUTFIT,
            LATERAL_NUMBER,
            TAG,
            UTILITY,
            CHANGED,
            CHANGED_PCT,
            DETAILS
        };

        public static string[] CmpDetailConHeaders = {
            INSTANCE_ID,
            INSTANCE_NAME,
            COORDINATE_X,
            COORDINATE_Y,
            COORDINATE_Z,
            DIAMETER,
            BIM_NOZ_BDI,
            BIM_NOZ_INFO,
            CHANGED,
            CHANGED_PCT,
            DETAILS
        };

        public static string[] HISTORY_OF_HU_CHECK =
        {
            "검수일\n检查日",
            "내용\n内容",
            "검수 POC 수량\n检查POC的数量",
            "PASS",
            "FAIL",
            "설계사이슈\n设计师ISSUE",
            "업체명\n公司名称",
            "검수담당자\n检查担当"
        };

        public static string[] RESULT_REPORT_HEADER = //검수 및 업로드 공용
        {
            S_UT_GROUP,
            S_TAG,
            S_NAME,
            S_GUID,
            S_CON_GUID,
            S_CON_NAME,
            S_CON_USE,
            S_STATUS,
            T_NAME,
            T_GUID,
            T_TAG,
            T_CON_TAG,
            S_UT,
            S_CON_UT,
            T_CON_UT,
            T_UT,
            T_LN,
            ISSUE,
            "검수자(설계)\n检查人(设计师)", //검수자 설계가 있는 항만 설계사 훅업검수 용도로
            FEEDBACK
        };

        public static string[] CONNECTOR_REPORT_HEADER =
        {
            S_UT_GROUP,
            S_TAG,
            S_NAME,
            S_GUID,
            S_CON_GUID,
            S_CON_NAME,
            S_CON_USE,
            S_STATUS,
            T_NAME,
            T_GUID,
            T_TAG,
            T_CON_TAG,
            S_UT,
            S_CON_UT,
            T_CON_UT,
            T_UT,
            T_LN,
            S_CONNETOR_TAG,
            S_MODULE_NAME,
            S_POC_NO,
            S_SUBDIVISION1,
            S_SUBDIVISION2,
            T_DIVISION,
            T_SUBDIVISION1,
            T_SUBDIVISION2,
            S_CON_SIZE,
            T_MODULENAME,
            T_POC_NO
        };

        public static string[] INSTANCE_REPORT_HEADER =
        {
            HOOKUP_NUMBER,
        };

        public static string[] RAW_RESULT_HEADER =
        {
            S_UT_GROUP,
            S_TAG,
            S_NAME,
            S_GUID,
            S_CON_GUID,
            S_CON_NAME,
            S_CON_USE,
            S_STATUS,
            T_NAME,
            T_GUID,
            T_TAG,
            T_CON_TAG,
            S_UT,
            S_CON_UT,
            T_CON_UT,
            T_UT,
            T_LN,
            S_CONNETOR_TAG,
            S_MODULE_NAME,
            S_POC_NO,
            S_SUBDIVISION1,
            S_SUBDIVISION2,
            T_DIVISION,
            T_SUBDIVISION1,
            T_SUBDIVISION2,
            S_CON_SIZE,
            T_SUBDIVISION2,
            S_CON_SIZE,
            T_MODULENAME,
            T_POC_NO,
            "검수자(SDS)",
            "이슈사항 기입"
        };

        public static string[] HU_RESULT_VIEW_HEADER = //23.03.14 EDM 관리 list 양식과 통일화 진행
        {
            EQID,
            HU_COMPAYNY,
            POC_CNT,
            PASS,
            FAIL,
            "연결관계",
            "연결정보",
            "Utility",
            "검수내용상이",
            "검수누락",
            "설계사 이슈",
            "기준정보 이슈",
            "휴먼체크",
            "POC수량 정합성",
            //"(후)설계사 POC",
            //"(후)기타 이슈",
            //"(후)기준정보",
            "비고",
            //"설계사 Pass"
        };

        public static string[] HU_RESULT_VIEW_HEADER_FOR_UPLOAD = //23.03.14 EDM 관리 list 양식과 통일화 진행
        {
            EQID,
            HU_COMPAYNY,
            "검수차수",
            "구분",
            "계획/계획외",
            "접수일자",
            "검수일자",
            POC_CNT,
            PASS,
            FAIL,
            "연결관계",
            "연결정보",
            "Utility",
            "검수내용상이",
            "검수누락",
            "설계사 이슈",
            "기준정보 이슈",
            //"(후)설계사 POC",
            //"(후)기타 이슈",
            //"(후)기준정보",
            "비고",
            //"설계사 Pass"
        };
    }

    public enum UPDATE_LV_MODE : int
    {
        CMP_RESULT = 1,
        S5D_INS,
        S5D_CON
    }

    public enum CMP_RESULT_SHEET_INDEX : int
    {
        REPORT = 0,
        DEL_INS,
        ADD_INS,
        MOD_INS,
        DEL_CON,
        ADD_CON,
        MOD_CON
    }

    public enum S5D_CON_INDEX : int //S5DCRNeedReadHeader 와 순서가 일치해야 한다
    {
        INSTANCE_ID,
        INSTANCE_NAME,
        BDI,
        SIZE,
        INFO
    }

    public enum S5D_INS_INDEX : int //S5DIRNeedReadHeader
    {
        INSTANCE_ID,
        INSTANCE_NAME,
        ID,
        ORIGIN,
        LATERAL_NUMBER,
        UTILITY,
        COORDINATE_X,
        COORDINATE_Y,
        COORDINATE_Z,
        TAG
    }

    public enum CMP_INS_INDEX: int
    {
        ID,
        NAME,
        X,
        Y,
        Z,
        OUTFIT,
        LN,
        TAG,
        UT,
        CHANGED,
        DETAILS,

        MAX
    }

    public enum CMP_CON_INDEX : int
    {
        ID,
        NAME,
        X,
        Y,
        Z,
        DIAMETER,
        BDI,
        INFO_DEFINE,

        MAX
    }

    public class ChartResultData
    {
        public string pjt;//line
        public string filekey;

        public int changedPer = 0;
        public int totalCount = 0;

        public int totalChanged = 0;
        public int totalMismatched = 0;

        public int instanceChanged = 0;
        public int conncetorChanged = 0;

        public string result;

        public string updateDate;
    }    

    public class ConnectorRawData
    {
        public long uniqueID;
        public long instanceId;
        public string instanceName;
        public string state;
        public double x;
        public double y;
        public double z;
        public double diameter;
        public string bdi;
        public string information;
        public string changed;

        public string verifyResult;

        public int nozzleNum;

        public ConnectorRawData() { }

        private int GetNozzleNum(string bdi)
        {
            if (string.IsNullOrEmpty(bdi)) return 0;

            if (bdi.Length < 4) return 0;

            var num = bdi.Substring(bdi.Length - 3);

            if (Int32.TryParse(num, out int ret))
            {
                return ret; 
            }

            return 0;
        }

        private long GetConnectorUniqueID(long id, string bdi)
        {
            // return 0인 경우 compare시 거른다

            // Connector 고유 정보
            //Nozzle 번호에 문제 있는 경우도 거른다
            if (string.IsNullOrEmpty(bdi) || bdi.Length < 4) return 0; //"-" 걸러짐
            if (!bdi.Substring(bdi.Length - 3, 3).All(char.IsDigit)) return 0; //BDI 뒤 세자리 숫자가 아닌경우도 pass

            // connector의 key 값은 instance id + nozzle no 조합 키 사용
            string key = id.ToString() + bdi.Substring(bdi.Length - 3, 3);

            // instance id + nozzle no
            if (Int64.TryParse(key, out long ret))
            {
                return ret;
            }

            return id;
        }
        /*
        private void GetPocKey(long instanceId, string bdi)
        {
            if (string.IsNullOrEmpty(bdi) || bdi.Length < 4) { return;}

            // connector의 key 값은 instance id + nozzle no 조합 키 사용
            string key = instanceId.ToString() + bdi.Substring(bdi.Length - 3, 3);

            // instance id + nozzle no
            this.pocKey = long.Parse(key);            
        }
        */

        public ConnectorRawData(long instanceId, string instanceName, string state)
        {
            this.instanceId = instanceId;
            this.instanceName = instanceName;
            this.state = state;
        }

        public ConnectorRawData(long instanceId, string instanceName, string state, double diameter, string bdi, string info, string changed = "")
        {
            this.instanceId = instanceId;
            this.instanceName = instanceName;
            this.state = state;
            this.diameter = diameter;
            this.bdi = bdi;
            this.information = info;
            this.changed = changed;
            this.nozzleNum = GetNozzleNum(bdi);
            this.uniqueID = GetConnectorUniqueID(instanceId, bdi);
        }
    }

    public class InspectReqFile
    {
        //- 엑셀로부터 읽어오는 기본 정보
        public string Pjt;
        public string EQPID;
        public string Company; //훅업사
        public string filename; //요청 파일 이름
        public string FilePath; //파일 path
        public string Messages; //"검수 이후 업로드 가능"; "엑셀 Null"; 
        public string CheckResult; //"UPLOAD 가능";  "정상"; "파일명 규칙 오류" 등

        //-Plan과 대조할 정보
        public string EQPCategory; //ETCH, CVD 등 카테고리 분류 from DB
        public string HUorFU; //훅업 or 후반영

        //- 통계 집계 정보
        public string Status; //PASS or FAIL
        public int Point; //검수점수
        public int AllConnectors; //파일 내 모든 커넥터 (breakdown x)
        public int AllFails; //파일 내 모든 Fail (breakdown x)
        public int AllPipes; //파일 내 모든 설계 pipe 
        public int AllEquipments; //파일 내 설비 수 (메인, PCS, GCS설비 등)
        public int NonModelingPOCs; //미설계 커넥터 수 (단, 3차 전기 미사용 등은 제외)
        public int AllUsedUTs; //파일 내 모든 설비의 정의된 UT 수
        public int HumanChecks; //휴먼 체크 수

        //- 검수 결과 관련 정보
        public string Series; //검수 차수
        public string HUType; //신규/개조
        public string HUPlan; //계획외 정보
        public int ModelingConnectors; //설계사 금회 작업한 커넥터 수
        public int ModelingPass; //설계사 금회 작업한 커넥터 수 중 pass수량
        public int ModelingFails; //설계사 금회 작업한 커넥터 수 중 fail수량
        public int FailTypeLinkStatus; //설계사 이슈(연결관계)
        public int FailTypeLinkInfo; //설계사 이슈(연결정보)
        public int FailTypeUT; //설계사 이슈(UT)
        public int FailTypeDifferences; //설계사 이슈(검수내용상이)
        public int FailTypeOmit; //설계사 이슈(검수누락)
        public int FailTypeStandard; //기준정보 이슈(설비 이슈)

        //- 요청 및 검수일자 검수자 정보
        public string LastReqDate; //마지막 요청 일자 
        public string LastReqChecker; //마지막 요청자
        public string LastInspectDate; //마지막 검수 일자
        public string LastInspector; //마지막 검수자        

        //- 메인설비 정보
        public string MainEQPName;
        public int MainEQPPOCs;
        public int MainEQPUTs;
        public int MainEQPPipes;
        public int MainEQPNonModelingPOCs;
        public string MainEQPGUID; //명칭 변경 이후로도 찾기 위해 필요

        //- 내부 프로세스 용도 데이터
        public List<SheetReadData> srdList;
        public List<HU_HISTORY> history; //검수이력
        public List<CONNECTORS> modelingResult; //검수결과
        public List<CONNECTORS> connectorReport;
        public List<MEP_INSTANCE> instanceReport; //훅업 검수 시 instance 리포트 불필요

        //- 엑셀 업데이트용 버퍼
        public string[,] write_excel;

        //- 파일 사이즈 ( 2MB 이상에 대해 warning 용도 )
        public long fileSize; //fileSize

        public string status; //내부로직 체크용 status

        public InspectReqFile()
        {
            srdList = new List<SheetReadData>();
            history = new List<HU_HISTORY>();
            modelingResult = new List<CONNECTORS>();
            connectorReport = new List<CONNECTORS>();
            //instanceReport = new List<MEP_INSTANCE>();
        }
    }

    public class MEP_INSTANCE
    {
        public int InstanceID;
        public string HookUpNumber;
    }

    [Serializable]
    public class CONNECTORS
    {
        public int dataNo;
        public int totalInvalidCount;
        public int invalidCountForHU;
        public string InspectResult;
        public string feedback;

        public string status;
        public string connectorUse;
        public string connectorName;
        public string sTag;
        public string tTag;
        public string tConnectionTag;
        public string cGUID;
        public string sUT;
        public string sConnectedUT;
        public string tConnectedUT;
        public string tUT;
        public string tUTinLN; //UT
        public string sUTGroup;
        public string sConnectorTag;
        public string HUResult;
        public string tName;
        public string sModuleName;
        public string sPOCNo;
        public string sSubDivision1;
        public string sSubDivision2;
        public string tDivision;
        public string tSubDivision1;
        public string tSubDivision2;
        public string sName;

        public string sGUID;
        public string tGUID;

        public string ModelerComments;

        public string sConSize;
        public string tModuleName;
        public string tPOCNo;

        public string Modeler;

        public string UpdateDate;
        public string Project;

        public string EQPID;
    }

    public static class Extensions
    {
        public static List<T> Clone<T>(this List<T> list)
        {
            BinaryFormatter formatter = new BinaryFormatter();
            MemoryStream stream = new MemoryStream();
            formatter.Serialize(stream, list);
            stream.Position = 0;
            return (List<T>)formatter.Deserialize(stream);
        }
    }

    public struct HURegister
    {
        public int ID { get; set; }
        public int CheckfilenameRuleCount { get; set; }
        public int CheckHookupRuleCount { get; set; }
        public int CheckUploadRuleCount { get; set; }
        public int UploadFileCount { get; set; }
        public int ExcelDownloadCount { get; set; }
    }

    public struct HUSetting
    {
        public int ID { get; set; }
        public string LastLoadFilePath { get; set; }
        public string LastUploadFilePath { get; set; }
        public string LastCheckerName { get; set; }
        public string LastSelectRadio { get; set; }
        public string DBPath { get; set; }
    }

    public class SheetData
    {
        public string valid;
        public string[] header;
        public string[,] data;
    }

    public enum DB_UPLOAD_TYPE
    {
        DIRECT, //일반 검수 이후 정상 결과만 바로 DB 업로드 (커넥터는 건들지 않음)
        MANUAL, //일반 검수 이후 휴먼체크 부분만 바로 DB 업로드 (커넥터는 건들지 않음)
        BULK    //raw 커넥터 데이터로 검수 후 DB 업로드 (검수 결과 및 커넥터 모두 업로드) 
    }

    public class HUViewResultData
    {
        public string EQPID { get; set; }
        public string ModelingCompany { get; set; }
        public string PJT { get; set; }
        public string EQPCategory { get; set; }
        public string CheckResult { get; set; }
        public int Equipments { get; set; }
        public int Pipes { get; set; }
        public int NonModelingPOCs { get; set; }
        public int UsedUTs { get; set; }
        public int Connectors { get; set; }
        public int Point { get; set; }
        public int Fails { get; set; }
        public int Manuals { get; set; }
        public string LastCheckDate { get; set; }
        public string LastReqDate { get; set; }
        public string filename { get; set; }
        public string ErrorMsg { get; set; }
        public int MainNonModelingPOCs { get; set; }
        public int MainPipes { get; set; }
        public int MainPOCs { get; set; }
        public string Series { get; set; }
        public string HUType { get; set; }
        public string HUPlan { get; set; }
        public int ModelingPOCs { get; set; }
        public int Pass { get; set; }
        public int ModelingPass { get; set; }
    }

    [Serializable]
    public class UTMapping
    {
        public string Project { get; set; }
        public string SourceUT { get; set; }
        public string TargetUT { get; set; }
        public string UTinLN { get; set; }
    }

    public class HU_HISTORY
    {
        public string CheckDate;
        public string CheckTitle;
        public string CheckPOCs;
        public string Pass;
        public string Fail;
        public string ModelerIssues;
        public string ModelerCompany;
        public string CheckerName;
    }

    public class UserAccount
    {
        public string Name { get; set; }
        public int ID { get; set; }
        public string LastLoadFilePath { get; set; }
        public string LastUploadFilePath { get; set; }
        public string LastCheckerName { get; set; }
        public string LastSelectRadio { get; set; }
        public string DBPath { get; set; }
    }

    public class ReferBIMCount //EDM 관리중인 BIM 이력
    {
        public string Line { get; set; }
        public string filename { get; set; }
        public string FileKey { get; set; }
        public int TotalCount { get; set; }        
        public int Instance { get; set; }
        public int Connector { get; set; }
        public string LastConvertedDate { get; set; }
        public string UpdateDate { get; set; }
    }

    public class InstanceRawData
    {
        //public long instanceId;
        public string instanceId; //5D id
        public string instanceName;
        public string state;
        public double x;
        public double y;
        public double z;
        public string outfit;
        public string ln;
        public string tag;
        public string ut;
        //public long originalRevitID; //revit id
        public string originalRevitID; //revit id
        public string origin;
        public string changed;
        public string updateTime;
        public int nozzleNumber;
        public string fileKey;

        public string verifyResult;

        public InstanceRawData() { }
        //instance id long -> string
        /*
        public InstanceRawData(long instanceId, string instanceName, string state)
        {
            this.instanceId = instanceId;
            this.instanceName = instanceName;
            this.state = state;
        }

        public InstanceRawData(long instanceId, string instanceName, long originalRevitID, string origin)
        {
            this.instanceId = instanceId;
            this.instanceName = instanceName;
            this.originalRevitID = originalRevitID;
            this.origin = origin;
        }

        public InstanceRawData(long instanceId, string instanceName, string state, double x, double y, double z, string outfit, string ln, string tag, string ut, long originalRevitID, string origin, string changed = "")
        {
            this.instanceId = instanceId;
            this.instanceName = instanceName;
            this.state = state;
            this.x = x;
            this.y = y;
            this.z = z;
            this.outfit = outfit;
            this.ln = ln;
            this.tag = tag;
            this.ut = ut;
            this.originalRevitID = originalRevitID;
            this.origin = origin;
            this.changed = changed;
        }
        */
        

        
        public InstanceRawData(string instanceId, string instanceName, string state)
        {
            this.instanceId = instanceId;
            this.instanceName = instanceName;
            this.state = state;
        }

        public InstanceRawData(string instanceId, string instanceName, string originalRevitID, string origin)
        {
            this.instanceId = instanceId;
            this.instanceName = instanceName;
            this.originalRevitID = originalRevitID;
            this.origin = origin;
        }

        public InstanceRawData(string instanceId, string instanceName, string state, double x, double y, double z, string outfit, string ln, string tag, string ut, string originalRevitID, string origin, string changed = "")
        {
            this.instanceId = instanceId;
            this.instanceName = instanceName;
            this.state = state;
            this.x = x;
            this.y = y;
            this.z = z;
            this.outfit = outfit;
            this.ln = ln;
            this.tag = tag;
            this.ut = ut;
            this.originalRevitID = originalRevitID;
            this.origin = origin;
            this.changed = changed;
        }
        
    }
}
