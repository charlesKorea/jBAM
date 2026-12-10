using System;

namespace JBAM.Models
{
    /// <summary>
    /// BIM FRM 그룹 매핑 데이터 (기존 MainForm 내 FRM_BIM_GROUP_DATA).
    /// </summary>
    public class FrmBimGroupData
    {
        public string BIMGroupName { get; set; }
        public string InstanceID { get; set; }
        public string NozzleUniqueID { get; set; }
        public string NozzleNo { get; set; }
        public Guid ConnectorGUID { get; set; }
        public string BIMID { get; set; }
        public string S5DID { get; set; }
        public string InstanceName { get; set; }
        public string ConnectorTag { get; set; }
        public string Utility { get; set; }
        public string Tag { get; set; }
        public string LateralNumber { get; set; }
        public string BDI { get; set; }
        public string ConInfo { get; set; }
        public double X { get; set; }
        public double Y { get; set; }
        public double Z { get; set; }
        public string Changed { get; set; }
    }

    /// <summary>
    /// 하위 호환용 별칭.
    /// </summary>
    public class FRM_BIM_GROUP_DATA : FrmBimGroupData
    {
    }
}
