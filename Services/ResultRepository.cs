using System;
using System.Collections.Generic;
using System.Globalization;
using MaterialSkinTemplate;

namespace JBAM.Services
{
    /// <summary>
    /// 검증 결과 / 원시 데이터 SQLite 저장소.
    /// </summary>
    public class ResultRepository
    {
        private readonly SQLite _db;
        private readonly Util _util;
        private readonly Action<string> _log;
        private readonly Action<string> _error;

        public ResultRepository(SQLite db, Util util, Action<string> log, Action<string> error)
        {
            _db = db;
            _util = util;
            _log = log;
            _error = error;
        }

        public void InsertRawData(List<CheckFileData> list)
        {
            foreach (var file in list)
            {
                string targetTable = Define.TABLE_NAME_X1;
                if (file.pjt.Equals(Define.PJT_X2_PH1)) targetTable = Define.TABLE_NAME_X21;
                else if (file.pjt.Equals(Define.PJT_X2_PH2)) targetTable = Define.TABLE_NAME_X22;

                _log($"Target Table: {targetTable}");

                var queryList = new List<string>();
                foreach (var e in file.cmpInstanceSet)
                {
                    string query = $"'{file.filekey}', '{e.instanceId}', '{_util.GetEmptyNullDefaultString(e.instanceName)}', '{e.state}', '{e.originalRevitID}', " +
                        $"'{_util.GetEmptyNullDefaultString(e.changed)}'," +
                        $"'{_util.GetEmptyNullDefaultString(e.verifyResult)}', '{DateTime.Today.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture)}'";
                    _log(query);
                    queryList.Add(query);
                }

                if (!_db.InsertList(targetTable, queryList))
                    _error("DB INSERT ERROR!");
            }
        }

        public void UpdateResultData(List<CheckFileData> list)
        {
            var queryList = new List<string>();
            foreach (var fd in list)
            {
                int refBIMCount = _db.SelectSingleOut2($"select TotalCount from RefBIMCount where FileKey like '{fd.filekey}%'");
                string query = $"'{fd.pjt}', '{fd.filekey}', '{fd.changedPer}', '{refBIMCount}', '{fd.totalCmpChanged}'," +
                    $"'{fd.totalS5dMisMatched}', '{fd.cmpInsDel + fd.cmpInsAdd + fd.cmpInsMod}', '{fd.cmpConDel + fd.cmpConAdd + fd.cmpConMod}'," +
                    $"'{fd.result}', '{DateTime.Today.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture)}'";
                queryList.Add(query);
            }

            if (!_db.InsertList(Define.TABLE_NAME_RESULT, queryList))
                _error("DB INSERT ERROR!");
        }

        public int GetRefBimCount(string filename, int org)
        {
            var num = _db.SelectSingleOut2($"select TotalCount from RefBIMCount where FileKey like '{filename}%'");
            return num < 5000 ? org : num;
        }
    }
}
