using System;
using System.Collections.Generic;

namespace JBAM.Services
{
    /// <summary>
    /// CMP Instance/Connector 검증 로직 (UI와 분리).
    /// </summary>
    public class VerificationService
    {
        private readonly Func<string, string, bool> _isMatched;
        private readonly Func<string, string, bool> _isMatchedLn;
        private readonly Func<string, string, bool> _contains;
        private readonly Action<string> _log;
        private readonly Action<string> _error;

        public VerificationService(
            Func<string, string, bool> isMatched,
            Func<string, string, bool> isMatchedLn,
            Func<string, string, bool> contains,
            Action<string> log,
            Action<string> error)
        {
            _isMatched = isMatched;
            _isMatchedLn = isMatchedLn;
            _contains = contains;
            _log = log;
            _error = error;
        }

        public bool Verify(MaterialSkinTemplate.CheckFileData fd)
        {
            if (fd.cmpInsAdd + fd.cmpInsDel + fd.cmpInsMod > 0)
            {
                if (fd.s5dInstanceSet == null || fd.s5dInstanceSet.Count == 0)
                {
                    _error($"Should read instance report file FIRST! {fd.filekey}");
                    return false;
                }

                _log($"{fd.filename} => INS: {fd.s5dInstanceSet.Count}EA, CON: {fd.s5dConnectorSet.Count}EA");

                foreach (var rvt_ins in fd.cmpInstanceSet)
                {
                    if (rvt_ins.state.Equals(MaterialSkinTemplate.Define.ADD))
                    {
                        var tag = fd.s5dInstanceSet.Find(x => x.originalRevitID == rvt_ins.instanceId);
                        if (tag == null)
                        {
                            _log($"NOT MATCHED! Excel:{rvt_ins.instanceId} FRM: NULL");
                            fd.s5dInsAddMisMatched++;
                            rvt_ins.verifyResult = $"iADD";
                            fd.InstanceNGList.Add(rvt_ins);
                        }
                        else
                        {
                            rvt_ins.originalRevitID = tag.instanceId;
                            rvt_ins.changed = "Added";
                            rvt_ins.verifyResult = "OK";
                        }
                    }
                    else if (rvt_ins.state.Equals(MaterialSkinTemplate.Define.DEL))
                    {
                        var tag = fd.s5dInstanceSet.Find(x => x.originalRevitID == rvt_ins.instanceId);
                        if (tag != null)
                        {
                            fd.s5dInsDelMisMatched++;
                            rvt_ins.verifyResult = $"iDEL";
                            fd.InstanceNGList.Add(rvt_ins);
                        }
                        else
                        {
                            rvt_ins.originalRevitID = rvt_ins.instanceId;
                            rvt_ins.changed = "Deleted";
                            rvt_ins.verifyResult = "OK";
                        }
                    }
                    else if (rvt_ins.state.Equals(MaterialSkinTemplate.Define.MOD))
                    {
                        var matched = fd.s5dInstanceSet.Find(x => x.originalRevitID == rvt_ins.instanceId);
                        if (matched != null)
                        {
                            if (!_isMatchedLn(matched.ln, rvt_ins.ln))
                                _log($"mimatched LN!!! mathced:{matched.ln} vs rvt_ins:{rvt_ins.ln}");
                            if (!_isMatched(matched.tag, rvt_ins.tag))
                                _log($"mimatched tag!!! mathced:{matched.tag} vs rvt_ins:{rvt_ins.tag}");

                            if (!_isMatchedLn(matched.ln, rvt_ins.ln) || !_isMatched(matched.tag, rvt_ins.tag))
                            {
                                rvt_ins.verifyResult = $"iMOD S5D:{matched.ln}/{matched.tag} != BIM:{rvt_ins.ln}/{rvt_ins.tag}";
                                _log($"MisMatched! {rvt_ins.verifyResult}");
                                fd.s5dInsModMisMatched++;
                                fd.InstanceNGList.Add(rvt_ins);
                            }
                            else
                            {
                                rvt_ins.originalRevitID = matched.instanceId;
                                rvt_ins.verifyResult = "OK";
                            }
                        }
                        else
                        {
                            rvt_ins.verifyResult = $"iMIS";
                            _log($"<VerifyData>[INS]  NOT FIND! {rvt_ins.instanceId}");
                            fd.s5dInsModMisMatched++;
                            fd.InstanceNGList.Add(rvt_ins);
                        }
                    }
                }
            }

            if (fd.cmpConAdd + fd.cmpConDel + fd.cmpConMod > 0)
            {
                if (fd.s5dConnectorSet == null || fd.s5dConnectorSet.Count == 0)
                {
                    _error($"Should read connector report file FIRST! {fd.filekey}");
                    return false;
                }

                foreach (var rvt_ins in fd.cmpConnectorSet)
                {
                    if (rvt_ins.state.Equals(MaterialSkinTemplate.Define.MOD))
                    {
                        var matched = fd.s5dConnectorSet.Find(x =>
                            x.instanceId == rvt_ins.instanceId
                            && _contains(x.information, "nozzle")
                            && x.uniqueID == rvt_ins.uniqueID);

                        if (matched != null && !_isMatched(matched.bdi, rvt_ins.bdi))
                        {
                            rvt_ins.verifyResult = $"iMOD S5D:{matched.bdi} != BIM:{rvt_ins.bdi}";
                            _log($"MisMatched! {rvt_ins.verifyResult}");
                            fd.s5dConModMisMatched++;
                            fd.ConnectorNGList.Add(rvt_ins);
                        }
                    }
                }
            }

            fd.totalS5dMisMatched = fd.s5dInsAddMisMatched + fd.s5dInsDelMisMatched
                + fd.s5dInsModMisMatched + fd.s5dConModMisMatched;
            fd.result = fd.totalS5dMisMatched == 0 ? "OK" : "NG";
            return true;
        }
    }
}
