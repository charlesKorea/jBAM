using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Data;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace MaterialSkinTemplate
{
    public struct LogSet
    {
        public string LogPath;
        public bool fWriteOn;
        public bool fWriteGeneral;
        public bool fWriteIssue;
        public bool fWriteTemp;
        public int nTargetID;
    }

    public enum LOG_TYPE
    {
        GENERAL, //일반적인 로그
        ISSUE,  //이슈에 대한 로그
        SYSTEM,  //시스템적인 에러 로그
        TEMP    //임시 개발자 확인 로그
    }

    public class LogClass
    {
        string m_strCheckFolder = "";
        string m_strfilename = "";

        LogSet set;

        System.IO.StreamWriter FileWriter = null;

        public LogClass()
        {
            set.LogPath = Application.StartupPath;

            m_strfilename = m_strCheckFolder + "//" + DateTime.Now.ToString("yyyyMMdd") + ".log";
        }

        public LogClass(string path)
        {
            set.LogPath = path;

            m_strfilename = m_strCheckFolder + "//" + DateTime.Now.ToString("yyyyMMdd") + ".log";
        }

        public LogClass(LogSet s)
        {
            set.LogPath = s.LogPath;

            try
            {
                m_strCheckFolder = set.LogPath;
                if (!System.IO.Directory.Exists(m_strCheckFolder))
                    System.IO.Directory.CreateDirectory(m_strCheckFolder);

                m_strfilename = m_strCheckFolder + "//" + DateTime.Now.ToString("yyyyMMdd") + ".log";

                string[] logfiles = Directory.GetFiles(set.LogPath, "*.*").Where(file => file.ToLower().EndsWith("log")).ToArray();

                //deleteOldLogFiles(set.LogPath, DateTime.Now.AddDays(-7).ToString("yyyyMMdd"));
            }
            catch
            {
                ;
            }            
        }

        private void deleteOldLogFiles(string dirPath, string strDate)
        {
            DirectoryInfo dirInfo = new DirectoryInfo(dirPath);

            DateTime fileCreatedTime;
            DateTime cmpTime = DateTime.ParseExact(strDate, "yyyyMMdd", null);
            foreach (FileInfo file in dirInfo.GetFiles().Where(file => file.Name.Contains("log")))
            {
                fileCreatedTime = file.CreationTime;

                if (DateTime.Compare(fileCreatedTime, cmpTime) > 0)
                    File.Delete(file.FullName);
            }
        }

        public void SetWriteFlag(bool flag)
        {
            set.fWriteOn = flag;   
        }

        public int GetTargerID()
        {
            return set.nTargetID;
        }

        private bool IsWriteON(LOG_TYPE type)
        {
            if (set.fWriteOn)
            {
                if (type == LOG_TYPE.GENERAL && set.fWriteGeneral)
                {
                    return true;
                }
                else if (type == LOG_TYPE.ISSUE && set.fWriteIssue)
                {
                    return true;
                }
                else if (type == LOG_TYPE.SYSTEM)
                {
                    return true;
                }
                else if (type == LOG_TYPE.TEMP)
                {
                    return true;
                }
            }

            return false;
        }

        public bool WriteLog(string strMsg)
        {
            try
            {                
                //if (IsWriteON(t) == true)
                {
                    FileWriter = new System.IO.StreamWriter(m_strfilename, true);

                    FileWriter.Write(DateTime.Now.ToString("yyyy-MM-dd hh:mm:ss") + ": " + strMsg + "\r\n");

                    FileWriter.Flush();
                    FileWriter.Close();
                }               
            }
            catch
            {
                return false;
            }

            return true;
        }
    }
}
