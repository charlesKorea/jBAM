using System;
using System.IO;
using System.Linq;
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
        GENERAL,
        ISSUE,
        SYSTEM,
        TEMP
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
            InitPathAndCleanup();
        }

        public LogClass(string path)
        {
            set.LogPath = path;
            InitPathAndCleanup();
        }

        public LogClass(LogSet s)
        {
            set = s;
            if (string.IsNullOrEmpty(set.LogPath))
                set.LogPath = Application.StartupPath;
            InitPathAndCleanup();
        }

        private void InitPathAndCleanup()
        {
            try
            {
                m_strCheckFolder = set.LogPath;
                if (!Directory.Exists(m_strCheckFolder))
                    Directory.CreateDirectory(m_strCheckFolder);

                m_strfilename = Path.Combine(m_strCheckFolder, DateTime.Now.ToString("yyyyMMdd") + ".log");

                // 실행 시 7일 이상 지난 로그 일괄 삭제
                DeleteOldLogFiles(m_strCheckFolder, TimeSpan.FromDays(7));
            }
            catch
            {
            }
        }

        /// <summary>
        /// retention 보다 오래된 *.log 파일을 삭제한다.
        /// </summary>
        public static void DeleteOldLogFiles(string dirPath, TimeSpan retention)
        {
            if (string.IsNullOrWhiteSpace(dirPath) || !Directory.Exists(dirPath))
                return;

            DateTime cutoff = DateTime.Now.Subtract(retention);
            foreach (string path in Directory.GetFiles(dirPath, "*.log"))
            {
                try
                {
                    var info = new FileInfo(path);
                    DateTime stamp = info.LastWriteTime;
                    // 파일명이 yyyyMMdd.log 이면 그 날짜도 사용
                    string name = Path.GetFileNameWithoutExtension(info.Name);
                    DateTime named;
                    if (name.Length >= 8 && DateTime.TryParseExact(
                            name.Substring(0, 8),
                            "yyyyMMdd",
                            null,
                            System.Globalization.DateTimeStyles.None,
                            out named))
                    {
                        if (named < stamp)
                            stamp = named;
                    }

                    if (stamp < cutoff)
                        File.Delete(path);
                }
                catch
                {
                }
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

        public bool WriteLog(string strMsg)
        {
            try
            {
                if (string.IsNullOrEmpty(m_strfilename))
                    InitPathAndCleanup();

                using (FileWriter = new StreamWriter(m_strfilename, true))
                {
                    FileWriter.Write(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + ": " + strMsg + "\r\n");
                    FileWriter.Flush();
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
