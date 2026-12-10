using System;
using System.Collections;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Text;
using System.IO;
using System.Diagnostics;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using X = Microsoft.Office.Interop.Excel; //별도 NuGet Packages download 필요
using System.Runtime.Serialization.Formatters.Binary;
using Microsoft.Office.Interop.Excel;
using Label = System.Windows.Forms.Label;
using Application = System.Windows.Forms.Application;
using Font = System.Drawing.Font;
using ListView = System.Windows.Forms.ListView;
using ComboBox = System.Windows.Forms.ComboBox;
//using Bunifu.UI.WinForms;
using System.Net.NetworkInformation;
using System.Security.Cryptography;
using Bunifu.UI.WinForms;
using System.ComponentModel;

using OfficeOpenXml;
using LicenseContext = OfficeOpenXml.LicenseContext;

//For UI Skin
using DataTable = System.Data.DataTable;
using System.Linq.Expressions;

namespace MaterialSkinTemplate
{
    public class Util
    {
        [DllImport("user32.dll", SetLastError = true)]
        static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        LogClass log;
        public Util()
        {
            LogSet set = new LogSet();
            set.fWriteOn = true;
            set.fWriteTemp = true;
            set.LogPath = Application.StartupPath + "\\Log\\";
            log = new LogClass(set);
        }

        //전역변수 선언
        public BinaryFormatter binaryFormatter = new BinaryFormatter();
        X.Application m_excel = null;

        //엑셀데이터 저장 list
        List<ExcelFileInfo> m_filelist = new List<ExcelFileInfo>();
        //List<ValidSheetCheck> m_vsclist = new List<ValidSheetCheck>();
        //List<SheetReadData> m_srdlist = new List<SheetReadData>();

        //모든 자체 제작 프로그램 내 기간 제한 설정 용도
        public static int expireYear = 2026;
        public static int expireMonth = 12;
        public static int expireDate = 31;

        public ListViewColumnSorter lvwColumnSorter = new ListViewColumnSorter();
        public System.Windows.Forms.ListView listview;

        private const string hash = "J-Labs2024SamsungSDS";

        public bool GetLicenseVerifiedUser(string MACAddress, out JLicenceUser user)
        {
            user = new JLicenceUser();

            string path = Application.StartupPath + "\\Lic\\jlab.lic";

            //dat파일에 읽어들일 데이터
            if (File.Exists(path))
            {
                foreach (var encrypted in File.ReadAllLines(path))
                {
                    var splited = MD5HashDecypt(encrypted).Split('_');

                    //MAC Check
                    if (splited[0].Equals(MACAddress))
                    {
                        user = new JLicenceUser(splited[0].Trim(), splited[1].Trim(), splited[2].Trim(), splited[3].Trim());

                        return true;
                    }
                }

                return false;
            }
            else
            {
                PopUp_Error("No License File!");
                return false;
            }
        }

        public string MD5HashDecypt(string val)
        {
            byte[] data = Convert.FromBase64String(val);
            using (MD5CryptoServiceProvider md5 = new MD5CryptoServiceProvider())
            {
                byte[] keys = md5.ComputeHash(UTF8Encoding.UTF8.GetBytes(hash));
                using (TripleDESCryptoServiceProvider tripDes = new TripleDESCryptoServiceProvider() { Key = keys, Mode = CipherMode.ECB, Padding = PaddingMode.PKCS7 })
                {
                    ICryptoTransform transform = tripDes.CreateDecryptor();
                    byte[] results = transform.TransformFinalBlock(data, 0, data.Length);
                    return UTF8Encoding.UTF8.GetString(results);
                }
            }
        }

        public string MD5HashEncrypt(string val)
        {
            byte[] data = UTF8Encoding.UTF8.GetBytes(val);
            using (MD5CryptoServiceProvider md5 = new MD5CryptoServiceProvider())
            {
                byte[] keys = md5.ComputeHash(UTF8Encoding.UTF8.GetBytes(hash));
                using (TripleDESCryptoServiceProvider tripDes = new TripleDESCryptoServiceProvider() { Key = keys, Mode = CipherMode.ECB, Padding = PaddingMode.PKCS7 })
                {
                    ICryptoTransform transform = tripDes.CreateEncryptor();
                    byte[] results = transform.TransformFinalBlock(data, 0, data.Length);
                    return Convert.ToBase64String(results, 0, results.Length);
                }
            }
        }

        public string GetExpiredDateValue()
        {
            return $"~ {expireYear}/{expireMonth}/{expireDate}";
        }

        public string GetLocalMacAddress()
        {
            return NetworkInterface.GetAllNetworkInterfaces().Where(nic => nic.OperationalStatus == OperationalStatus.Up && nic.NetworkInterfaceType != NetworkInterfaceType.Loopback)
                .Select(nic => nic.GetPhysicalAddress().ToString()).FirstOrDefault();
        }

        public void ListView_SetView(ListView lv)
        {
            listview = lv;
            listview.ListViewItemSorter = lvwColumnSorter;

            lvwColumnSorter.Order = SortOrder.Ascending;
            listview.FullRowSelect = true;
            listview.CheckBoxes = true;
        }

        public void ListView_SetHeader(List<string> header)
        {
            if (null != listview)
            {
                listview.BeginUpdate();

                listview.Columns.Clear();

                for (int i = 0; i < header.Count; i++)
                {
                    listview.Columns.Add(header[i], -1, HorizontalAlignment.Center);
                    listview.Columns[i].Width = -2;
                }

                listview.Columns[0].Width = 85;

                listview.EndUpdate();
            }
        }

        public void ListView_SetHeader(System.Windows.Forms.ListView lv, List<string> header)
        {
            if (null != lv)
            {
                lv.BeginUpdate();

                lv.Columns.Clear();

                for (int i = 0; i < header.Count; i++)
                {
                    lv.Columns.Add(header[i], -1, HorizontalAlignment.Center);
                    lv.Columns[i].Width = -2;
                }

                lv.Columns[0].Width = 85;

                lv.EndUpdate();
            }
        }


        // object casting 방법
        /*
         * m_utList = objList.Cast<UTMapping>().ToList(); (object -> custom class)
         * list.Cast<object>().ToList() (custom class -> object)
         */

        public void ListView_AutoResizeWholeColumns()
        {
            if (null != listview)
            {
                listview.AutoResizeColumns(ColumnHeaderAutoResizeStyle.ColumnContent);
                ListView.ColumnHeaderCollection cc = listview.Columns;
                for (int i = 0; i < cc.Count; i++)
                {
                    int colWidth = TextRenderer.MeasureText(cc[i].Text, listview.Font).Width + 10;
                    if (colWidth > cc[i].Width)
                        cc[i].Width = colWidth;
                }
            }
        }

        public void ListView_AutoResizeWholeColumns(ListView list)
        {
            if (null != list)
            {
                list.AutoResizeColumns(ColumnHeaderAutoResizeStyle.ColumnContent);
                ListView.ColumnHeaderCollection cc = list.Columns;
                for (int i = 0; i < cc.Count; i++)
                {
                    int colWidth = TextRenderer.MeasureText(cc[i].Text, list.Font).Width + 10;
                    if (colWidth > cc[i].Width)
                        cc[i].Width = colWidth;
                }
            }
        }

        public bool IsExpireDateCheck()
        {
            DateTime today = System.DateTime.Today;
            DateTime endday = new DateTime(expireYear, expireMonth, expireDate, 23, 59, 59);
            TimeSpan dayDiff = endday - today;  // 시간의 차이를 구할 때 TimeSpan 사용

            if (dayDiff.TotalDays < 0)
                return true;

            return false;
        }

        public string GetPathFromFilePath(string path)
        {
            if (string.IsNullOrEmpty(path)) return null;

            return path.Substring(0, path.LastIndexOf("\\"));
        }

        public DateTime GetBuildDateTime(System.Version version = null)
        {
            if (version == null)
                version = System.Reflection.Assembly.GetExecutingAssembly().GetName().Version;

            int day = version.Build;
            DateTime dtBuild = (new DateTime(2000, 1, 1)).AddDays(day);

            //int sec = version.Revision;

            return dtBuild;
        }

        public string GetDateFromString(string org)
        {
            if (string.IsNullOrEmpty(org))
                return org;

            if (DateTime.TryParse(org, out DateTime dt))
            {
                return dt.ToShortDateString();
            }

            return org;
        }

        public void CheckDuplicatedRunning()
        {
            System.Diagnostics.Process[] processes = null;
            string strCurrentProcess = System.Diagnostics.Process.GetCurrentProcess().ProcessName.ToUpper();
            processes = System.Diagnostics.Process.GetProcessesByName(strCurrentProcess);
            if (processes.Length > 1)
            {
                PopUp_Warning("The same application is already running!");
                Application.Exit();

                foreach (Process p in processes)
                {
                    p.Close();
                    p.Kill();
                }
            }
        }

        public void ReleaseExcelObject(object obj)
        {
            try
            {
                if (obj != null)
                {
                    Marshal.ReleaseComObject(obj);
                    obj = null;
                }
            }
            catch (Exception ex)
            {
                obj = null;
                throw ex;
            }
            finally
            {
                GC.GetTotalMemory(false);
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.GetTotalMemory(true);
            }
        }

        public string ConvertDataRowToString(object o)
        {
            if (string.IsNullOrEmpty(o.ToString()))
                return "-";
            else
                return o.ToString();
        }

        public int Convert5DMM2Int(string str)
        {
            if (string.IsNullOrEmpty(str))
                return -1;
            else
            {
                if (IsStringContains(str, "m"))
                {
                    int subIndex = str.Length - str.IndexOf("m");
                    if (subIndex >= 0)
                    {
                        string var = str.Substring(0, subIndex);
                        if (Int32.TryParse(var, out int ret))
                            return ret;

                        return -1;
                    }
                    else
                        return -1;
                }
                else
                {
                    if (Int32.TryParse(str, out int ret))
                        return ret;

                    return -1;
                }                
            }
        }

        public long ConvertDataRowToLong(object o)
        {
            if (string.IsNullOrEmpty(o.ToString()))
                return -1;
            else
                return Convert.ToInt64(o.ToString());
        }

        public int ConvertDataRowToInt(object o)
        {
            if (string.IsNullOrEmpty(o.ToString()))
                return -1;
            else
                return Convert.ToInt32(o.ToString());
        }

        public double ConvertDataRowToDouble(object o)
        {
            if (o == null || string.IsNullOrEmpty(o.ToString()))
                return -1;
            else
                return Convert.ToDouble(o.ToString());
        }

        public void UpdateCheckedListBoxData(CheckedListBox box, List<string> list)
        {
            if (null != box)
            {
                box.Items.Clear();
                if (list.Count > 0)
                {
                    list.Sort();

                    box.Items.Add("-Any");

                    foreach (string s in list)
                    {
                        if (!string.IsNullOrEmpty(s))
                        {
                            box.Items.Add(s);
                        }
                    }
                }                
            }
        }

        public void UpdateComboBoxData(ComboBox box, List<string> list)
        {
            if (null != box)
            {
                box.Items.Clear();
                if (list.Count > 0)
                {
                    list.Sort();

                    box.Items.Add("-Any");

                    foreach (string dat in list)
                    {
                        if (!string.IsNullOrEmpty(dat) && !box.Items.Contains(dat))
                            box.Items.Add(dat);
                    }

                    box.SelectedIndex = 0;
                }
            }
        }

        public void UpdateComboBoxData(ComboBox box, List<int> list)
        {
            list.Sort();

            box.Items.Clear();
            if (list.Count > 0)
            {
                //box.Items.Add("-All");

                foreach (int n in list)
                {
                    if (n == 0)
                        box.Items.Add("-");
                    else
                        box.Items.Add(n);
                }

                box.SelectedIndex = 0;
            }
        }

        public double SetRoundDoube(double value)
        {
            return (double)Math.Round(value, 2);
        }

        public string SetNumberFormat(int n)
        {
            if (n == 0)
                return "0";
            return string.Format("{0:#,###}", n);
        }

        public string SetNumberFormat(double n)
        {
            if (n == 0)
                return "0";
            return string.Format("{0:#,###}", n);
        }

        public string DecToAlphabet(int num)
        {
            int rest; //나눗셈 계산에 사용될 나머지 값
            string alphabet; //10진수에서 알파벳으로 변환될 값

            byte[] asciiA = Encoding.ASCII.GetBytes("A"); // 0=>A
            rest = num % 26; // A~Z 26자
            asciiA[0] += (byte)rest; // num 0일 때 A, num 4일 때 A+4 => E

            alphabet = Encoding.ASCII.GetString(asciiA); //변환된 알파벳 저장

            num = num / 26 - 1; // 그 다음 자리의 알파벳 계산을 재귀하기 위해, 받은 수/알파벳수 -1 (0은 A라는 문자값이 있으므로 -1을 기준으로 계산함)
            if (num > -1)
            {
                alphabet = alphabet.Insert(0, DecToAlphabet(num)); //재귀 호출하며 결과를 앞자리에 insert
            }
            return alphabet; // 최종값 return
        }

        public void SetRow_FreezeFirstRow(X.Worksheet s)
        {
            s.Activate();
            s.Application.ActiveWindow.SplitRow = 1;
            s.Application.ActiveWindow.FreezePanes = true;
        }

        public void SetRow_FreezeSecoundRow(X.Worksheet s)
        {
            s.Activate();
            s.Application.ActiveWindow.SplitRow = 2;
            s.Application.ActiveWindow.FreezePanes = true;
        }

        public void SetCell_TableBorderLine(X.Worksheet sheet, string start, string end)
        {
            var range = sheet.get_Range(start, end);//표 바운더리 설정
            range.Borders.LineStyle = X.XlLineStyle.xlContinuous;
            range.Borders.Weight = X.XlBorderWeight.xlThin;
            range.BorderAround2(X.XlLineStyle.xlContinuous, X.XlBorderWeight.xlThin, X.XlColorIndex.xlColorIndexAutomatic, X.XlColorIndex.xlColorIndexAutomatic);
            range.VerticalAlignment = X.XlVAlign.xlVAlignCenter;
            range.HorizontalAlignment = X.XlHAlign.xlHAlignCenter;
        }

        public void SetCell_RedFont(X.Worksheet sheet, string start, string end)
        {
            var range = sheet.get_Range(start, end);
            range.Font.Color = Color.Red;
        }

        public void SetCell_BlueFont(X.Worksheet sheet, string start, string end)
        {
            var range = sheet.get_Range(start, end);
            range.Font.Color = Color.Blue;
        }

        public void SetCell_BackGroundColor(X.Worksheet sheet, string start, string end, int R, int G, int B)
        {
            var range = sheet.get_Range(start, end);
            range.Interior.Color = Color.FromArgb(R, G, B);
        }

        public void SetCell_BoldText(X.Worksheet sheet, string start, string end)
        {
            var range = sheet.get_Range(start, end);
            range.Font.Bold = true; //폰트 굵게
            range.EntireColumn.AutoFit();//Fit하게
        }

        public void SetCell_BoldText(X.Worksheet sheet, string start, string end, int width)
        {
            var range = sheet.get_Range(start, end);
            range.Font.Bold = true; //폰트 굵게
            range.EntireColumn.AutoFit();//Fit하게
            range.ColumnWidth = width;
        }

        public void PopUp_Error(string message)
        {
            MessageBox.Show(message, "CRITICAL ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }

        public void PopUp_Warning(string message)
        {
            MessageBox.Show(message, "ALARM", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
        }

        public bool IsStringContains(string source, string target)
        {
            if (string.IsNullOrEmpty(source) || string.IsNullOrEmpty(target))
                return false;

            if (source.IndexOf(target, StringComparison.OrdinalIgnoreCase) >= 0)
                return true;

            return false;
        }

        public bool IsValidExcelSheet(X.Worksheet sheet, int row, int col, string value)
        {
            X.Range range = (X.Range)sheet.Cells[row, col];
            object o = range.Value;
            string s = string.Empty;

            if (o != null)
                s = o.ToString();

            if (string.IsNullOrEmpty(s)) return false;

            if (!IsStringContains(s, value))
            {
                //log.WriteLog("IsValidExcelSheet ERROR! " + " Excel[" + row.ToString() + "," +
                //    col.ToString() + "]" + s + " standard val: " + value);
                return false;
            }

            return true;
        }

        public string SettingObject2String(object o)
        {
            if (o == null)
                return string.Empty;

            string str = o.ToString();

            if (string.IsNullOrEmpty(str) || string.IsNullOrWhiteSpace(str) || str.Equals("-"))
                return string.Empty;

            return str;
        }

        public string GetSingleStrValue(string str, int index)
        {
            string var = "-";

            if (index == 0 || string.IsNullOrEmpty(str))
                var = "-";
            else
                var = str;

            return var;
        }

        public double GetSingleDoubleValue(string str)
        {
            double dw = -1;

            if (string.IsNullOrEmpty(str))
                dw = -1;
            else
                dw = Math.Round(Double.Parse(str), 3);

            return dw;
        }

        public void TerminateOpenedExcelResource(X.Workbook wb, X.Worksheet ws1)
        {
            ReleaseExcelObject(wb);
            ReleaseExcelObject(ws1);
        }

        public string GetConvertedHUTableNameFromSubDiv2(string subDiv2)
        {
            //pump infra -> pump
            var subDivForDBTableName = subDiv2;
            if (IsStringContains(subDiv2, "pump"))
                return "PUMP";

            return subDivForDBTableName;
        }

        public void OpenExcelFileDialog(out string filePath, out string filename, string defPath = "")
        {
            filename = string.Empty;
            filePath = string.Empty;

            //파일 선택형
            using (OpenFileDialog fd = new OpenFileDialog())
            {
                if (string.IsNullOrEmpty(defPath) || defPath.Length < 5)
                    fd.InitialDirectory = Application.StartupPath;
                else
                    fd.InitialDirectory = defPath;

                fd.Filter = "Excel files (*.xlsx)|*.xlsx|All files (*.*)|*.*"; //필터설정
                fd.FilterIndex = 2; //1번 선택시 xlsx, 2번 선택시 *.*

                if (fd.ShowDialog() == DialogResult.OK)
                    filePath = fd.FileName; //전체 경로와 파일명, 선택한 파일명은 fd.Safefilename

                //선택된 경로 파일 내용 읽기
                if (string.IsNullOrEmpty(filePath)) return;

                filename = fd.SafeFileName;
            }
        }

        public void OpenExcelFolderDialog(string defaultPath, out string filePath)
        {
            filePath = String.Empty;
            FolderBrowserDialog fbd = new FolderBrowserDialog();
            fbd.SelectedPath = defaultPath;
            if (fbd.ShowDialog() == DialogResult.OK)
            {
                filePath = fbd.SelectedPath;
            }
        }

        public void OpenExcelFolderDialog(out string filePath)
        {
            filePath = String.Empty;
            FolderBrowserDialog fbd = new FolderBrowserDialog();
            fbd.SelectedPath = Application.StartupPath;
            if (fbd.ShowDialog() == DialogResult.OK)
            {
                filePath = fbd.SelectedPath;
            }
        }

        public void DATFile_UdpateData(List<object> listData, string path)
        {
            try
            {
                if (!File.Exists(path))
                    File.Create(path);

                using (Stream stream = File.Open(path, FileMode.Append))
                    binaryFormatter.Serialize(stream, listData);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        public void DATFile_WriteSimpleData(object obj, string path)
        {
            try
            {
                if (File.Exists(path))
                    File.Delete(path);

                using (Stream stream = File.Open(path, FileMode.Create))
                    binaryFormatter.Serialize(stream, obj);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        public void DATFile_ReadSimpleData(string path, out object obj)
        {
            obj = new object();
            //dat파일에 읽어들일 데이터
            if (File.Exists(path))
            {
                //먼저 dat파일이 있는 경우 읽어서 데이터 확인
                FileStream fs = new FileStream(path, FileMode.Open);
                try
                {
                    BinaryFormatter formatter = new BinaryFormatter();
                    obj = formatter.Deserialize(fs);
                }
                catch (Exception ex)
                {
                    PopUp_Error("Read DataFile.dat Error" + ex.Message);
                    throw;
                }
                finally
                {
                    fs.Close();
                }
            }
        }

        

        public void DATFile_ReWriteData(List<object> listData, string path)
        {
            try
            {
                if (File.Exists(path))
                    File.Delete(path);

                using (Stream stream = File.Open(path, FileMode.Create))
                    binaryFormatter.Serialize(stream, listData);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        public int CountCharInString(string str, string word)
        {
            string[] StringArray = str.Split(new string[] { word }, StringSplitOptions.None);

            return StringArray.Length - 1;
        }

        public void SetCell_BackGroundColor(X.Worksheet sheet, string start, string end, Color color)
        {
            var range = sheet.get_Range(start, end);
            range.Interior.Color = color;
        }

        public int GetWeekNumberOfToday()
        {
            System.Globalization.CultureInfo culture = System.Globalization.CultureInfo.CurrentCulture;

            System.Globalization.CalendarWeekRule weekRule = culture.DateTimeFormat.CalendarWeekRule;
            DayOfWeek firstDayOfWeek = culture.DateTimeFormat.FirstDayOfWeek;
            int WeekOfYear = culture.Calendar.GetWeekOfYear(DateTime.Now, weekRule, firstDayOfWeek);

            return WeekOfYear;
        }

        public DateTime GetFirstDateOfWeek(int year, int week)
        {
            DateTime firstDateOfYear = new DateTime(year, 1, 1);
            DateTime firstDateOfFirstWeek = firstDateOfYear.AddDays(7 - (int)(firstDateOfYear.DayOfWeek) + 1);

            return firstDateOfFirstWeek.AddDays(7*(week-2));
        }

        public int GetUsedUTCount(List<CONNECTORS> connectorReport, bool fMain = false, string mainEQPName = "")
        {
            int count = 0;

            if (connectorReport == null || connectorReport.Count < 5)
                return -1;

            if (fMain)
                count = connectorReport.FindAll(x => !string.IsNullOrEmpty(mainEQPName) &&
                                                  x.sName.Equals(mainEQPName) &&
                                                  !string.IsNullOrEmpty(x.sUT)).Select(x => x.sUT).Distinct().Count();
            else
                count = connectorReport.FindAll(x => !string.IsNullOrEmpty(x.sUT)).Select(x => x.sUT).Distinct().Count();

            return count;
        }

        public int GetModelingPipeCount(List<CONNECTORS> connectorReport, bool fMain = false, string mainEQPName = "")
        {
            int Count = 0;

            if (connectorReport == null || connectorReport.Count < 5)
                return -1;

            //Status EMP, ING는 미설계로 제외
            var validPipeList = connectorReport.FindAll(x => !string.IsNullOrEmpty(x.status)
                                                             && (!x.status.Equals("EMP") && !x.status.Equals("ING")));

            //Main설비의 경우 list를 재정의
            if (fMain && validPipeList != null && !string.IsNullOrEmpty(mainEQPName))
                validPipeList = validPipeList.FindAll(x => x.sName.Equals(mainEQPName));

            //GUID 기반으로 배관 설계 확인
            var duplicatedPipeList = validPipeList.FindAll(x => x.status.Equals("EQP") && x.sTag.Equals(x.tTag));
            int duplicatedPipeCount = 0;
            if (duplicatedPipeList != null)
            {
                foreach (var pipe in duplicatedPipeList)
                {
                    //S:GUID-T:GUID가 pair로 반대로 있는 경우는 중복 수량
                    if (duplicatedPipeList.Exists(x => !string.IsNullOrEmpty(x.tGUID) && !string.IsNullOrEmpty(x.sGUID)
                                                        && x.tGUID.Equals(pipe.sGUID) && x.sGUID.Equals(pipe.tGUID)))
                        duplicatedPipeCount++;
                }
            }

            if (validPipeList != null)
            {
                Count = validPipeList.Count - duplicatedPipeCount;
            }
            else
                Count = 0; //오류

            return Count;
        }

        public int GetEquipmentPocCount(List<CONNECTORS> connectorReport, bool fMain = false, string mainEQPName = "")
        {
            if (connectorReport == null || connectorReport.Count < 5)
                return -1;

            if (fMain && !string.IsNullOrEmpty(mainEQPName))
                return connectorReport.FindAll(x => x.sName.Equals(mainEQPName)).Select(x => x.cGUID).Distinct().Count();
            else
                return connectorReport.Select(x => x.cGUID).Distinct().Count();
        }

        public int GetNonModelingPocCount(List<CONNECTORS> connectorReport, bool fMain = false, string mainEQPName = "")
        {
            if (connectorReport == null || connectorReport.Count < 5)
                return -1;

            //Status EMP, ING는 미설계로 제외
            int nonModelingPocCount = 0;

            if (fMain && !string.IsNullOrEmpty(mainEQPName))
                nonModelingPocCount = connectorReport.FindAll(x => x.sName.Equals(mainEQPName)
                                                             && !string.IsNullOrEmpty(x.status)
                                                             && (x.status.Equals("EMP") || x.status.Equals("ING"))
                                                             && (!string.IsNullOrEmpty(x.sUTGroup) && !IsStringContains(x.sUTGroup, "ELECTRIC"))
                                                             && !IsStringContains(x.connectorName, "power") //power 제외
                                                             && !IsStringContains(x.tName, "open") //open pipe 제외
                                                             && !IsStringContains(x.connectorName, "미사용") //미사용 제외
                                                             && !IsStringContains(x.connectorUse, "n") //connector use N 제외
                                                             && !IsStringContains(x.connectorName, "3차") //3차 제외
                                                             ).Count;
            else
                nonModelingPocCount = connectorReport.FindAll(x => !string.IsNullOrEmpty(x.status)
                                                             && (x.status.Equals("EMP") || x.status.Equals("ING"))
                                                             && (!string.IsNullOrEmpty(x.sUTGroup) && !IsStringContains(x.sUTGroup, "ELECTRIC"))
                                                             && !IsStringContains(x.connectorName, "power") //power 제외
                                                             && !IsStringContains(x.tName, "open") //open pipe 제외
                                                             && !IsStringContains(x.connectorName, "미사용") //미사용 제외
                                                             && !IsStringContains(x.connectorUse, "n") //connector use N 제외
                                                             && !IsStringContains(x.connectorName, "3차") //3차 제외
                                                             ).Count;

            return nonModelingPocCount;
        }

        public int GetIntPercentage(int total, int issues)
        {
            if (total == 0 || issues == 0)
                return -1;

            double value = Convert.ToDouble(issues) / Convert.ToDouble(total);
            value = Math.Round(value * 100, 1);
            return Convert.ToInt32(value);
        }

        public int GetEmptyNullDefaultInt(int n)
        {
            if (string.IsNullOrEmpty(n.ToString()))
                return -1;

            return n;
        }

        public string GetHUorFUType(InspectReqFile file)
        {
            if (IsStringContains(file.filename, "후반영"))
                return "후반영";

            if (IsStringContains(file.filename, "훅업"))
                return "훅업";

            return "";
        }

        public string GetHUType(InspectReqFile file)
        {
            if (IsStringContains(file.filename, "신규"))
                return "신규";

            if (IsStringContains(file.filename, "개조"))
                return "개조";

            if (file.modelingResult.Count(x => string.IsNullOrEmpty(x.Modeler)) > 0)
                return "개조";

            return "불명";
        }

        public string GetPlanType(InspectReqFile file)
        {
            if (IsStringContains(file.filename, "계획외"))
                return "계획외";

            return "-";
        }

        public bool IsNotUseUTName(string UTname)
        {
            if (string.IsNullOrEmpty(UTname) ||
                IsStringContains(UTname, "未使用") ||
                IsStringContains(UTname, "미사용") ||
                IsStringContains(UTname, "NOT USE") ||
                IsStringContains(UTname, "NO USE") ||
                IsStringContains(UTname, "ETC") ||
                IsStringContains(UTname, "spare"))
                return true;

            return false;
        }

        public bool IsStringContainsOneOfList(string source, List<string> list)
        {
            foreach (var v in list)
            {
                if (IsStringContains(source, v)) return true;
            }

            return false;
        }

        public bool IsEmptyValue(string var)
        {
            if (string.IsNullOrEmpty(var) || var.Equals("-"))
                return true;

            return false;
        }

        public long GetFileSize(string filepath)
        {
            long filesize = 0;
            if (File.Exists(filepath))
            {
                FileInfo info = new FileInfo(filepath);
                filesize = info.Length;
            }

            return filesize;
        }

        public string GetFolderPathFromEntirePath(string path)
        {
            if (string.IsNullOrEmpty(path)) return null;

            return path.Substring(0, path.LastIndexOf("\\"));
        }

        public string GetFileNameFromFilePath(string path)
        {
            if (string.IsNullOrEmpty(path)) return null;
            if (path.LastIndexOf(@"\") < 1) return null;

            int filenameStartPos = path.LastIndexOf(@"\") + 1;
            return path.Substring(filenameStartPos);
        }

        public void SetValidSheetCheckList(List<ValidSheetCheck> list)
        {
            for (int i = 0; i < list.Count; i++)
                log.WriteLog("m_vsclist[" + i.ToString() + "] "
                    + " " + list[i].nRow.ToString()
                    + " " + list[i].nCol.ToString()
                    + " " + list[i].strValidValue);
        }

        public string GetEmptyNullDefaultString(string s)
        {
            if (string.IsNullOrEmpty(s))
                return "-";

            if (IsStringContains(s, "'"))
                return s.Replace("'", "''");

            return s;
        }

        public string GetShortDateStringFromDateString(string org)
        {
            DateTime dt = GetDateTimeFromString(org);
            if (DateTime.MinValue == dt)
                return "-";
            if (dt.Year <= 2010) //2010년 이하 데이터는 무시
                return "-";

            return dt.ToShortDateString();
        }

        public int GetIntFromString(string org)
        {
            int n = 0;

            if (string.IsNullOrEmpty(org))
                return 0;

            if (Int32.TryParse(org, out n))
            {
                if (n < 0) //날짜 숫자로 변환했을 때 숫자 100보다 작다면 문제가 있다
                    return 0;
            }

            return n;
        }

        public DateTime GetDateTimeFromString(string org)
        {
            if (string.IsNullOrEmpty(org))
                return DateTime.MinValue;

            //log.WriteLog($"GetDateTimeFromString: {org}");

            if (Int32.TryParse(org, out int i))
            {
                if (i < 100) //날짜 숫자로 변환했을 때 숫자 100보다 작다면 문제가 있다
                    return DateTime.MinValue;
            }

            if (DateTime.TryParse(org, out DateTime dt))
            {
                return dt;
            }            

            return DateTime.MinValue;
        }

        public string GetLineInfo(string org)
        {
            string convert = org;

            if (IsStringContains(org, "x1"))
                convert = "X1";
            else if (IsStringContains(org, "ph1"))
                convert = "X2-1";
            else if (IsStringContains(org, "ph2"))
                convert = "X2-2";
            else if (IsStringContains(org, "x2"))
                convert = "X2L";
            else
                convert = "-";

            //if (org != convert)
            //    log.WriteLog($"GetLineInfo Converted! {org} To {convert}");

            return convert;
        }
        public string GetValidPartName(string part)
        {
            if (IsStringContains(part, "photo") || IsStringContains(part, "pho"))
                return "PHOTO";

            if (IsStringContains(part, "cln") || IsStringContains(part, "clean"))
                return "CLN";

            if (IsStringContains(part, "mi") || IsStringContains(part, "metro"))
                return "MI";

            if (IsStringContains(part, "etch"))
                return "ETCH";

            if (IsStringContains(part, "cmp"))
                return "CMP";

            if (IsStringContains(part, "diff"))
                return "DIFF";

            if (IsStringContains(part, "metal"))
                return "METAL";

            if (IsStringContains(part, "cvd"))
                return "CVD";

            if (IsStringContains(part, "imp"))
                return "IMP";

            return "?";
        }

        public string GetValidConstuctorName(string name)
        {
            if (IsStringContains(name, "B") || IsStringContains(name, "BNH"))
                return "BNH";

            if (IsStringContains(name, "삼건") || IsStringContains(name, "陕"))
                return "三建";

            if (IsStringContains(name, "우신") || IsStringContains(name, "宇信"))
                return "宇信ENG";

            if (IsStringContains(name, "한양전자") || IsStringContains(name, "韩阳"))
                return "韩阳电气";

            if (IsStringContains(name, "한양ENG") || IsStringContains(name, "汉旸"))
                return "汉旸ENG";

            return name;
        }

        public void DATFile_LoadData(string path, out List<object> DatList)
        {
            Stopwatch sw = new Stopwatch();
            sw.Start();

            DatList = new List<object>();
            //dat파일에 읽어들일 데이터
            if (File.Exists(path))
            {
                //먼저 dat파일이 있는 경우 읽어서 데이터 확인
                FileStream fs = new FileStream(path, FileMode.Open);
                try
                {
                    BinaryFormatter formatter = new BinaryFormatter();
                    DatList = (List<object>)formatter.Deserialize(fs);
                }
                catch (Exception ex)
                {
                    PopUp_Error("Read DataFile.dat Error" + ex.Message);
                    throw;
                }
                finally
                {
                    fs.Close();
                }

                log.WriteLog($"Read DAT file> Count: {DatList.Count} from {path} in {sw.ElapsedMilliseconds} msec ");
            }

            sw.Stop();
        }

        /*
        //DataGridView row에 번호 설정
        public void dataGridView1_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {
            Rectangle rect = new Rectangle(e.RowBounds.Location.X,
                e.RowBounds.Location.Y, dataGridView1.RowHeadersWidth - 4,
                e.RowBounds.Height);

            TextRenderer.DrawText(e.Graphics, (e.RowIndex + 1).ToString(),
                dataGridView1.RowHeadersDefaultCellStyle.Font, rect,
                dataGridView1.RowHeadersDefaultCellStyle.ForeColor,
                TextFormatFlags.VerticalCenter | TextFormatFlags.Right);
        }

        public void dataGridView1_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            //특정 열의 특정 값에 대해서 색상 표시 가능
            if (e.ColumnIndex == 4 || e.ColumnIndex == 9)
            {
                if (e.Value != null)
                {
                    string text = e.Value.ToString();
                    if (text.Contains("정상") || text.Contains("가능") || text.Contains("완료") || text.Contains("OK")) 
                    {
                        e.CellStyle.ForeColor = Color.Blue;
                        e.CellStyle.SelectionForeColor = Color.Blue;
                    }
                    else
                    {
                        e.CellStyle.ForeColor = Color.Red;
                        e.CellStyle.SelectionForeColor = Color.Red;
                    }
                }
            }
        }*/

        public void DataGridView_HeaderSort(DataGridView dgv)
        {
            foreach (DataGridViewColumn item in dgv.Columns)
            {
                item.SortMode = DataGridViewColumnSortMode.Automatic;
            }
        }

        public void DataGridView_SetHeaderText(DataGridView dataGridView, string[] headers)
        {
            if (null == headers || headers.Length < 1)
                return;

            for (int index = 0; index < headers.Length; index++)
                dataGridView.Columns[index].HeaderText = headers[index];

            dataGridView.AutoResizeColumns();
        }

        public void LoadDATFile(string filename, out List<object> list, Label label = null)
        {
            list = new List<object>();

            string str = "Load DAT file from ";
            list.Clear();

            DATFile_LoadData(filename, out list);

            str += $"After Load Count {list.Count} ";

            if (null != label)
                Label_WriteText(label, str, Color.FromArgb(50, 226, 128));
        }

        public void DisplayDataGridViewAndSaveDAT(DataGridView dataGridView, List<object> list, string path, Label label)
        {
            //datagridview 표시
            DataGridView_SetViewData(dataGridView, list);

            //object list -> 특정 class list
            DATFile_ReWriteData(list, path);

            Label_WriteText(label, $"Saved count {list.Count}", Color.FromArgb(50, 226, 128));
        }

        public void DataGridView_Out2OpenExcelAdvanced(BunifuDataGridView dgv, string filename = "")
        {
            Cursor.Current = Cursors.WaitCursor;

            if (dgv.Rows.Count == 0)
            {
                PopUp_Warning("출력할 데이터가 없습니다！");
                return;
            }

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

            using (ExcelPackage p = new ExcelPackage())
            {
                var wb = p.Workbook;
                /*
                //create table
                DataTable dt = new DataTable();
                dt.Columns.Add(new DataColumn("Col1"));
                dt.Columns.Add(new DataColumn("Col2"));
                dt.Columns.Add(new DataColumn("Col3"));
                dt.Columns.Add(new DataColumn("Col4"));

                //fill table
                DataRow workRow;
                for (int i = 0; i <= 9; i++)
                {
                    workRow = dt.NewRow();
                    workRow["Col1"] = string.Format($"Row {i} Col 1");
                    workRow["Col1"] = string.Format($"Row {i} Col 2");
                    workRow["Col1"] = string.Format($"Row {i} Col 3");
                    workRow["Col1"] = string.Format($"Row {i} Col 4");
                    workRow["Col1"] = string.Format($"Row {i} Col 5");
                    dt.Rows.Add( workRow );
                }
                */

                //create worksheet
                var ws = wb.Worksheets.Add("Sheet1");

                //load data into cell A1
                ws.Cells["A1"].LoadFromDataTable((dgv.DataSource as System.Data.DataTable), true);
                ws.Cells.AutoFitColumns();
                using (ExcelRange range = ws.Cells[$"A1:{DecToAlphabet(dgv.Columns.Count - 1)}{(dgv.Rows.Count + 1)}"])
                {
                    range.Style.Font.Bold = true;
                    range.Style.HorizontalAlignment = OfficeOpenXml.Style.ExcelHorizontalAlignment.Center;
                    range.Style.VerticalAlignment = OfficeOpenXml.Style.ExcelVerticalAlignment.Center;
                    range.Style.Border.Top.Style = OfficeOpenXml.Style.ExcelBorderStyle.Thin;
                    range.Style.Border.Right.Style = OfficeOpenXml.Style.ExcelBorderStyle.Thin;
                    range.Style.Border.Left.Style = OfficeOpenXml.Style.ExcelBorderStyle.Thin;
                    range.Style.Border.Bottom.Style = OfficeOpenXml.Style.ExcelBorderStyle.Thin;
                }

                string openFilePath = $"{Application.StartupPath}";

                if (string.IsNullOrEmpty(filename))
                {
                    openFilePath += $"\\excel_download_{DateTime.Now.Hour}_{DateTime.Now.Minute}_{DateTime.Now.Second}.xlsx";
                }
                else
                {
                    openFilePath += $"\\{filename}.xlsx";
                }

                p.SaveAs(new FileInfo(openFilePath));

                Process.Start(openFilePath);
            }

            Cursor.Current = Cursors.Default;
        }

        public string GetBIMFileKey(string filename, bool fBIMGroup = false)
        {
            if (filename.IndexOf("TEN_", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                // A1의 경우            
                int FileKeyStartPos = filename.IndexOf(@"TEN_", StringComparison.OrdinalIgnoreCase);
                return filename.Substring(FileKeyStartPos, 19);

            }
            else if (filename.IndexOf("M-PJT", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                int length = filename.Length;
                int FileKeyStartPos = filename.IndexOf(@"M-PJT", StringComparison.OrdinalIgnoreCase) + 6; //M-PJT_ 이후
                int FileKeyEndPos = length - 5;//.xlsx

                if (fBIMGroup)
                {
                    if (filename.IndexOf("_Central", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        FileKeyEndPos = filename.IndexOf(@"_Central", StringComparison.OrdinalIgnoreCase);
                    }
                    else if (filename.IndexOf("_22", StringComparison.OrdinalIgnoreCase) >= 0)
                    {//BIM 변환 후 그룹명 끝에 변환 날짜를 붙이는 태울..
                        FileKeyEndPos = filename.IndexOf(@"_22", StringComparison.OrdinalIgnoreCase);
                    }
                    else if (filename.IndexOf("_21", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        FileKeyEndPos = filename.IndexOf(@"_21", StringComparison.OrdinalIgnoreCase);
                    }
                    else if (filename.IndexOf("_20", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        FileKeyEndPos = filename.IndexOf(@"_20", StringComparison.OrdinalIgnoreCase);
                    }
                    else if (filename.IndexOf("_19", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        FileKeyEndPos = filename.IndexOf(@"_19", StringComparison.OrdinalIgnoreCase);
                    }
                    else if (filename.IndexOf("_Central", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        FileKeyEndPos = filename.IndexOf(@"_Central", StringComparison.OrdinalIgnoreCase);
                    }
                    else if (filename.IndexOf("instance", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        FileKeyEndPos = filename.IndexOf(@"instance", StringComparison.OrdinalIgnoreCase);
                    }
                    else if (filename.IndexOf("connector", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        FileKeyEndPos = filename.IndexOf(@"connector", StringComparison.OrdinalIgnoreCase);
                    }
                }
                else
                {                    
                    if(filename.IndexOf("_Central", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        FileKeyEndPos = filename.IndexOf(@"_Central", StringComparison.OrdinalIgnoreCase);
                    }
                    else if (filename.IndexOf("_JSearch", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        FileKeyEndPos = filename.IndexOf(@"_JSearch", StringComparison.OrdinalIgnoreCase);
                    }
                    else if (filename.IndexOf("_CompareResult", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        FileKeyEndPos = filename.IndexOf(@"_CompareResult", StringComparison.OrdinalIgnoreCase);
                    }
                    else if (filename.IndexOf("_instance", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        FileKeyEndPos = filename.IndexOf(@"_instance", StringComparison.OrdinalIgnoreCase);
                    }
                    else if (filename.IndexOf("_connector", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        FileKeyEndPos = filename.IndexOf(@"_connector", StringComparison.OrdinalIgnoreCase);
                    }
                }

                //CAPA 있는 경우
                if (filename.IndexOf("_CAPA", StringComparison.OrdinalIgnoreCase) >= 0)
                    FileKeyEndPos = filename.IndexOf(@"_CAPA", StringComparison.OrdinalIgnoreCase) + 3;

                return filename.Substring(FileKeyStartPos, FileKeyEndPos - FileKeyStartPos);
            }
            else if (filename.IndexOf("X2", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                int FileKeyEndPos = filename.Length - 5;//.xlsx   
                int FileKeyStartPos = filename.IndexOf(@"X2", StringComparison.OrdinalIgnoreCase);

                if (filename.IndexOf("_Central", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    FileKeyEndPos = filename.IndexOf("_Central", StringComparison.OrdinalIgnoreCase);
                }
                else if (filename.IndexOf("_CompareResult", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    FileKeyEndPos = filename.IndexOf("_CompareResult", StringComparison.OrdinalIgnoreCase);
                }
                else if (filename.IndexOf("_JSearch", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    FileKeyEndPos = filename.IndexOf("_JSearch", StringComparison.OrdinalIgnoreCase);
                }

                return filename.Substring(FileKeyStartPos, FileKeyEndPos - FileKeyStartPos);
            }
            else if (filename.IndexOf("P1", StringComparison.OrdinalIgnoreCase) >= 0 ||
                filename.IndexOf("P2", StringComparison.OrdinalIgnoreCase) >= 0 ||
                filename.IndexOf("P3", StringComparison.OrdinalIgnoreCase) >= 0 ||
                filename.IndexOf("V2", StringComparison.OrdinalIgnoreCase) >= 0 ||
                filename.IndexOf("E", StringComparison.OrdinalIgnoreCase) >= 0 ||
                filename.IndexOf("S3V", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                // 평택 site의 경우           
                int FileKeyStartPos = 0;
                return filename.Substring(FileKeyStartPos, 20);
            }

            return null;
        }

        public void Label_WriteText(Label label, string msg, Color color, string font = "굴림체", int font_size = 9)
        {            
            label.ForeColor = color;
            label.Font = new Font(font, font_size, FontStyle.Regular);
            label.Text = msg;
        }
               

        public double Convert5DMM2Double(string str)
        {
            if (string.IsNullOrEmpty(str))
                return -1;
            else
            {
                int subIndex = str.IndexOf("m") - 2;
                if (subIndex >= 0)
                {
                    string var = str.Substring(1, subIndex);
                    return Math.Round(Double.Parse(var), 0);
                }
                else
                    return -1;
            }
        }

        public void DataGridView_SetViewData(DataGridView dataGridView, List<object> list)
        {
            // 행,열의 공간 맞춤
            dataGridView.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None; //속도 영향
            dataGridView.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None; //속도 영향

            // 리스트와 연결
            dataGridView.DataSource = list;

            // 홀수 행은 별도 색상으로 표시
            dataGridView.AlternatingRowsDefaultCellStyle.BackColor = Color.Lavender;

            // 헤더 행의 색 변경
            dataGridView.EnableHeadersVisualStyles = false;
            dataGridView.ColumnHeadersDefaultCellStyle.BackColor = Color.Lavender;

            //헤더 가운데 정렬
            dataGridView.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            dataGridView.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.False;

            // Read Only
            dataGridView.ReadOnly = true;  

            // 사이즈 정렬
            dataGridView.AutoResizeColumns();
        }

        public void ListView_Out2OpenExcel(ListView lv)
        {
            Cursor.Current = Cursors.WaitCursor;

            if (null == lv || lv.Items.Count == 0)
            {
                PopUp_Warning("출력할 데이터가 없습니다！");
                return;
            }

            X.Application ExcelApp = new X.Application();
            if (ExcelApp == null)
            {
                PopUp_Warning("엑셀 프로그램 구동 오류！");
                return;
            }

            X.Workbooks workbooks = ExcelApp.Workbooks;
            X.Workbook workbook = workbooks.Add(System.Reflection.Missing.Value); //For Summary
            X.Worksheet worksheet = null;
            worksheet = workbook.Sheets.Item[1] as X.Worksheet;

            try
            {
                for (int i = 0; i < lv.Columns.Count; i++)
                    worksheet.Cells[1, i + 2] = lv.Columns[i].Text;

                for (int i = 0; i < lv.Items.Count; i++)
                {
                    for (int j = 0; j < lv.Columns.Count; j++)
                    {
                        worksheet.Cells[i + 2, j + 2] = lv.Items[i].SubItems[j].Text;
                    }
                }

                SetCell_TableBorderLine(worksheet, "B1", DecToAlphabet(lv.Columns.Count) + (lv.Items.Count + 1).ToString());
                SetCell_BackGroundColor(worksheet, "B1", DecToAlphabet(lv.Columns.Count) + "1", 255, 204, 0); //orange

                var range = worksheet.get_Range("A1", DecToAlphabet(lv.Columns.Count) + (lv.Items.Count + 1).ToString());
                range.EntireColumn.AutoFit();

                //엑셀 결과물 띄워놓기...작업할때 user가 건드리면?
                ExcelApp.Visible = true;
                ExcelApp.UserControl = false;
            }
            catch (Exception ex)
            {
                PopUp_Error(ex.Message);
            }
            finally
            {
                Cursor.Current = Cursors.Default;

                TerminateExcelSheetResource(workbook, worksheet);
            }
        }

        public void ListView_Out2OpenExcel()
        {
            Cursor.Current = Cursors.WaitCursor;

            if (null == listview || listview.Items.Count == 0)
            {
                PopUp_Warning("출력할 데이터가 없습니다！");
                return;
            }

            X.Application ExcelApp = new X.Application();
            if (ExcelApp == null)
            {
                PopUp_Warning("엑셀 프로그램 구동 오류！");
                return;
            }

            X.Workbooks workbooks = ExcelApp.Workbooks;
            X.Workbook workbook = workbooks.Add(System.Reflection.Missing.Value); //For Summary
            X.Worksheet worksheet = null;
            worksheet = workbook.Sheets.Item[1] as X.Worksheet;

            try
            {
                for (int i = 0; i < listview.Columns.Count; i++)
                    worksheet.Cells[1, i + 2] = listview.Columns[i].Text;

                for (int i = 0; i < listview.Items.Count; i++)
                {
                    for (int j = 0; j < listview.Columns.Count; j++)
                    {
                        worksheet.Cells[i+2, j+2] = listview.Items[i].SubItems[j].Text;
                    }
                }

                SetCell_TableBorderLine(worksheet, "B1", DecToAlphabet(listview.Columns.Count) + (listview.Items.Count + 1).ToString());
                SetCell_BackGroundColor(worksheet, "B1", DecToAlphabet(listview.Columns.Count) + "1", 255, 204, 0); //orange

                var range = worksheet.get_Range("A1", DecToAlphabet(listview.Columns.Count) + (listview.Items.Count + 1).ToString());
                range.EntireColumn.AutoFit();

                /*
                //내용출력
                for (int r = 0; r < dataGridView1.Rows.Count; r++)
                {
                    for (int c = 0; c < dataGridView1.Columns.Count; c++)
                    {
                        worksheet.Cells[r + 2, c + 1] = dataGridView1.Rows[r].Cells[c].Value;
                    }
                }
                */

                //엑셀 결과물 띄워놓기...작업할때 user가 건드리면?
                ExcelApp.Visible = true;
                ExcelApp.UserControl = false;
            }
            catch (Exception ex)
            {
                PopUp_Error(ex.Message);
            }
            finally
            {
                Cursor.Current = Cursors.Default;

                TerminateExcelSheetResource(workbook, worksheet);
            }
        }

        public void Out2ExcelAsOpen(string[,] arr, int wr, string[,] arrA, string[,] arrB)
        {            
            X.Application ExcelApp = new X.Application();
            if (ExcelApp == null)
            {
                PopUp_Warning("엑셀 프로그램 구동 오류！");
                return;
            }

            X.Workbooks workbooks = ExcelApp.Workbooks;
            X.Workbook workbook = workbooks.Add(System.Reflection.Missing.Value);
            workbook.Worksheets.Add();
            workbook.Worksheets.Add();
            X.Worksheet worksheet = workbook.Sheets.Item[1] as X.Worksheet;
            X.Worksheet worksheetA = workbook.Sheets.Item[2] as X.Worksheet;
            X.Worksheet worksheetB = workbook.Sheets.Item[3] as X.Worksheet;

            worksheet.Name = "Differences";
            worksheetA.Name = "OnlyA";
            worksheetB.Name = "OnlyB";

            object misValue = System.Reflection.Missing.Value;

            int nCol = wr;//arr.GetLength(0)-1

            try
            {
                worksheet.get_Range("A1", DecToAlphabet(arr.GetLength(1)-1) + (nCol).ToString()).Value = arr;

                SetCell_TableBorderLine(worksheet, "A1", DecToAlphabet(arr.GetLength(1)-1) + (nCol).ToString());
                SetCell_BackGroundColor(worksheet, "A1", DecToAlphabet(arr.GetLength(1)-1) + "1", 255, 204, 0); //orange

                var range = worksheet.get_Range("A1", DecToAlphabet(arr.GetLength(1)-1) + (arr.GetLength(0) - 1).ToString());
                range.EntireColumn.AutoFit();

                if (null != arrA)
                {
                    worksheetA.get_Range("A1", DecToAlphabet(arrA.GetLength(1) - 1) + (arrA.GetLength(0) - 1).ToString()).Value = arrA;

                    SetCell_TableBorderLine(worksheetA, "A1", DecToAlphabet(arrA.GetLength(1) - 1) + (arrA.GetLength(0) - 1).ToString());
                    SetCell_BackGroundColor(worksheetA, "A1", DecToAlphabet(arrA.GetLength(1) - 1) + "1", 255, 204, 0); //orange

                    range = worksheetA.get_Range("A1", DecToAlphabet(arrA.GetLength(1) - 1) + (arrA.GetLength(0) - 1).ToString());
                    range.EntireColumn.AutoFit();
                }

                if (null != arrB)
                {
                    worksheetB.get_Range("A1", DecToAlphabet(arrB.GetLength(1) - 1) + (arrB.GetLength(0) - 1).ToString()).Value = arrB;

                    SetCell_TableBorderLine(worksheetB, "A1", DecToAlphabet(arrB.GetLength(1) - 1) + (arrB.GetLength(0) - 1).ToString());
                    SetCell_BackGroundColor(worksheetB, "A1", DecToAlphabet(arrB.GetLength(1) - 1) + "1", 255, 204, 0); //orange

                    range = worksheetB.get_Range("A1", DecToAlphabet(arrB.GetLength(1) - 1) + (arrB.GetLength(0) - 1).ToString());
                    range.EntireColumn.AutoFit();
                }

                //엑셀 결과물 띄워놓기...작업할때 user가 건드리면?
                ExcelApp.Visible = true;
                ExcelApp.UserControl = false;
            }
            catch (Exception ex)
            {
                PopUp_Error(ex.Message);
            }
            finally
            {
                //ReleaseExcelObject(worksheet);
                //FinalReleaseExcelResource(workbook, workbooks, ExcelApp);
            }
        }

        /*
        public void DataGridView_Out2OpenExcel(BunifuDataGridView dataGridView)
        {
            Cursor.Current = Cursors.WaitCursor;

            if (dataGridView.Rows.Count == 0)
            {
                PopUp_Warning("출력할 데이터가 없습니다！");
                return;
            }

            dataGridView.SelectAll();
            DataObject dataObj = dataGridView.GetClipboardContent();
            if (dataObj != null) Clipboard.SetDataObject(dataObj);

            try
            {
                X.Application ExcelApp = new X.Application();
                if (ExcelApp == null)
                {
                    PopUp_Warning("엑셀 프로그램 구동 오류！");
                    return;
                }

                X.Workbooks workbooks = ExcelApp.Workbooks;
                X.Workbook workbook = workbooks.Add(System.Reflection.Missing.Value); //For Summary
                X.Worksheet worksheet = null;
                worksheet = workbook.Sheets.Item[1] as X.Worksheet;

                object misValue = System.Reflection.Missing.Value;

                X.Range CR = (X.Range)worksheet.Cells[1, 1];
                CR.Select();
                worksheet.PasteSpecial(CR, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, true);

                SetCell_TableBorderLine(worksheet, "A1", DecToAlphabet(dataGridView.Columns.Count - 1) + (dataGridView.Rows.Count + 1).ToString());
                SetCell_BackGroundColor(worksheet, "A1", DecToAlphabet(dataGridView.Columns.Count - 1) + "1", 255, 204, 0); //orange

                var range = worksheet.get_Range("A1", DecToAlphabet(dataGridView.Columns.Count) + (dataGridView.Rows.Count + 1).ToString());
                range.EntireColumn.AutoFit();

                //엑셀 결과물 띄워놓기...작업할때 user가 건드리면?
                ExcelApp.Visible = true;
                ExcelApp.UserControl = false;
            }
            catch (Exception ex)
            {
                PopUp_Error(ex.Message);
            }
            finally
            {
                Cursor.Current = Cursors.Default;
            }
        }
        */

        public void OpenRevitFileDialog(out string filePath, out string filename, string defPath = "")
        {
            filename = string.Empty;
            filePath = string.Empty;

            //파일 선택형
            using (OpenFileDialog fd = new OpenFileDialog())
            {
                if (defPath.Length < 5)
                    fd.InitialDirectory = Application.StartupPath;
                else
                    fd.InitialDirectory = defPath;

                fd.Filter = "Revit file (*.rvt)|*.rvt"; //필터설정
                fd.FilterIndex = 1; //1번 선택시 xlsx, 2번 선택시 *.*

                if (fd.ShowDialog() == DialogResult.OK)
                    filePath = fd.FileName; //전체 경로와 파일명, 선택한 파일명은 fd.Safefilename

                //선택된 경로 파일 내용 읽기
                if (string.IsNullOrEmpty(filePath)) return;

                filename = fd.SafeFileName;
            }
        }

        public void DataGridView_Out2OpenExcel(DataGridView dataGridView)
        {
            Cursor.Current = Cursors.WaitCursor;

            if (dataGridView.Rows.Count == 0)
            {
                PopUp_Warning("출력할 데이터가 없습니다！");
                return;
            }

            dataGridView.SelectAll();
            DataObject dataObj = dataGridView.GetClipboardContent();
            if (dataObj != null) Clipboard.SetDataObject(dataObj);

            try
            {
                X.Application ExcelApp = new X.Application();
                if (ExcelApp == null)
                {
                    PopUp_Warning("엑셀 프로그램 구동 오류！");
                    return;
                }

                X.Workbooks workbooks = ExcelApp.Workbooks;
                X.Workbook workbook = workbooks.Add(System.Reflection.Missing.Value); //For Summary
                X.Worksheet worksheet = null;
                worksheet = workbook.Sheets.Item[1] as X.Worksheet;

                object misValue = System.Reflection.Missing.Value;

                X.Range CR = (X.Range)worksheet.Cells[2, 1];
                CR.Select();
                worksheet.PasteSpecial(CR, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, true);

                //헤더출력
                for (int i = 0; i < dataGridView.Columns.Count; i++)
                {
                    worksheet.Cells[1, i + 2] = dataGridView.Columns[i].HeaderText;
                }

                SetCell_TableBorderLine(worksheet, "B1", DecToAlphabet(dataGridView.Columns.Count) + (dataGridView.Rows.Count + 1).ToString());
                SetCell_BackGroundColor(worksheet, "B1", DecToAlphabet(dataGridView.Columns.Count) + "1", 255, 204, 0); //orange

                var range = worksheet.get_Range("A1", DecToAlphabet(dataGridView.Columns.Count) + (dataGridView.Rows.Count + 1).ToString());
                range.EntireColumn.AutoFit();

                /*
                //내용출력
                for (int r = 0; r < dataGridView1.Rows.Count; r++)
                {
                    for (int c = 0; c < dataGridView1.Columns.Count; c++)
                    {
                        worksheet.Cells[r + 2, c + 1] = dataGridView1.Rows[r].Cells[c].Value;
                    }
                }
                */

                //엑셀 결과물 띄워놓기...작업할때 user가 건드리면?
                ExcelApp.Visible = true;
                ExcelApp.UserControl = false;
            }
            catch (Exception ex)
            {
                PopUp_Error(ex.Message);
            }
            finally
            {
                Cursor.Current = Cursors.Default;
            }
        }

        public bool IsValidExcelSheet(X.Worksheet sheet, ValidSheetCheck vsc)
        {
            X.Range range = (X.Range)sheet.Cells[vsc.nRow, vsc.nCol];
            object o = range.Value;
            string s = string.Empty;

            if (o != null)
                s = o.ToString();

            if (string.IsNullOrEmpty(s)) return false;

            if (!IsStringContains(s, vsc.strValidValue))
            {
                log.WriteLog("IsValidExcelSheet ERROR! " + " Excel[" + vsc.nRow.ToString() + "," +
                    vsc.nCol.ToString() + "] " + s + " standard val: " + vsc.strValidValue);
                return false;
            }

            return true;
        }

        public void TerminateExcelSheetResource(X.Workbook wb, X.Worksheet ws)
        {
            ReleaseExcelObject(wb);
            ReleaseExcelObject(ws);
        }


        //특정 경로에 있는 엑셀의 sheet를 nMaxSheet (1~N) 만큼 읽어서
        //--유효 sheet 여부는 vsc로 판단
        //--유효한 sheet의 모든 데이터는 srd에 저장
        public bool LoadAllSheetsFromSingleExcel(string fullpath, int nMaxSheet, List<ValidSheetCheck> vsclist, List<SheetReadData> srdlist)
        {
            X.Application excel = new X.Application();
            // 엑셀이 안 열려 있는 경우
            if (excel == null)
            {
                PopUp_Error("Excel Error!");
                return false;
            }

            X.Workbooks workbooks = excel.Workbooks;
            if (null == workbooks)
            {
                PopUp_Error("workbooks Error!");
                return false;
            }

            X.Workbook workbook = workbooks.Open(fullpath);
            if (null == workbook)
            {
                PopUp_Error("workbook Error!");
                return false;
            }

            try
            {
                // 읽을 시트의 전체 숫자가 맞는지 확인
                if (workbook.Sheets.Count != nMaxSheet)
                {
                    PopUp_Error($"Not Enough the number of Sheets!\n Excel Sheets: {workbook.Sheets.Count} \n Need Sheets: {nMaxSheet}");
                    return false;
                }

                // 읽기 필요한 sheet만큼 생성
                for (int i = 1; i <= nMaxSheet; i++)
                {
                    X.Worksheet ws = workbook.Sheets.Item[i] as X.Worksheet;
                    if (ws == null)
                        return false;

                    //엑셀 종류와 작업 모드가 같은지 확인 필요
                    if (!IsValidExcelSheet(ws, vsclist[i - 1]))
                    {
                        PopUp_Error("This is NOT valid Layout Excel file\nSheetIndex: " + i.ToString() +
                            " Row:" + vsclist[i - 1].nRow.ToString() +
                            " Col:" + vsclist[i - 1].nCol.ToString() +
                            " CELL Should be \n" + vsclist[i - 1].strValidValue);
                        TerminateExcelSheetResource(workbook, ws);
                        return false;
                    }

                    //log.WriteLog($"[{i}]Read Excel Sheet Name: " + ws.Name);

                    // 시트 내 모든 데이터 range에 담는다
                    var range = ws.UsedRange;
                    SheetReadData data = new SheetReadData();
                    data.nSheetIndex = i;
                    data.strSheetName = ws.Name;
                    data.obj_used_load_values = new object[range.Rows.Count + 1, range.Columns.Count + 1];
                    data.obj_used_load_values = (object[,])range.get_Value(); //속도up

                    srdlist.Add(data);

                    ReleaseExcelObject(ws);
                }
            }
            catch (Exception ex)
            {
                PopUp_Error(ex.Message);
            }
            finally
            {
                FinalReleaseExcelResource(workbook, workbooks, excel);
            }

            return true;
        }

        /// <summary>
        /// CompareResult 7시트 로드. 구형(By SDS JCS) / 신형(비교결과 요약)을 자동 판별한다.
        /// </summary>
        public bool LoadCompareResultWorkbook(string fullpath, int nMaxSheet, List<SheetReadData> srdlist, out string schema)
        {
            schema = string.Empty;
            X.Application excel = new X.Application();
            if (excel == null)
            {
                PopUp_Error("Excel Error!");
                return false;
            }

            X.Workbooks workbooks = excel.Workbooks;
            if (null == workbooks)
            {
                PopUp_Error("workbooks Error!");
                return false;
            }

            X.Workbook workbook = workbooks.Open(fullpath);
            if (null == workbook)
            {
                PopUp_Error("workbook Error!");
                return false;
            }

            bool ok = false;
            try
            {
                if (workbook.Sheets.Count < nMaxSheet)
                {
                    PopUp_Error($"Not Enough the number of Sheets!\n Excel Sheets: {workbook.Sheets.Count} \n Need Sheets: {nMaxSheet}");
                    return false;
                }

                for (int i = 1; i <= nMaxSheet; i++)
                {
                    X.Worksheet ws = workbook.Sheets.Item[i] as X.Worksheet;
                    if (ws == null)
                        return false;

                    var range = ws.UsedRange;
                    SheetReadData data = new SheetReadData();
                    data.nSheetIndex = i;
                    data.strSheetName = ws.Name ?? string.Empty;
                    data.obj_used_load_values = (object[,])range.get_Value();
                    srdlist.Add(data);
                    ReleaseExcelObject(ws);
                }

                schema = DetectCompareResultSchema(srdlist[0]);
                if (string.IsNullOrEmpty(schema))
                {
                    PopUp_Error($"Unknown Compare Result summary layout!\n{fullpath}");
                    srdlist.Clear();
                    return false;
                }

                if (!ValidateCompareDetailSheets(srdlist, schema))
                {
                    PopUp_Error($"Invalid Compare Result detail sheets!\n{fullpath}\nschema:{schema}");
                    srdlist.Clear();
                    return false;
                }

                log.WriteLog($"[CompareResult] Loaded schema={schema} file={fullpath}");
                ok = true;
            }
            catch (Exception ex)
            {
                PopUp_Error(ex.Message);
                srdlist.Clear();
                ok = false;
            }
            finally
            {
                FinalReleaseExcelResource(workbook, workbooks, excel);
            }

            return ok;
        }

        public string DetectCompareResultSchema(SheetReadData reportSrd)
        {
            if (reportSrd?.obj_used_load_values == null)
                return string.Empty;

            string sheetName = reportSrd.strSheetName ?? string.Empty;
            if (IsStringContains(sheetName, "비교결과") || IsStringContains(sheetName, "对比结果"))
            {
                // 신형 요약: B6/B7 = 객체·커넥터 (또는 构件·连接点), C~H에 수량
                string b6 = SettingObject2String(SafeGetCell(reportSrd, 6, 2));
                string b7 = SettingObject2String(SafeGetCell(reportSrd, 7, 2));
                if (IsModernSummaryLabel(b6) || IsModernSummaryLabel(b7))
                    return Define.CMP_SCHEMA_MODERN;
            }

            // 구형: A3 = By SDS JCS
            string a3 = SettingObject2String(SafeGetCell(reportSrd, 3, 1));
            if (IsStringContains(a3, "By SDS JCS"))
                return Define.CMP_SCHEMA_LEGACY;

            // 신형 마커가 시트명에 없어도 본문 라벨로 판별
            string label6 = SettingObject2String(SafeGetCell(reportSrd, 6, 2));
            string label7 = SettingObject2String(SafeGetCell(reportSrd, 7, 2));
            if (IsModernSummaryLabel(label6) && IsModernSummaryLabel(label7))
                return Define.CMP_SCHEMA_MODERN;

            // 구형 Instances/Connectors 라벨 (B6/B7)
            if (IsStringContains(label6, "Instance") && IsStringContains(label7, "Connector"))
                return Define.CMP_SCHEMA_LEGACY;

            // 타이틀 행에 BIM 비교 요약
            for (int r = 1; r <= Math.Min(3, reportSrd.obj_used_load_values.GetLength(0)); r++)
            {
                for (int c = 1; c <= Math.Min(4, reportSrd.obj_used_load_values.GetLength(1)); c++)
                {
                    string v = SettingObject2String(SafeGetCell(reportSrd, r, c));
                    if (IsStringContains(v, "BIM 비교 요약") || IsStringContains(v, "BIM 对比摘要"))
                        return Define.CMP_SCHEMA_MODERN;
                    if (IsStringContains(v, "Result REPORT"))
                        return Define.CMP_SCHEMA_LEGACY;
                }
            }

            return string.Empty;
        }

        private static bool IsModernSummaryLabel(string label)
        {
            if (string.IsNullOrWhiteSpace(label)) return false;
            return label.IndexOf("객체", StringComparison.OrdinalIgnoreCase) >= 0
                || label.IndexOf("커넥터", StringComparison.OrdinalIgnoreCase) >= 0
                || label.IndexOf("构件", StringComparison.OrdinalIgnoreCase) >= 0
                || label.IndexOf("连接点", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private object SafeGetCell(SheetReadData srd, int row, int col)
        {
            if (srd?.obj_used_load_values == null) return null;
            int rMax = srd.obj_used_load_values.GetLength(0);
            int cMax = srd.obj_used_load_values.GetLength(1);
            if (row < 1 || col < 1 || row > rMax || col > cMax) return null;
            return srd.obj_used_load_values[row, col];
        }

        private bool ValidateCompareDetailSheets(List<SheetReadData> srdlist, string schema)
        {
            if (srdlist == null || srdlist.Count < 7) return false;

            // 상세 시트(2~7): 헤더에 Instance Id 존재
            for (int i = 1; i < 7; i++)
            {
                if (!SheetHasHeaderValue(srdlist[i], Define.INSTANCE_ID))
                {
                    log.WriteLog($"[CompareResult] detail sheet {i + 1} missing '{Define.INSTANCE_ID}' schema={schema}");
                    return false;
                }
            }
            return true;
        }

        private bool SheetHasHeaderValue(SheetReadData srd, string header)
        {
            if (srd?.obj_used_load_values == null) return false;
            int rMax = Math.Min(3, srd.obj_used_load_values.GetLength(0));
            int cMax = srd.obj_used_load_values.GetLength(1);
            for (int r = 1; r <= rMax; r++)
            {
                for (int c = 1; c <= cMax; c++)
                {
                    string v = SettingObject2String(srd.obj_used_load_values[r, c]);
                    if (!string.IsNullOrEmpty(v) && v.Equals(header, StringComparison.OrdinalIgnoreCase))
                        return true;
                }
            }
            return false;
        }

        /// <summary>
        /// Compare 요약 시트에서 인스턴스/커넥터 추가·삭제·변경·기준수량을 읽는다.
        /// </summary>
        public bool TryReadCompareSummaryCounts(SheetReadData reportSrd, string schema,
            out int insCount, out int conCount,
            out int addIns, out int delIns, out int modIns,
            out int addCon, out int delCon, out int modCon)
        {
            insCount = conCount = addIns = delIns = modIns = addCon = delCon = modCon = 0;
            if (reportSrd?.obj_used_load_values == null) return false;

            NumberStyles style = NumberStyles.AllowThousands | NumberStyles.AllowDecimalPoint | NumberStyles.AllowLeadingSign;
            CultureInfo culture = CultureInfo.InvariantCulture;

            bool ParseCell(int row, int col, out int value)
            {
                value = 0;
                string s = SettingObject2String(SafeGetCell(reportSrd, row, col));
                if (string.IsNullOrWhiteSpace(s) || s == "—" || s == "-") return false;
                if (double.TryParse(s, style, culture, out double d))
                {
                    value = (int)Math.Round(d);
                    return true;
                }
                return int.TryParse(s, style, culture, out value);
            }

            if (Define.CMP_SCHEMA_MODERN.Equals(schema))
            {
                // WritePair: C=prev D=curr E=rate F=add G=del H=mod  (row6=객체, row7=커넥터)
                ParseCell(6, 4, out int currIns);
                ParseCell(6, 3, out int prevIns);
                insCount = currIns > 0 ? currIns : prevIns;
                ParseCell(6, 6, out addIns);
                ParseCell(6, 7, out delIns);
                ParseCell(6, 8, out modIns);

                ParseCell(7, 4, out int currCon);
                ParseCell(7, 3, out int prevCon);
                conCount = currCon > 0 ? currCon : prevCon;
                ParseCell(7, 6, out addCon);
                ParseCell(7, 7, out delCon);
                ParseCell(7, 8, out modCon);
                return insCount > 0 || (addIns + delIns + modIns + addCon + delCon + modCon) > 0;
            }

            // Legacy Out2ExcelCompareResult:
            // row6/7 col: 2=label 3=prevFile 4=currFile 5=rate 6=prevCnt 7=currCnt 8=add 9=del 10=mod
            ParseCell(6, 7, out insCount);
            if (insCount <= 0) ParseCell(6, 6, out insCount);
            ParseCell(6, 8, out addIns);
            ParseCell(6, 9, out delIns);
            ParseCell(6, 10, out modIns);

            ParseCell(7, 7, out conCount);
            if (conCount <= 0) ParseCell(7, 6, out conCount);
            ParseCell(7, 8, out addCon);
            ParseCell(7, 9, out delCon);
            ParseCell(7, 10, out modCon);
            return insCount > 0;
        }

        public void Debug_StrLoadValues_SingleSRD(SheetReadData srd)
        {
            log.WriteLog("Debug_StrLoadValues_SingleSRD");

            if (null == srd)
            {
                log.WriteLog("Null SRD");
                return;
            }

            for (int r = 0; r < srd.str_load_values.GetLength(0); r++)
            {
                string line = $"[{r}]: ";
                for (int c = 0; c < srd.str_load_values.GetLength(1); c++)
                {
                    line += $"{srd.str_load_values[r, c]}, ";
                }
                log.WriteLog(line);
            }
        }       

        public bool LoadDataFromClosedSingleSheet(string fullpath, int nTargetSheet, SheetReadData srd)
        {
            Stopwatch sw = new Stopwatch();
            sw.Start();

            X.Application excel;
            if (null != m_excel)
                excel = m_excel;
            else
                excel = new X.Application();

            // 엑셀이 안 열려 있는 경우
            if (excel == null)
            {
                PopUp_Error("Excel Error!");
                return false;
            }

            X.Workbooks workbooks = excel.Workbooks;
            if (null == workbooks)
            {
                PopUp_Error("workbooks Error!");
                return false;
            }

            X.Workbook workbook = workbooks.Open(fullpath);
            if (null == workbook)
            {
                PopUp_Error("workbook Error!");
                return false;
            }

            try
            {
                X.Worksheet ws = workbook.Sheets.Item[nTargetSheet] as X.Worksheet;
                if (ws == null)
                    return false;

                log.WriteLog("Read Excel Sheet Name: " + ws.Name);

                // 시트 내 모든 데이터 range에 담는다
                var range = ws.UsedRange; //데이터가 있는 공간만
                for (int r = 1; r < 10; r++)
                {
                    if (ws.Cells[r, 1] == range.Cells[1, 1])
                    {
                        log.WriteLog($"Diff {r} {r - 1}");
                        srd.nSheetUsedRangeStartRow = r;
                        break;
                    }
                }                
                srd.nSheetIndex = nTargetSheet;
                srd.strSheetName = ws.Name;
                srd.obj_used_load_values = new object[range.Rows.Count + 1, range.Columns.Count + 1];
                srd.obj_used_load_values = (object[,])range.get_Value(); //속도up

                ReleaseExcelObject(ws);
            }
            catch (Exception ex)
            {
                PopUp_Error(ex.Message);
            }
            finally
            { 
                FinalReleaseExcelResource(workbook, workbooks, excel);

                sw.Stop();
            }

            return true;
        }

        public string GetOpenExcelfilename()
        {
            // 이미 열려있는 엑셀 파일 데이터 읽기
            X.Application openExcel = (X.Application)Marshal.GetActiveObject("Excel.Application");
            // 엑셀이 안 열려 있는 경우
            if (openExcel == null)
            {
                PopUp_Error("열려 있는 엑셀이 없습니다!");
                return "Excel Error";
            }
            // 활성화된 엑셀이 맞는지 확인
            X.Workbook workbook = openExcel.ActiveWorkbook;
            if (workbook == null)
            {
                MessageBox.Show("활성화된 엑셀이 null입니다!\n");
                return "Excel Error";
            }

            return workbook.Name;
        }

        public bool LoadDataFromOpenedSingleSheet(int nTargetSheet, SheetReadData srd)
        {
            // 이미 열려있는 엑셀 파일 데이터 읽기
            X.Application openExcel = (X.Application)Marshal.GetActiveObject("Excel.Application");
            // 엑셀이 안 열려 있는 경우
            if (openExcel == null)
            {
                PopUp_Error("열려 있는 엑셀이 없습니다!");
                return false;
            }
            // 활성화된 엑셀이 맞는지 확인
            X.Workbook workbook = openExcel.ActiveWorkbook;
            if (workbook == null)
            {
                MessageBox.Show("활성화된 엑셀이 null입니다!\n");
                return false;
            }

            try
            {
                X.Worksheet ws = workbook.Sheets.Item[nTargetSheet] as X.Worksheet;
                if (ws == null)
                    return false;

                log.WriteLog($"Read Excel Sheet Name: {ws.Name} sheetIndex: {nTargetSheet}");

                // 시트 내 모든 데이터 range에 담는다
                var range = ws.UsedRange;
                srd.nSheetIndex = nTargetSheet;
                srd.strSheetName = ws.Name;
                srd.obj_used_load_values = new object[range.Rows.Count + 1, range.Columns.Count + 1];
                srd.obj_used_load_values = (object[,])range.get_Value(); //속도up

                ReleaseExcelObject(ws);
            }
            catch (Exception ex)
            {
                PopUp_Error(ex.Message);
            }
            finally
            {
                ReleaseExcelObject(workbook);
                ReleaseExcelObject(openExcel);
            }

            return true;
        }

        public int FindExcelSheetIndexThruName(string name, X.Workbook wb)
        {
            if (null == wb || wb.Sheets.Count == 0)
                return -1;

            for (int i = 1; i <= wb.Sheets.Count; i++)
            {
                X.Worksheet ws = wb.Sheets.Item[i] as X.Worksheet;
                if (ws == null || X.XlSheetVisibility.xlSheetHidden == ws.Visible) continue;

                //log.WriteLog($"{ws.Name} vs {name}");

                if (IsStringContains(ws.Name, name))
                {
                    //log.WriteLog($"Find out! {ws.Name} {i}");
                    return i;
                }

                ReleaseExcelObject(ws);
            }

            return -1;
        }

        public int GetIndexOfElementInStringArray(string[] array, string value)
        {
            for (int i = 0; i < array.Length; i++)
            {
                if (array[i].Equals(value))
                {
                    return i;
                }
            }

            return -1;
        }

        public void CompareTwoSRD(SheetReadData srdA, SheetReadData srdB,
            string keyheader, int nMode,
            out string[,] write_arr, out string[,] write_arrA, out string[,] write_arrB,
            out int write_row)
        {
            write_arr = new string[5, 5];
            List<string> onlyListA = new List<string>();
            List<string> onlyListB = new List<string>();
            write_arrA = null;
            write_arrB = null;

            write_row = 0;

            if (string.IsNullOrEmpty(keyheader))
            {
                log.WriteLog("NULL keyheader");
                return;
            }

            int[] map = new int[srdA.str_valid_headers.Length];
            for (int i = 0; i < srdA.str_valid_headers.Length; i++)
            {
                map[i] = GetIndexOfElementInStringArray(srdB.str_valid_headers, srdA.str_valid_headers[i]);
            }
            //map[0]의 의미는 a 헤더의 0번째 값이 b 헤더의 몇 번째 헤더인지 매핑

            int keyIndexA = GetIndexOfElementInStringArray(srdA.str_valid_headers, keyheader);
            int keyIndexB = GetIndexOfElementInStringArray(srdB.str_valid_headers, keyheader);

            if (keyIndexA == -1 || keyIndexB == -1) return;

            Dictionary<string, List<string>> keyValuePairsA = new Dictionary<string, List<string>>();
            Dictionary<string, List<string>> keyValuePairsB = new Dictionary<string, List<string>>();

            string keyValueA, keyValueB;
            //A 기준 전체 데이터 list에 적재
            for (int r = 1; r < srdA.str_load_values.GetLength(0) - 1; r++)
            {
                //행마다 초기화
                keyValueA = null;
                List<string> valuesA = new List<string>();

                for (int c = 0; c < srdA.str_valid_headers.Length; c++)
                {
                    if (keyIndexA == c)
                    {
                        keyValueA = srdA.str_load_values[r, c];
                    }
                    else //키 값 제외 순서대로 리스트 추가
                    {
                        valuesA.Add(srdA.str_load_values[r, c]);
                    }
                }

                //딕셔너리 완성
                if (!string.IsNullOrEmpty(keyValueA) && !keyValuePairsA.ContainsKey(keyValueA))
                    keyValuePairsA.Add(keyValueA, valuesA);
                else if (!string.IsNullOrEmpty(keyValueA))
                    log.WriteLog($"[A] Dulplicated Key! {keyValueA}");
            }

            //B는 map 참조해서 A의 헤더 순서대로 데이터 적재가 필요하다
            for (int r = 1; r < srdB.str_load_values.GetLength(0) - 1; r++)
            {
                //행마다 초기화
                keyValueB = null;
                List<string> valuesB = new List<string>();

                for (int c = 0; c < srdB.str_valid_headers.Length; c++)
                {
                    if (keyIndexB == map[c])
                    {
                        keyValueB = srdB.str_load_values[r, map[c]];
                    }
                    else //키 값 제외 순서대로 리스트 추가
                    {
                        valuesB.Add(srdB.str_load_values[r, map[c]]);
                    }
                }

                //딕셔너리 완성
                if (!string.IsNullOrEmpty(keyValueB) && !keyValuePairsB.ContainsKey(keyValueB))
                    keyValuePairsB.Add(keyValueB, valuesB);
                else if (!string.IsNullOrEmpty(keyValueB))
                    log.WriteLog($"[B] Dulplicated Key! {keyValueB}");
            }

            //차이점 도출
            //A 기준
            write_arr = new string[keyValuePairsA.Keys.Count + 2, (srdA.str_valid_headers.Length * 2) - 1];

            int wr = 0;
            int wc = 0;

            //KeyHeader 중심
            write_arr[wr, wc++] = keyheader; //(0,0)

            //나머지 헤더열 작성
            for (int c = 0; c < srdA.str_valid_headers.Length; c++)
            {
                if (c != keyIndexA)
                {
                    write_arr[wr, wc++] = $"[A] {srdA.str_valid_headers[c]}";
                    write_arr[wr, wc++] = $"[B] {srdA.str_valid_headers[c]}";
                }
            }

            wr = 1;
            foreach (var A in keyValuePairsA)
            {
                wc = 0;

                write_arr[wr, wc++] = A.Key;

                List<string> valuesB = new List<string>();
                //A의 key가 B에 없는 경우
                if (!keyValuePairsB.TryGetValue(A.Key, out valuesB))
                {
                    onlyListA.Add(A.Key);
                }
                else
                {
                    //int nExistDiff = 0;
                    int[] map_arr = new int[srdA.str_valid_headers.Length - 1];
                    for (int i = 0; i < map_arr.Length; i++)
                        map_arr[i] = 0;

                    for (int i = 0; i < srdA.str_valid_headers.Length - 1; i++)
                    {
                        string a = A.Value[i];
                        string b = valuesB[i];

                        if (string.IsNullOrEmpty(a) && !string.IsNullOrEmpty(a))
                        {//a 값이 공백인 경우
                            write_arr[wr, wc++] = "-";
                            write_arr[wr, wc++] = b;

                            map_arr[i]++;
                        }
                        else if (!string.IsNullOrEmpty(a) && string.IsNullOrEmpty(a))
                        {
                            write_arr[wr, wc++] = a;
                            write_arr[wr, wc++] = "-";

                            map_arr[i]++;
                        }
                        else if (string.IsNullOrEmpty(a) && string.IsNullOrEmpty(b))
                        {
                            if (nMode == 1) //all
                            {
                                write_arr[wr, wc++] = "-";
                                write_arr[wr, wc++] = "-";
                            }
                        }
                        else if (!a.Equals(b))
                        {
                            if (nMode == 1)
                            {
                                write_arr[wr, wc++] = a;
                                write_arr[wr, wc++] = b;
                            }
                            else 
                            {
                                int idx = (i * 2) + 1;
                                write_arr[wr, idx] = a;
                                write_arr[wr, idx+1] = b;
                            }

                            map_arr[i]++;
                        }
                        else
                        {
                            if (nMode == 1)
                            {
                                write_arr[wr, wc++] = "-";
                                write_arr[wr, wc++] = "-";
                            }
                        }
                    }

                    if (nMode == 2)
                    {
                        //모두 동일한 지 여부 확인
                        int nTotal = 0;
                        for (int i = 0; i < map_arr.Length; i++)
                            nTotal += map_arr[i];

                        //모두 동일한 행에 대해선 write pointer를 증가시키지 않는다
                        if (nTotal > 0)
                        {
                            wr++;
                        }
                        else
                        {
                            //마지막 key값 쓰는 것 방지
                            write_arr[wr, 0] = "";
                        }
                    }
                    else
                        wr++;
                }
            }

            write_row = wr;

            foreach (var B in keyValuePairsB)
            {
                List<string> values = new List<string>();
                //A의 key가 B에 없는 경우
                if (!keyValuePairsA.TryGetValue(B.Key, out values))
                {
                    onlyListB.Add(B.Key);
                }
            }
        }

        public string GetS5DPostion(string var)
        {
            return GetS5DPositionWithoutMM(var).ToString();
        }

        public double GetFRMPosition(string var)
        {
            double d = -1;
            if (string.IsNullOrEmpty(var))
                return -1;
            else
            {
                if (Double.TryParse(var, out d))
                {
                    return Math.Round(d, 0);
                }
                else
                    return -1;
            }
        }

        public double GetS5DPositionWithoutMM(string str)
        {
            if (string.IsNullOrEmpty(str))
                return -1;
            else
            {
                int subIndex = str.IndexOf("m") - 2;
                if (subIndex >= 0)
                {
                    string var = str.Substring(1, subIndex);
                    return Math.Round(Double.Parse(var), 0);
                }
                else
                    return -1;
            }
        }

        public void TerminateApplication()
        {
            FinalReleaseExcelResource(null, null, m_excel);
        }

        public bool UpdateSingleColAtClosedExcel(string path, int nTargetSheet, int WSR, int WSC, string[,] write_arr)
        {
            X.Application excel;
            if (null != m_excel)
                excel = m_excel;
            else
                excel = new X.Application();
            // 엑셀이 안 열려 있는 경우
            if (excel == null)
            {
                PopUp_Error("Excel Error!");
                return false;
            }

            X.Workbooks wbs = excel.Workbooks;
            if (null == wbs)
            {
                PopUp_Error("workbooks Error!");
                return false;
            }

            X.Workbook wb = wbs.Open(path);
            if (null == wb)
            {
                PopUp_Error("workbook Error!");
                return false;
            }

            X.Worksheet ws = (X.Worksheet)wb.Worksheets[nTargetSheet];

            int nWriteStartCol = WSC; //엑셀 시작 열 위치
            int nWriteEndCol = nWriteStartCol + write_arr.GetLength(1) - 1;
            int nWriteEndRow = write_arr.GetLength(0) + WSR - 1;

            string startCell = $"{DecToAlphabet(nWriteStartCol) + WSR.ToString()}";
            string endCell = $"{DecToAlphabet(nWriteEndCol) + nWriteEndRow.ToString()}";

            log.WriteLog($"{startCell} ~ {endCell}");

            try
            {
                //cells 명령어는 속도가 너무 느려서 배열로 처리한다.
                ws.get_Range(startCell, endCell).Value = write_arr;
                //가운데 및 자동 열 확장
                var range = ws.get_Range(startCell, endCell);
                range.EntireColumn.AutoFit();//Fit하게

                string folderPath = GetPathFromFilePath(path); //+"JEX_AUTO";
                string fileFullName = path.Substring(path.LastIndexOf('\\'));
                string fileShortName = fileFullName.Substring(0, fileFullName.LastIndexOf('.'));
                //log.WriteLog("filename: " + fileFullName + " path: " + folderPath + fileShortName);
                string saveFilePath = $"{folderPath}{fileShortName} _ {DateTime.Now.ToString("yyyy_MM_dd HH_mm_ss")} _정합성_AUTO_.xlsx";

                //Design
                SetCell_TableBorderLine(ws, startCell, endCell);
                SetCell_BoldText(ws, startCell, $"{DecToAlphabet(nWriteEndCol) + WSR.ToString()}");
                SetCell_BackGroundColor(ws, startCell, $"{DecToAlphabet(nWriteEndCol) + WSR.ToString()}", 255,204,000);

                //Excel 저장            
                wb.SaveAs(saveFilePath,
                    X.XlFileFormat.xlOpenXMLWorkbook,
                    System.Reflection.Missing.Value,
                    System.Reflection.Missing.Value,
                    false,
                    false,
                    X.XlSaveAsAccessMode.xlNoChange,
                    X.XlSaveConflictResolution.xlUserResolution,
                    true,
                    System.Reflection.Missing.Value,
                    System.Reflection.Missing.Value,
                    System.Reflection.Missing.Value);

                ReleaseExcelObject(ws);
            }
            catch (Exception ex)
            {
                PopUp_Error(ex.Message);
            }
            finally
            {
                FinalReleaseExcelResource(wb, wbs, excel);
            }

            return true;
        }


        public bool UpdateSingleColAtOpenedExcel(int nTargetSheet, int WR, int WC, string[] write_arr)
        {
            // 이미 열려있는 엑셀 파일 데이터 읽기
            X.Application openExcel = (X.Application)Marshal.GetActiveObject("Excel.Application");
            // 엑셀이 안 열려 있는 경우
            if (openExcel == null)
            {
                PopUp_Error("열려 있는 엑셀이 없습니다!");
                return false;
            }

            X.Workbooks workbooks = openExcel.Workbooks;
            X.Workbook workbook = workbooks.Add(System.Reflection.Missing.Value);
            X.Worksheet worksheet = workbook.Sheets.Item[nTargetSheet] as X.Worksheet;

            log.WriteLog($"{DecToAlphabet(WC-1)+WR.ToString()} ~ {DecToAlphabet(WC-1) + write_arr.Length.ToString()}");

            try
            {
                //cells 명령어는 속도가 너무 느려서 배열로 처리한다.
                worksheet.get_Range(DecToAlphabet(WC-1)+WR.ToString(),
                    DecToAlphabet(WC-1) + write_arr.Length.ToString()).Value
                    = write_arr;
                //가운데 및 자동 열 확장
                var range = worksheet.get_Range(DecToAlphabet(WC-1) + WR.ToString(),
                    DecToAlphabet(WC-1) + write_arr.Length.ToString());
                range.EntireColumn.AutoFit();//Fit하게

                //엑셀 결과물 띄워놓기...작업할때 user가 건드리면?
                openExcel.Visible = true;
                openExcel.UserControl = false;
            }
            catch (Exception ex)
            {
                PopUp_Error(ex.Message);
            }
            finally
            {
                ;
            }

            return true;
        }

        public void GetSRDFromSingleOpenExcelWithHeaders(int nTargetSheetIndex, string[] header, out SheetReadData srd)
        {
            srd = new SheetReadData();

            if (!LoadDataFromOpenedSingleSheet(nTargetSheetIndex, srd))
            {
                PopUp_Error("Error from read excel sheet");
                return;
            }

            SetValidSheetHeaders(srd, header);
            FindValidColumnIndex(srd);
            CastObject2String(srd);
        }

        public bool GetSRDFromSingleClosedExcelWithHeaders(int nTargetSheetIndex, string path, string[] header, out SheetReadData srd)
        {
            srd = new SheetReadData();

            if (!LoadDataFromClosedSingleSheet(path, nTargetSheetIndex, srd))
            {
                PopUp_Error("Error from read excel sheet");
                return false;
            }

            if (!SetValidSheetHeaders(srd, header) ||
                !FindValidColumnIndex(srd) |
                !CastObject2String(srd))
                return false;

            //Stopwatch sw = new Stopwatch();
            //sw.Start();            

            //log.WriteLog($"[TIME] after all cast obj 2 str {sw.ElapsedMilliseconds} msec");

            return true;
        }


        public bool GetSRDListFromSingleOpenEDM(List<string> namelist, string[] header, WRITE_MODE mode, out List<SheetReadData> srdlist)
        {
            if (!LoadAllSheetsFromEDMOpenedExcelThruSheetNameArray(namelist, out srdlist))
            {
                PopUp_Error("Error from read excel sheet");
                return false;
            }

            foreach (SheetReadData srd in srdlist)
            {
                log.WriteLog($"{srd.strSheetName}");

                SetValidSheetHeaders(srd, header);
                FindValidColumnIndex(srd);
                CastObject2String(srd, mode);

                //log.WriteLog($"[1]{srd.str_load_values[0, 1]}");
            }

            return true;
        }

        //특정 경로에 있는 엑셀의 sheet를 nStartSheet~nEndSheet (N~N) 만큼 읽어서
        //--유효한 sheet의 모든 데이터는 srd에 저장
        public bool LoadSelectedSheetsFromSingleExcel(string fullpath, int nStartSheet, int nEndSheet, List<SheetReadData> srdlist)
        {
            //X.Application excel;
            //if (null != m_excel)
            //    excel = m_excel;
            //else
            X.Application excel = new X.Application();

            // 엑셀이 안 열려 있는 경우
            if (excel == null)
            {
                PopUp_Error("Excel Error!");
                return false;
            }

            X.Workbooks workbooks = excel.Workbooks;
            if (null == workbooks)
            {
                PopUp_Error("workbooks Error!");
                return false;
            }

            X.Workbook workbook = workbooks.Open(fullpath);
            if (null == workbook)
            {
                PopUp_Error("workbook Error!");
                return false;
            }

            srdlist.Clear();

            try
            {
                // 읽기 필요한 sheet만큼 생성
                for (int i = nStartSheet; i <= nEndSheet; i++)
                {
                    X.Worksheet ws = workbook.Sheets.Item[i] as X.Worksheet;
                    if (ws == null)
                        return false;

                    //log.WriteLog($"[{i}]Read Excel Sheet Name: " + ws.Name);

                    // 시트 내 모든 데이터 range에 담는다
                    var range = ws.UsedRange;
                    int nMaxRow = range.Rows.Count;
                    int nMaxCol = range.Columns.Count;

                    SheetReadData data = new SheetReadData();
                    data.nSheetIndex = i;
                    data.strSheetName = ws.Name;
                    data.obj_used_load_values = new object[nMaxRow + 1, nMaxCol + 1];
                    data.obj_used_load_values = (object[,])range.get_Value(); //속도up

                    srdlist.Add(data);

                    ReleaseExcelObject(ws);
                }
            }
            catch (Exception ex)
            {
                log.WriteLog($"[EXCEL][READ][!ERROR!] {fullpath} {ex.Message} {ex.InnerException} {ex.Data.Keys.Count} {ex.Data.Values.Count}");
                PopUp_Error(ex.Message);
                return false;
            }
            finally
            {
                //ReleaseExcelObject(workbook);
                //ReleaseExcelObject(workbooks);
                //ReleaseExcelObject(excel);
                //엑셀 프로세스가 닫히지 않는 오류 잡기 위한 함수
                FinalReleaseExcelResource(workbook, workbooks, excel);
            }

            return true;
        }


        public bool LoadAllSheetsFromEDMOpenedExcelThruSheetNameArray(List<string> namelist, out List<SheetReadData> srdlist)
        {
            srdlist = new List<SheetReadData>();

            // 이미 열려있는 엑셀 파일 데이터 읽기
            X.Application openExcel = (X.Application)Marshal.GetActiveObject("Excel.Application");
            // 엑셀이 안 열려 있는 경우
            if (openExcel == null)
            {
                PopUp_Error("열려 있는 엑셀이 없습니다!");
                return false;
            }
            // 활성화된 엑셀이 맞는지 확인
            X.Workbook workbook = openExcel.ActiveWorkbook;
            if (MessageBox.Show("활성화된 엑셀 파일명이 올바른지 확인바랍니다\n" + workbook.Name, "확인",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.No)
            {
                MessageBox.Show("올바른 엑셀 파일을 활성화 해야합니다\n" + workbook.Name);
                return false;
            }

            try
            {
                foreach (string name in namelist)
                {
                    //log.WriteLog($"Try Read {name}" );

                    SheetReadData srd = new SheetReadData();
                    if (!LoadDataFromEDMOpenedExcelThruSheetName(name, workbook, out srd)) continue;

                    log.WriteLog($"{name} -> {srd.strSheetName}");

                    if (null != srd && !string.IsNullOrEmpty(srd.strSheetName))
                        srdlist.Add(srd);
                }
            }
            catch (Exception ex)
            {
                PopUp_Error(ex.Message + ex.StackTrace);
            }
            finally
            {
                ReleaseExcelObject(workbook);
                ReleaseExcelObject(openExcel);
            }

            return true;
        }

        public bool ReadMultiSheetsFromEDMBySheetNamesThruHeaders(
            List<string> namelist, 
            List<string[]> headlist, 
            out List<SheetReadData> srdlist)
        {
            srdlist = new List<SheetReadData>();

            if (null == namelist || null == headlist)
                return false;

            for (int i = 0; i < namelist.Count; i++)
            {
                string sheet_name = namelist[i];
                string[] valid_header = headlist[i];

                SheetReadData srd = new SheetReadData();

                log.WriteLog($"[SRD] Start Read Sheet Name:{sheet_name}");

                if (!ReadSingleSheetFromEDMBySheetNameThruHeader(sheet_name, valid_header, out srd))
                {
                    log.WriteLog($"[SRD] ERROR! READ SHEET Name:{sheet_name}\n");
                    continue;
                }

                srdlist.Add(srd);

                log.WriteLog($"[SRD] Read Completed! Sheet Name:{sheet_name}\n");
            }

            return true;
        }

        public void GerHeaderListFromSRD(SheetReadData srd, int nHeaderRow, out List<string> list)
        {
            //log.WriteLog($"GerHeaderListFromSRD {nHeaderRow}");

            list = new List<string>();

            //header
            int nRow = nHeaderRow;
            int nCol = srd.obj_used_load_values.GetLength(1) + 1;

            for (int i = 1; i < nCol; i++)
            {
                string str = SettingObject2String(srd.obj_used_load_values[nRow, i]);
                list.Add(str);
            }            
        }
        
        public int GerHeaderRowFromSRD(SheetReadData srd)
        {
            int nRow = srd.obj_used_load_values.GetLength(0) + 1;
            int nCol = srd.obj_used_load_values.GetLength(1) + 1;

            for (int r = 1; r < nRow-2; r++)
            {
                for (int c = 1; c < nCol-2; c++)
                {
                    if (null != srd.obj_used_load_values[r, c] &&
                        null != srd.obj_used_load_values[r, c + 1] &&
                        null != srd.obj_used_load_values[r, c + 2])
                        return r;
                }
            }

            return -1;
        }

        public bool ReadMultiFilesFromSelectedPathWithSheetNoAndHeader(string folderpath,
            int nTargetSheet,
            out List<SheetReadData> list)
        {
            list = new List<SheetReadData>();



            return true;
        }

        public bool ReadSingleSheetFromEDMBySheetNoThruHeader(int nTargetSheet,
            string[] header,
            out SheetReadData srd)
        {
            srd = null;
            SheetReadData temp = new SheetReadData();
            if (!LoadDataFromOpenedSingleSheet(nTargetSheet, temp))
            {                
                return false;
            }

            if (SetValidSheetHeaders(temp, header) &&
                FindValidColumnIndex(temp) &&
                CastObject2String(temp))
            {
                srd = temp;
                return true;
            }

            return false;
        }

        public bool ReadSingleSheetFromEDMBySheetNameThruHeader(string name, 
            string[] header, 
            out SheetReadData srd)
        {
            if (!LoadDataFromEDMOpenedExcelThruSheetName(name, out srd))
                return false;

            if (SetValidSheetHeaders(srd, header) &&
                FindValidColumnIndex(srd) &&
                CastObject2String(srd))
            {
                return true;
            }

            return false;
        }

        public void FinalReleaseExcelResource(X.Workbook wb, X.Workbooks ws, X.Application excel)
        {
            if (null == excel)
                return;

            if (null != wb)
                wb.Close();

            uint excelprocessId = 0;
            if (null != excel)              
                GetWindowThreadProcessId(new IntPtr(excel.Hwnd), out excelprocessId);

            if (null != ws)
                ws.Close();

            if (null != excel)
                excel.Quit();

            ReleaseExcelObject(wb);
            ReleaseExcelObject(ws);
            ReleaseExcelObject(excel);

            try
            {
                //강제 종료
                if (excelprocessId != 0)
                {
                    Process excelProcess = Process.GetProcessById((int)excelprocessId);
                    if (excelProcess.CloseMainWindow())
                    {
                        excelProcess.Close();

                        excelProcess.Refresh();

                        if (!excelProcess.HasExited)
                        {
                            if (excelProcess.WaitForExit(10000) && !excelProcess.HasExited)
                            {
                                excelProcess.Kill();
                            }
                        }
                    }                               
                }
            }
            catch (Exception ex)
            {
                log.WriteLog($"[Release Excel Resource] {ex.Message}");
            }
        }

        public bool LoadDataFromEDMOpenedExcelThruSheetName(string name, out SheetReadData srd)
        {
            srd = new SheetReadData();

            // 이미 열려있는 엑셀 파일 데이터 읽기
            X.Application openExcel = (X.Application)Marshal.GetActiveObject("Excel.Application");
            // 엑셀이 안 열려 있는 경우
            if (openExcel == null)
            {
                PopUp_Error("열려 있는 엑셀이 없습니다!");
                return false;
            }

            // 활성화된 엑셀이 맞는지 확인
            X.Workbook workbook = openExcel.ActiveWorkbook;
            try
            {
                int nSheetIndex = FindExcelSheetIndexThruName(name, workbook);

                if (-1 == nSheetIndex)
                {
                    log.WriteLog("Find ExcelSheetIndexThruName -1");
                    return false;
                }

                X.Worksheet ws = workbook.Sheets.Item[nSheetIndex] as X.Worksheet;
                if (ws == null)
                {
                    log.WriteLog("ws null");
                    return false;
                }


                // 시트 내 모든 데이터 range에 담는다
                X.Range range = ws.UsedRange;
                log.WriteLog($"{range.Rows.Count} {range.Columns.Count}");

                srd.nSheetIndex = nSheetIndex;
                srd.strSheetName = ws.Name;

                int max = range.Rows.Count;
                if (max > 5000)
                    max = 5000;

                srd.obj_used_load_values = new object[max, range.Columns.Count + 1];
                srd.obj_used_load_values = (object[,])range.get_Value(); //속도up

                log.WriteLog($"* Read raw data from single sheet {workbook.Title} {ws.Name}: {max} x {range.Columns.Count}");

                ReleaseExcelObject(ws);
            }
            catch (Exception ex)
            {
                PopUp_Error(ex.Message);
            }            
            finally
            {
                ReleaseExcelObject(workbook);                
            }
            

            return true;
        }

        public bool GetClosedExcelSheetNameList(string filepath, out List<string> list)
        {
            list = new List<string>();

            //log.WriteLog($"[GetClosedExcelSheetNameList] arg filepath {filepath}");

            if (string.IsNullOrEmpty(filepath))
            {
                PopUp_Error("File Path Error!");
                return false;
            }

            //X.Application excel = new X.Application();
            // 엑셀이 안 열려 있는 경우
            if (null == m_excel)
            {
                m_excel = new X.Application();

                if (null == m_excel)
                {
                    PopUp_Error("Excel Error!");
                    return false;
                }
            }

            X.Workbooks workbooks = m_excel.Workbooks;
            if (null == workbooks)
            {
                PopUp_Error("workbooks Error!");
                return false;
            }

            X.Workbook wb = workbooks.Open(filepath);
            if (null == wb)
            {
                PopUp_Error("workbook Error!");
                return false;
            }

            for (int i = 1; i <= wb.Sheets.Count; i++)
            {
                X.Worksheet ws = wb.Sheets.Item[i] as X.Worksheet;
                list.Add(ws.Name);

                ReleaseExcelObject(ws);                
            }

            FinalReleaseExcelResource(wb, workbooks, m_excel);

            return true;
        }

        public void TerminateProgram()
        {
            if (null != m_excel)
                FinalReleaseExcelResource(null, null, m_excel);
        }
        public bool GetClosedExcelSRD(string filepath, int sheetIndex, int nHeaderRow, out SheetReadData srd)
        {
            srd = new SheetReadData();

            //log.WriteLog($"[GetClosedExcelSRD] arg filepath {filepath}");

            if (string.IsNullOrEmpty(filepath))
            {
                PopUp_Error("File Path Error!");
                return false;
            }

            Stopwatch sw = new Stopwatch();
            sw.Start();

            X.Application excel;
            if (null != m_excel)
                excel = m_excel;
            else
                excel = new X.Application();

            // 엑셀이 안 열려 있는 경우
            if (excel == null)
            {
                PopUp_Error("Excel Error!");
                return false;
            }

            //log.WriteLog($"[TIME] After Open Excel {sw.ElapsedMilliseconds} msec {sw.ElapsedMilliseconds / 1000} sec");
            //sw.Restart();

            X.Workbooks workbooks = excel.Workbooks;
            if (null == workbooks)
            {
                PopUp_Error("workbooks Error!");
                return false;
            }

            //log.WriteLog($"[TIME] After Open Workbooks {sw.ElapsedMilliseconds} msec {sw.ElapsedMilliseconds / 1000} sec");
            //sw.Restart();

            X.Workbook wb = workbooks.Open(filepath);
            if (null == wb)
            {
                PopUp_Error("workbook Error!");
                return false;
            }

            //log.WriteLog($"[TIME] After Open Workbook {filepath} {sw.ElapsedMilliseconds} msec {sw.ElapsedMilliseconds / 1000} sec");
            //sw.Restart();

            X.Worksheet ws = wb.Sheets.Item[sheetIndex] as X.Worksheet;

            //log.WriteLog($"[TIME] After Open Worksheet {sw.ElapsedMilliseconds} msec {sw.ElapsedMilliseconds / 1000} sec");
            //sw.Restart();
            // 시트 내 모든 데이터 range에 담는다
            var range = ws.UsedRange;
            srd.nSheetIndex = sheetIndex;
            srd.strSheetName = ws.Name;

            int nMaxRows = range.Rows.Count + 1;
            int nMaxCols = range.Columns.Count + 1;

            srd.obj_used_load_values = new object[nMaxRows, nMaxCols];
            srd.obj_used_load_values = (object[,])range.get_Value(); //속도up

            //log.WriteLog($"[TIME] After Load UsedRange {sw.ElapsedMilliseconds} msec {sw.ElapsedMilliseconds / 1000} sec\n" +
            //    $"rows:{range.Rows.Count} cols:{range.Columns.Count}");
            sw.Restart();
            ReleaseExcelObject(ws);

            FinalReleaseExcelResource(wb, workbooks, excel);     

            return true;
        }

        public bool GetSingleExcelHeaders(string filepath, string sheetName, out List<string> list)
        {
            list = new List<string>();

            if (string.IsNullOrEmpty(filepath))
            {
                PopUp_Error("File Path Error!");
                return false;
            }

            X.Application excel = new X.Application();
            // 엑셀이 안 열려 있는 경우
            if (excel == null)
            {
                PopUp_Error("Excel Error!");
                return false;
            }

            X.Workbooks workbooks = excel.Workbooks;
            if (null == workbooks)
            {
                PopUp_Error("workbooks Error!");
                return false;
            }

            X.Workbook wb = workbooks.Open(filepath);
            if (null == wb)
            {
                PopUp_Error("workbook Error!");
                return false;
            }

            int nIndex = FindExcelSheetIndexThruName(sheetName, wb);
            if (nIndex == -1)
            {
                PopUp_Error($"worksheet Error! -Can't find: {sheetName}");
                return false;
            }

            X.Worksheet ws = wb.Sheets.Item[nIndex] as X.Worksheet;
            if (null == ws)
            {
                PopUp_Error("worksheet Error!");
                return false;
            }

            ReleaseExcelObject(ws);
            ReleaseExcelObject(wb);
            ReleaseExcelObject(workbooks);
            ReleaseExcelObject(excel);

            return true;

        }


        public bool LoadDataFromEDMOpenedExcelThruSheetName(string name, X.Workbook workbook, out SheetReadData srd)
        {
            srd = new SheetReadData();

            try
            {
                int nSheetIndex = FindExcelSheetIndexThruName(name, workbook);

                if (-1 == nSheetIndex)
                    return false;

                X.Worksheet ws = workbook.Sheets.Item[nSheetIndex] as X.Worksheet;
                if (ws == null)
                    return false;

                // 시트 내 모든 데이터 range에 담는다
                var range = ws.UsedRange;
                srd.nSheetIndex = nSheetIndex;
                srd.strSheetName = ws.Name;

                int max = range.Rows.Count + 1;
                if (max > 10000)
                    max = 10000;

                srd.obj_used_load_values = new object[max, range.Columns.Count + 1];
                srd.obj_used_load_values = (object[,])range.get_Value(); //속도up

                ReleaseExcelObject(ws);
            }
            catch (Exception ex)
            {
                PopUp_Error(ex.Message);
            }
            /*
            finally
            {
                ReleaseExcelObject(workbook);                
            }
            */

            return true;
        }

        public bool LoadDataFromOpenedExcel(int nMaxSheet, List<ValidSheetCheck> vsclist, List<SheetReadData> srdlist)
        {
            // 이미 열려있는 엑셀 파일 데이터 읽기
            X.Application openExcel = (X.Application)Marshal.GetActiveObject("Excel.Application");
            // 엑셀이 안 열려 있는 경우
            if (openExcel == null)
            {
                PopUp_Error("열려 있는 엑셀이 없습니다!");
                return false;
            }
            // 활성화된 엑셀이 맞는지 확인
            X.Workbook workbook = openExcel.ActiveWorkbook;
            if (MessageBox.Show("활성화된 엑셀 파일명이 올바른지 확인바랍니다\n" + workbook.Name, "확인",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.No)
            {
                MessageBox.Show("올바른 엑셀 파일을 활성화 해야합니다\n" + workbook.Name);
                return false;
            }

            try
            {
                // 읽기 필요한 sheet만큼 생성
                for (int i = 1; i <= nMaxSheet; i++)
                {
                    X.Worksheet ws = workbook.Sheets.Item[i] as X.Worksheet;
                    if (ws == null)
                        return false;

                    //엑셀 종류와 작업 모드가 같은지 확인 필요
                    if (!IsValidExcelSheet(ws, vsclist[i - 1]))
                    {
                        PopUp_Error("This is NOT valid Layout Excel file\nSheetIndex: " + i.ToString() +
                            " Row:" + vsclist[i - 1].nRow.ToString() +
                            " Col:" + vsclist[i - 1].nCol.ToString() +
                            " CELL Should be \n" + vsclist[i - 1].strValidValue);
                        TerminateExcelSheetResource(workbook, ws);
                        return false;
                    }

                    //log.WriteLog("Read Excel Sheet Name: " + ws.Name);

                    // 시트 내 모든 데이터 range에 담는다
                    var range = ws.UsedRange;
                    SheetReadData data = new SheetReadData();
                    data.nSheetIndex = i;
                    data.strSheetName = ws.Name;
                    data.obj_used_load_values = new object[range.Rows.Count + 1, range.Columns.Count + 1];
                    data.obj_used_load_values = (object[,])range.get_Value(); //속도up

                    srdlist.Add(data);

                    ReleaseExcelObject(ws);
                }
            }
            catch (Exception ex)
            {
                PopUp_Error(ex.Message);
            }
            finally
            {
                ReleaseExcelObject(workbook);
                ReleaseExcelObject(openExcel);
            }

            return true;
        }

        public string GetUTinLN(string ln)
        {
            if (string.IsNullOrEmpty(ln))
                return ln;

            string[] sp = ln.Split('_');
            if (sp.Length < 3)
                return ln;

            return sp[1];
        }

        public string GetPjtHeader(string lineName)
        {
            if (IsStringContains(lineName, "PH1"))//if (dropDownItemName.Equals("X2-PH1"))
                return "X21";
            else if (IsStringContains(lineName, "PH2"))//if (dropDownItemName.Equals("X2-PH2"))
                return "X22";

            return "X1";
        }

        public string GetUTFromConnectedUtility(string connectedUT)
        {
            if (string.IsNullOrEmpty(connectedUT))
                return string.Empty;

            string ut = connectedUT;

            int nStartIndexOf = connectedUT.IndexOf('(');
            int nEndIndexOf = connectedUT.IndexOf(')');

            int cnt = CountCharInString(connectedUT, "(");

            // #1. 단순 (*) 구조 --Connector_#2_13 (PN2)
            if (cnt == 1)
            {
                ut = connectedUT.Substring(nStartIndexOf + 1, nEndIndexOf - nStartIndexOf - 1);
            }
            else if (cnt == 2)
            {
                // #2. 중첩 (()) 구조 --25A (IWW2(VAT))
                if (connectedUT.LastIndexOf("))") > 0)
                {
                    nEndIndexOf = connectedUT.LastIndexOf(')');
                    ut = connectedUT.Substring(nStartIndexOf + 1, nEndIndexOf - nStartIndexOf - 1);
                }
                // #3. 병렬 ()(*) 구조 --Connector name(Gas box)(exhaust) 
                else
                {
                    nStartIndexOf = connectedUT.LastIndexOf('(');
                    nEndIndexOf = connectedUT.LastIndexOf(')');

                    ut = connectedUT.Substring(nStartIndexOf + 1, nEndIndexOf - nStartIndexOf - 1);
                }
            }
            // #4. 복잡 ()()()()(*) --B28_3/4" DHF(1:200)(O3HF) RETURN_PFA(3rd) (Gas box)(exhaust) 
            // #5. 복잡 ()()()((*)) --B28_3/4" DHF(1:200)(O3HF) RETURN_PFA(3rd) (200HF(DHF))
            else if (cnt > 2)
            {
                if (connectedUT.LastIndexOf("))") > 0)
                {
                    nStartIndexOf = connectedUT.LastIndexOf(" (");
                    nEndIndexOf = connectedUT.LastIndexOf(')');

                    ut = connectedUT.Substring(nStartIndexOf + 1, nEndIndexOf - nStartIndexOf);
                }
                else
                {
                    nStartIndexOf = connectedUT.LastIndexOf('(');
                    nEndIndexOf = connectedUT.LastIndexOf(')');

                    ut = connectedUT.Substring(nStartIndexOf + 1, nEndIndexOf - nStartIndexOf);
                }
            }

            //log.WriteLog("GetUTFromConnectedUtility " + connectedUT + " cnt: " + cnt.ToString() + " => " + ut);


            return ut;
        }

        public int GetValidHeaderRow(SheetReadData data)
        {
            int nMaxRow = 100;
            int nMaxCol = 100;

            if (data.obj_used_load_values.GetLength(0) < nMaxRow)
                nMaxRow = data.obj_used_load_values.GetLength(0);
            if (data.obj_used_load_values.GetLength(1) < nMaxCol)
                nMaxCol = data.obj_used_load_values.GetLength(1);

            //유효한 헤더를 찾는 로직 추가
            for (int r = 1; r < nMaxRow; r++)
            {
                for (int c = 1; c < nMaxCol; c++)
                {
                    if (data.obj_used_load_values[r, c] == null) continue;

                    string str = SettingObject2String(data.obj_used_load_values[r, c]);

                    //log.WriteLog($"[{r},{c}] {str}");

                    if (!string.IsNullOrEmpty(str) &&
                        data.str_valid_headers.Contains(str))
                    {
                        //log.WriteLog($"*** Find Header Row {r}:{str}");
                        return r;
                    }                   
                }
            }

            return -1;
        }

        public void FindValidColumnIndexForHookUp(SheetReadData data, int endHeaderReadPoint)
        {
            string[] headers = null;

            if (data.nSheetIndex == 1) //검수이력
            {
                data.nSheetHeaderRow = 3;
                headers = Define.HISTORY_OF_HU_CHECK;
            }
            else if (data.nSheetIndex == 2) //검수결과
            {
                data.nSheetHeaderRow = 2;
                headers = Define.RESULT_REPORT_HEADER;
            }
            else if (data.nSheetIndex == 3)
            {
                data.nSheetHeaderRow = 1;
                headers = Define.CONNECTOR_REPORT_HEADER;
                endHeaderReadPoint = data.obj_used_load_values.GetLength(1);
            }
            else if (data.nSheetIndex == 4)
            {
                data.nSheetHeaderRow = 1;
                headers = Define.INSTANCE_REPORT_HEADER;
            }
            else if (data.nSheetIndex == 5)
            {
                data.nSheetHeaderRow = 1;
                headers = Define.RAW_RESULT_HEADER;
            }

            data.validColumIndex = new ValidColumIndex(headers.Length + 1);
            for (int i = 1; i <= data.obj_used_load_values.GetLength(1); i++)
            {
                string header = SettingObject2String(data.obj_used_load_values[data.nSheetHeaderRow, i]);
                if (!string.IsNullOrEmpty(header))
                {
                    if ((headers.Contains(header) && i <= endHeaderReadPoint) //이슈사항기입 열이 중복이라 뒤쪽은 제외?
                        || (data.nSheetIndex == 2 && IsStringContains(header, "피드백"))) //검수결과
                    {
                        data.validColumIndex.ValidIndexList.Add(i);
                        //log.WriteLog(header + " in " + i.ToString() + " at " + util.DecToAlphabet(i - 1));
                    }
                }
            }
        }

        public void DataGridView_Out2OpenExcelUsingDataTable(DataTable dt)
        {
            Cursor.Current = Cursors.WaitCursor;

            if (dt.Rows.Count == 0)
            {
                PopUp_Warning("출력할 데이터가 없습니다！");
                return;
            }

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

            using (ExcelPackage p = new ExcelPackage())
            {
                var wb = p.Workbook;

                //create worksheet
                var ws = wb.Worksheets.Add("Sheet1");

                //load data into cell A1
                ws.Cells["A1"].LoadFromDataTable(dt, true);
                ws.Cells.AutoFitColumns();
                using (ExcelRange range = ws.Cells[$"A1:{DecToAlphabet(dt.Columns.Count - 1)}{(dt.Rows.Count + 1)}"])
                {
                    range.Style.Font.Bold = true;
                    range.Style.HorizontalAlignment = OfficeOpenXml.Style.ExcelHorizontalAlignment.Center;
                    range.Style.VerticalAlignment = OfficeOpenXml.Style.ExcelVerticalAlignment.Center;
                    range.Style.Border.Top.Style = OfficeOpenXml.Style.ExcelBorderStyle.Thin;
                    range.Style.Border.Right.Style = OfficeOpenXml.Style.ExcelBorderStyle.Thin;
                    range.Style.Border.Left.Style = OfficeOpenXml.Style.ExcelBorderStyle.Thin;
                    range.Style.Border.Bottom.Style = OfficeOpenXml.Style.ExcelBorderStyle.Thin;
                }

                string openFilePath = $"{Application.StartupPath}";
                openFilePath += $"\\excel_download_{DateTime.Now.Hour}_{DateTime.Now.Minute}_{DateTime.Now.Second}.xlsx";

                p.SaveAs(new FileInfo(openFilePath));

                Process.Start(openFilePath);
            }

            Cursor.Current = Cursors.Default;
        }

        public void CastObject2StringForHookUp(SheetReadData data)
        {
            int ReadRow = 1;
            int ReadColumn = 1;
            int nSheetDataStartRow = GetSheetDataStartRow(data);
            int nMaxRow = data.obj_used_load_values.GetLength(0) + 1;
            int nMaxCol = data.obj_used_load_values.GetLength(1) + 1;
            List<int> validColIndexList = data.validColumIndex.ValidIndexList;
            data.str_load_values = new string[nMaxRow, nMaxCol];

            //ProBar.Value = 0;
            //ProBar.Maximum = data.obj_used_load_values.GetLength(0) - nSheetDataStartRow;

            for (int OpenExcelRow = nSheetDataStartRow; OpenExcelRow < nMaxRow; OpenExcelRow++)
            {
                //ProBar.PerformStep();
                //StatusLable.Text = "Read Lines..." + "(" + ProBar.Value.ToString() + "/" + ProBar.Maximum.ToString() + ")";

                if (data.nSheetIndex != 1 && data.nSheetIndex != 4 && data.obj_used_load_values[OpenExcelRow, 2] == null) continue;
                if (data.nSheetIndex == 4 && data.obj_used_load_values[OpenExcelRow, 1] == null) continue;

                for (int OpenExcelcol = validColIndexList.Min(); OpenExcelcol <= validColIndexList.Max(); OpenExcelcol++)
                {
                    if (!data.validColumIndex.IsValidIndex(OpenExcelcol)) continue;

                    data.str_load_values[ReadRow, ReadColumn++] = SettingObject2String(data.obj_used_load_values[OpenExcelRow, OpenExcelcol]);
                }

                ReadRow++;
                ReadColumn = 1;
            }

            data.nValidMaxRow = ReadRow;

            /*
            string strDebug = string.Empty;
            for (int i = 1; i < 10; i++)
            {
                for (int j = 1; j < 5; j++)
                {
                    strDebug += data.str_load_values[i, j] + " ";
                }
                log.WriteLog(strDebug);
                strDebug = "";
            }
            */
        }

        public bool FindValidColumnIndex(SheetReadData data, int nMaxCol = int.MaxValue)
        {
            if (null == data)
            {
                log.WriteLog($"FindValidColumnIndex ERROR! SRD NULL {data}");
                return false;
            }

            if (data.str_valid_headers == null || data.str_valid_headers.Length == 0)
            {
                log.WriteLog($"FindValidColumnIndex ERROR! str_valid_headers error {data.strSheetName}");
                return false;
            }

            if (null == data.obj_used_load_values || 0 >= data.obj_used_load_values.GetLength(0) || 0 >= data.obj_used_load_values.GetLength(1))
            {
                log.WriteLog($"FindValidColumnIndex ERROR! obj_used_load_values error");
                return false;
            }

            //log.WriteLog($"** Valid Input Header Len:{data.str_valid_headers.Length}" +
            //    $" Read Raw Header Len:{data.obj_used_load_values.GetLength(1)}");
            
            data.nSheetHeaderRow = GetValidHeaderRow(data);
            //log.WriteLog($"data.nSheetHeaderRow: {data.nSheetHeaderRow}");
            if (data.nSheetHeaderRow == -1)
            {
                log.WriteLog($"FindValidColumnIndex ERROR! GetValidHeaderRow error {data.nSheetHeaderRow}");
                return false;
            }

            int nColMaxVal = data.obj_used_load_values.GetLength(1);
            if (nColMaxVal > nMaxCol)
                nColMaxVal = nMaxCol;

            data.validColumIndex = new ValidColumIndex(data.str_valid_headers.Length + 1);
            data.str_load_values = new string[data.obj_used_load_values.GetLength(0) + 1, data.obj_used_load_values.GetLength(1) + 1];

            int nWriteCol = 0;
            for (int i = 1; i <= nColMaxVal; i++)
            {
                string header = SettingObject2String(data.obj_used_load_values[data.nSheetHeaderRow, i]);
                if (!string.IsNullOrEmpty(header))
                {
                    if (data.str_valid_headers.Contains(header) /*||
                        data.str_valid_headers.Where(x => header.Contains(x)).Count() > 0*/)
                    {
                        data.validColumIndex.ValidIndexList.Add(i);
                        data.str_load_values[0, nWriteCol] = header;
                        //log.WriteLog($"\t[{nWriteCol}] {header.Trim()} Excel:{i} SRD:{nWriteCol}");
                        nWriteCol++;
                    }
                }
                string header2 = SettingObject2String(data.obj_used_load_values[data.nSheetHeaderRow+1, i]);
                if (!string.IsNullOrEmpty(header2))
                {
                    if (data.str_valid_headers.Contains(header2) /*||
                        data.str_valid_headers.Where(x => header.Contains(x)).Count() > 0*/)
                    {
                        data.validColumIndex.ValidIndexList.Add(i);
                        data.str_load_values[0, nWriteCol] = header2;
                        //log.WriteLog($"\t[{nWriteCol}] {header2.Trim()} Excel:{i} SRD:{nWriteCol}");
                        nWriteCol++;
                    }
                }
            }

            return true;
        }

        public bool SetValidSheetHeaders(SheetReadData srd, string[] strarr)
        {
            if (null == srd)
            {
                log.WriteLog("Set ValidSheetHeaders srd NULL");
                return false;
            }

            if (null == strarr)
            {
                log.WriteLog("Set ValidSheetHeaders header NULL");
                return false;
            }

            srd.str_valid_headers = strarr;

            return true;
        }

        public int GetSheetDataStartRow(SheetReadData data)
        {
            if (-1 != data.nSheetHeaderRow)
                return data.nSheetHeaderRow + 1;

            return -1;
        }

        public bool IsValidValue(string var)
        {
            if (string.IsNullOrEmpty(var) || var.Equals("-"))
                return false;

            return true;
        }

        public bool IsInvalidValue(string var)
        {
            if (string.IsNullOrEmpty(var) || var.Equals("-"))
                return true;

            return false;
        }

        public string GetDateValueByHeaderName(SheetReadData srd, int r, string header_name)
        {
            return GetShortDateStringFromDateString(GetValueByHeaderName(srd, r, header_name));
        }

        public string GetValueByHeaderName(SheetReadData srd, int r, string header_name)
        {
            if (null == srd || null == srd.str_valid_headers || 0 > r)
                return "-";

            //log.WriteLog($"[DEBUG] GetValueByHeaderName r:{r} header name:{header_name}");

            int index = -1;
            for (int i = 0; i < srd.str_valid_headers.Length; i++)
            {
                //if (header_name.Equals(srd.str_valid_headers.ElementAt(i)))
                if (IsStringContains(srd.str_valid_headers[i], header_name))
                {
                    index = i;
                    //log.WriteLog($"[DEBUG] GetValueByHeaderName Find! " +
                    //    $"index:{index} " +
                    //    $"value:{srd.str_load_values[r, index]}");
                    break;
                }
            }

            if (0 > index)
            {
                log.WriteLog($"[DEBUG] GetValueByHeaderName Can't Find Matched r:{r} header name:{header_name}");
                return "-";
            }

            //index 값이 불러온 값을 초과하는 경우
            if (index >= srd.str_load_values.GetLength(1))
            {
                log.WriteLog($"[DEBUG] GetValueByHeaderName Over Index Error! index:{index} > colmax:{srd.str_load_values.GetLength(1)} header name:{header_name}");
                return "-";
            }

            if (string.IsNullOrEmpty(srd.str_load_values[r, index]))
                return "-";

            return srd.str_load_values[r, index];
        }

        public bool CastObject2String(SheetReadData data, 
            WRITE_MODE mode = WRITE_MODE.FOLLOW_VALID_HEADER_COL)
        {
            int ReadRow = 1;
            int ReadColumn = 0;
            int nSheetDataStartRow = GetSheetDataStartRow(data);
            int nMaxRow = data.obj_used_load_values.GetLength(0) + 1;
            int nMaxCol = data.obj_used_load_values.GetLength(1) + 1;

            //log.WriteLog($"CastObject2String> nSheetDataStartRow:{nSheetDataStartRow} MaxR:{nMaxRow} MaxC:{nMaxCol}");

            if (data.validColumIndex == null)
            {
                log.WriteLog($"Name:{data.strSheetName} HeaderRow:{data.nSheetHeaderRow}");
                return false;
            }

            List<int> validColIndexList = data.validColumIndex.ValidIndexList;
            data.nStartReadRow = nSheetDataStartRow;

            if (validColIndexList == null || validColIndexList.Count == 0)
            {
                log.WriteLog($"Name:{data.strSheetName} HeaderRow:{data.nSheetHeaderRow} ValidIndexList:{data.validColumIndex.ValidIndexList.Count}");
                return false;
            }

            for (int OpenExcelRow = nSheetDataStartRow; OpenExcelRow < nMaxRow; OpenExcelRow++)
            {
                for (int OpenExcelcol = validColIndexList.Min(); OpenExcelcol <= validColIndexList.Max(); OpenExcelcol++)
                {
                    if (!data.validColumIndex.IsValidIndex(OpenExcelcol)) continue;

                    string value = "";
                    if (data.obj_used_load_values[OpenExcelRow, OpenExcelcol] != null)
                        value = SettingObject2String(data.obj_used_load_values[OpenExcelRow, OpenExcelcol]);

                    if (WRITE_MODE.FOLLOW_ORG_COL == mode) //적재할 때 원본 엑셀의 col을 유지한다 (OBJ 표준화 EDM 읽을 때 사용)
                        data.str_load_values[OpenExcelRow, OpenExcelcol] = value;
                    else //다른 경우에는 valid 헤더 열에 맞춰서 col 조정
                        data.str_load_values[ReadRow, ReadColumn++] = value;
                }

                ReadRow++;
                ReadColumn = 0;
            }            

            data.nValidMaxRow = ReadRow;

            return true;
        }

        public void SetListData(SheetReadData srd, List<object> list)
        {
            for (int r = 1; r < srd.nValidMaxRow; r++)
            {
                //list.add();
            }
        }

        public void ListView_Sort(ListView listView, int nCol)
        {
            if (nCol == lvwColumnSorter.SortColumn)
            {
                if (SortOrder.Ascending == lvwColumnSorter.Order)
                    lvwColumnSorter.Order = SortOrder.Descending;
                else
                    lvwColumnSorter.Order = SortOrder.Ascending;
            }
            else
            {
                lvwColumnSorter.SortColumn = nCol;
                lvwColumnSorter.Order = SortOrder.Ascending;
            }

            listView.Sort();
        }

        public void ConvertReadData2List(List<object> list, List<SheetReadData> srdlist)
        {
            //sheet단위 데이터 처리 필요
            foreach (SheetReadData data in srdlist)
            {
                //-01
                //필요한 headers만 세팅
                //SetValidSheetHeaders(data);

                //--02
                //유효한 칼럼 index 찾기 => 시간절약
                FindValidColumnIndex(data);

                //--03
                //읽은 object 데이터를 string으로 변환
                CastObject2String(data);

                //--04
                //string 값을 list로 변환
                SetListData(data, list);
            }
        }
        
    }

    // 매핑 설정을 위한 클래스
    public class MappingConfig<TSource, TDestination>
    {
        private readonly List<Action<TSource, TDestination>> _mappings = new List<Action<TSource, TDestination>>();

        public MappingConfig<TSource, TDestination> Map<TSourceProp, TDestProp>(
            Expression<Func<TSource, TSourceProp>> sourceProperty,
            Expression<Func<TDestination, TDestProp>> destProperty,
            Func<TSourceProp, TDestProp> converter = null)
        {
            var sourceFunc = sourceProperty.Compile();
            var destSetter = CreateSetter(destProperty);

            if (converter != null)
            {
                _mappings.Add((src, dest) => destSetter(dest, converter(sourceFunc(src))));
            }
            else
            {
                // 타입이 호환 가능한 경우에만 직접 변환 시도
                if (typeof(TDestProp).IsAssignableFrom(typeof(TSourceProp)) ||
                    (typeof(TSourceProp) == typeof(TDestProp)))
                {
                    _mappings.Add((src, dest) => destSetter(dest, (TDestProp)(object)sourceFunc(src)));
                }
                else
                {
                    // 호환되지 않는 타입의 경우 Convert.ChangeType 사용
                    _mappings.Add((src, dest) =>
                    {
                        var sourceValue = sourceFunc(src);
                        if (sourceValue == null)
                        {
                            destSetter(dest, default(TDestProp));
                        }
                        else
                        {
                            try
                            {
                                var convertedValue = (TDestProp)Convert.ChangeType(sourceValue, typeof(TDestProp));
                                destSetter(dest, convertedValue);
                            }
                            catch (Exception ex)
                            {
                                throw new InvalidOperationException(
                                    $"Cannot convert '{sourceValue}' of type {typeof(TSourceProp).Name} to {typeof(TDestProp).Name}: {ex.Message}");
                            }
                        }
                    });
                }
            }

            return this;
        }

        public MappingConfig<TSource, TDestination> MapConstant<TDestProp>(
            Expression<Func<TDestination, TDestProp>> destProperty,
            TDestProp constantValue)
        {
            var destSetter = CreateSetter(destProperty);
            _mappings.Add((src, dest) => destSetter(dest, constantValue));
            return this;
        }

        public MappingConfig<TSource, TDestination> MapCustom(
            Action<TSource, TDestination> customMapping)
        {
            _mappings.Add(customMapping);
            return this;
        }

        internal void ApplyMappings(TSource source, TDestination destination)
        {
            foreach (var mapping in _mappings)
            {
                mapping(source, destination);
            }
        }

        private static Action<TDestination, TDestProp> CreateSetter<TDestProp>(
            Expression<Func<TDestination, TDestProp>> propertyExpression)
        {
            var parameter = Expression.Parameter(typeof(TDestination));
            var valueParameter = Expression.Parameter(typeof(TDestProp));
            var property = ((MemberExpression)propertyExpression.Body).Member;
            var assign = Expression.Assign(
                Expression.MakeMemberAccess(parameter, property),
                valueParameter);

            return Expression.Lambda<Action<TDestination, TDestProp>>(
                assign, parameter, valueParameter).Compile();
        }
    }

    // 메인 매핑 유틸리티 클래스
    public static class ListMapper
    {
        private static readonly Dictionary<(Type, Type), object> _configCache = new Dictionary<(Type, Type), object>();

        // 1. 기본 매핑 메서드 (설정 기반)
        public static List<TDestination> Map<TSource, TDestination>(
            this List<TSource> sourceList,
            MappingConfig<TSource, TDestination> config)
            where TDestination : new()
        {
            return sourceList.Select(source =>
            {
                var destination = new TDestination();
                config.ApplyMappings(source, destination);
                return destination;
            }).ToList();
        }

        // 2. 간단한 Func 기반 매핑
        public static List<TDestination> Map<TSource, TDestination>(
            this List<TSource> sourceList,
            Func<TSource, TDestination> mapper)
        {
            return sourceList.Select(mapper).ToList();
        }

        // 3. 캐시된 설정을 사용한 매핑
        public static List<TDestination> MapCached<TSource, TDestination>(
            this List<TSource> sourceList)
            where TDestination : new()
        {
            var key = (typeof(TSource), typeof(TDestination));
            if (_configCache.TryGetValue(key, out var cachedConfig))
            {
                return sourceList.Map((MappingConfig<TSource, TDestination>)cachedConfig);
            }
            throw new InvalidOperationException($"No cached mapping configuration found for {typeof(TSource).Name} -> {typeof(TDestination).Name}");
        }

        // 4. 설정을 캐시에 등록
        public static void RegisterMapping<TSource, TDestination>(
            MappingConfig<TSource, TDestination> config)
        {
            var key = (typeof(TSource), typeof(TDestination));
            _configCache[key] = config;
        }

        // 안전한 변환을 위한 확장 메서드들
        public static MappingConfig<TSource, TDestination> MapSafe<TSource, TDestination, TSourceProp, TDestProp>(
            this MappingConfig<TSource, TDestination> config,
            Expression<Func<TSource, TSourceProp>> sourceProperty,
            Expression<Func<TDestination, TDestProp>> destProperty,
            TDestProp defaultValue = default(TDestProp))
        {
            return config.Map(sourceProperty, destProperty, sourceValue =>
            {
                if (sourceValue == null) return defaultValue;

                try
                {
                    return (TDestProp)Convert.ChangeType(sourceValue, typeof(TDestProp));
                }
                catch
                {
                    return defaultValue;
                }
            });
        }

        // string to long 전용 확장 메서드
        public static MappingConfig<TSource, TDestination> MapStringToLong<TSource, TDestination>(
            this MappingConfig<TSource, TDestination> config,
            Expression<Func<TSource, string>> sourceProperty,
            Expression<Func<TDestination, long>> destProperty,
            long defaultValue = 0L)
        {
            return config.Map(sourceProperty, destProperty, str =>
            {
                if (string.IsNullOrWhiteSpace(str)) return defaultValue;
                return long.TryParse(str, out long result) ? result : defaultValue;
            });
        }

        // nullable long 버전
        public static MappingConfig<TSource, TDestination> MapStringToNullableLong<TSource, TDestination>(
            this MappingConfig<TSource, TDestination> config,
            Expression<Func<TSource, string>> sourceProperty,
            Expression<Func<TDestination, long?>> destProperty)
        {
            return config.Map(sourceProperty, destProperty, str =>
            {
                if (string.IsNullOrWhiteSpace(str)) return null;
                return long.TryParse(str, out long result) ? result : (long?)null;
            });
        }
        public static List<TDestination> MapParallel<TSource, TDestination>(
            this List<TSource> sourceList,
            MappingConfig<TSource, TDestination> config,
            int threshold = 1000)
            where TDestination : new()
        {
            if (sourceList.Count < threshold)
            {
                return sourceList.Map(config);
            }

            return sourceList.AsParallel().Select(source =>
            {
                var destination = new TDestination();
                config.ApplyMappings(source, destination);
                return destination;
            }).ToList();
        }
    }

    public class JLicenceUser
    {
        public string MACAddress;
        public string UserName;
        public string AuthorizedGroup;
        public string AccessApps;

        public JLicenceUser()
        { }

        public JLicenceUser(string mACAddress, string userName, string authorizedGroup, string accessApps)
        {
            MACAddress = mACAddress;
            UserName = userName;
            AuthorizedGroup = authorizedGroup;
            AccessApps = accessApps;
        }
    }

    public class ValidColumIndex
    {
        public List<int> ValidIndexList;
        public int nEssentialCol;
        public ValidColumIndex(int nSize)
        {
            this.ValidIndexList = new List<int>(nSize);
            this.nEssentialCol = 0;
        }
        public int GetEssentialCol()
        {
            return this.nEssentialCol;
        }

        public bool IsValidIndex(int index)
        {
            return this.ValidIndexList.Contains(index);
        }
    }

    public class SheetReadData
    {
        public string strSheetName;
        public int nSheetIndex;
        public int nSheetHeaderRow;
        public int nSheetUsedRangeStartRow;
        public int nStartReadRow;
        public string strValidity;
        public object[,] obj_used_load_values;
        public string[,] str_load_values;
        public ValidColumIndex validColumIndex;
        public int nValidMaxRow;
        public string[] str_valid_headers;

        public SheetReadData()
        {
            ;
        }

        public SheetReadData(int nStartReadRow, int nSheetHeaderRow)
        {
            this.nStartReadRow = nStartReadRow;
            this.nSheetHeaderRow = nSheetHeaderRow;
        }
    }

    public class ValidSheetCheck
    {
        public int nSheetIndex;
        public int nRow;
        public int nCol;
        public string strValidValue;

        public ValidSheetCheck(int i, int r, int c, string s)
        {
            this.nSheetIndex = i;
            this.nRow = r;
            this.nCol = c;
            this.strValidValue = s;
        }
    }

    public class ListViewColumnSorter : IComparer
    {
        private int ColumnToSort;

        private SortOrder OrderOfSort;

        private CaseInsensitiveComparer ObjectCompare;

        public ListViewColumnSorter()
        {
            ColumnToSort = 0;

            OrderOfSort = SortOrder.None;

            ObjectCompare = new CaseInsensitiveComparer();
        }

        public int Compare(object x, object y)
        {
            int compareResult;
            ListViewItem listviewX, listviewY;

            listviewX = (ListViewItem)x;
            listviewY = (ListViewItem)y;

            compareResult = ObjectCompare.Compare(listviewX.SubItems[ColumnToSort].Text,
                listviewY.SubItems[ColumnToSort].Text);

            if (SortOrder.Ascending == OrderOfSort)
                return compareResult;
            else if (SortOrder.Descending == OrderOfSort)
                return (-compareResult);
            else
                return 0;
        }

        public int SortColumn
        {
            set { ColumnToSort = value; }
            get { return ColumnToSort; }
        }

        public SortOrder Order
        {
            set { OrderOfSort = value; }
            get { return OrderOfSort; }
        }

    }
    public class ExcelFileInfo
    {
        public string strFileFullPath;
        public string strFilePathWithoutfilename;
        public string strfilename;
        public List<ValidSheetCheck> vsclist;
        public List<SheetReadData> srdlist;

        public ExcelFileInfo()
        {
            this.vsclist = new List<ValidSheetCheck>();
            this.srdlist = new List<SheetReadData>();
        }
    }

    public class CompareData
    {
        public string key;
        public List<string> data;

        public CompareData()
        {
            this.data = new List<string>();
        }
    }
    public enum WRITE_MODE
    {
        FOLLOW_VALID_HEADER_COL = 0,
        FOLLOW_ORG_COL = 1
    }

    public enum HEADER_FIND
    {
        SIMILAR = 0,
        EXACTLY,
    }

    public class CheckFileData
    {
        public string pjt;//line

        public string filename;
        public string filekey;
        public List<InstanceRawData> cmpInstanceSet;
        public List<ConnectorRawData> cmpConnectorSet;
        public List<InstanceRawData> s5dInstanceSet;
        public List<ConnectorRawData> s5dConnectorSet;

        public List<InstanceRawData> InstanceNGList;
        public List<ConnectorRawData> ConnectorNGList;

        public double changedPer = 0;
        public int totalCount = 0;

        public int totalCmpChanged = 0;
        public int totalS5dMisMatched = 0;

        public int cmpInsAdd = 0;
        public int cmpInsDel = 0;
        public int cmpInsMod = 0;
        public int s5dInsAddMisMatched = 0;
        public int s5dInsDelMisMatched = 0;
        public int s5dInsModMisMatched = 0;

        public int cmpConAdd = 0;
        public int cmpConDel = 0;
        public int cmpConMod = 0;
        public int s5dConAddMisMatched = 0;
        public int s5dConDelMisMatched = 0;
        public int s5dConModMisMatched = 0;

        public string result = "-";

        public bool fCheckEndFlag = false;

        public Util util = new Util();

        public CheckFileData(string filename)
        {
            this.filename = filename;
            filekey = util.GetBIMFileKey(filename);
            pjt = GetProjectCode(filename);
            cmpInstanceSet = new List<InstanceRawData>();
            s5dInstanceSet = new List<InstanceRawData>();
            s5dConnectorSet = new List<ConnectorRawData>();
            cmpConnectorSet = new List<ConnectorRawData>();
            InstanceNGList = new List<InstanceRawData>();
            ConnectorNGList = new List<ConnectorRawData>();
        }

        public string GetProjectCode(string filename)
        {
            if (filename.IndexOf("TEN_", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                return Define.PJT_A1;
            }
            else if (filename.IndexOf("M-PJT", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                return Define.PJT_X1;
            }
            else
            {
                if (filename.IndexOf("X2-1", StringComparison.OrdinalIgnoreCase) >= 0)
                    return Define.PJT_X2_PH1;
                else if (filename.IndexOf("X2-2", StringComparison.OrdinalIgnoreCase) >= 0)
                    return Define.PJT_X2_PH2;
            }

            return string.Empty;
        }  


        /*
        public string GetBIMFileKey(string filename, bool fBIMGroup = false)
        {
            if (filename.IndexOf("TEN_", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                this.pjt = Define.PJT_A1;

                // A1의 경우            
                int FileKeyStartPos = filename.IndexOf(@"TEN_", StringComparison.OrdinalIgnoreCase);
                return filename.Substring(FileKeyStartPos, 19);

            }
            else if (filename.IndexOf("M-PJT", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                this.pjt = Define.PJT_X1;

                int length = filename.Length;
                int FileKeyStartPos = filename.IndexOf(@"M-PJT", StringComparison.OrdinalIgnoreCase) + 6; //M-PJT_ 이후
                int FileKeyEndPos = length - 5;//.xlsx

                if (fBIMGroup)
                {
                    if (filename.IndexOf("_Central", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        FileKeyEndPos = filename.IndexOf(@"_Central", StringComparison.OrdinalIgnoreCase);
                    }
                    else if (filename.IndexOf("_22", StringComparison.OrdinalIgnoreCase) >= 0)
                    {//BIM 변환 후 그룹명 끝에 변환 날짜를 붙이는 태울..
                        FileKeyEndPos = filename.IndexOf(@"_22", StringComparison.OrdinalIgnoreCase);
                    }
                    else if (filename.IndexOf("_21", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        FileKeyEndPos = filename.IndexOf(@"_21", StringComparison.OrdinalIgnoreCase);
                    }
                    else if (filename.IndexOf("_20", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        FileKeyEndPos = filename.IndexOf(@"_20", StringComparison.OrdinalIgnoreCase);
                    }
                    else if (filename.IndexOf("_19", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        FileKeyEndPos = filename.IndexOf(@"_19", StringComparison.OrdinalIgnoreCase);
                    }
                    else if (filename.IndexOf("Central", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        FileKeyEndPos = filename.IndexOf(@"Central", StringComparison.OrdinalIgnoreCase);
                    }
                    else if (filename.IndexOf("Instance", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        FileKeyEndPos = filename.IndexOf(@"Instance", StringComparison.OrdinalIgnoreCase);
                    }
                }
                else
                {
                    if (filename.IndexOf("Central", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        FileKeyEndPos = filename.IndexOf(@"Central", StringComparison.OrdinalIgnoreCase);
                    }
                    else if (filename.IndexOf("_JSearch", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        FileKeyEndPos = filename.IndexOf(@"_JSearch", StringComparison.OrdinalIgnoreCase);
                    }
                    else if (filename.IndexOf("_CompareResult", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        FileKeyEndPos = filename.IndexOf(@"_CompareResult", StringComparison.OrdinalIgnoreCase);
                    }
                }

                //CAPA 있는 경우
                if (filename.IndexOf("_CAPA", StringComparison.OrdinalIgnoreCase) >= 0)
                    FileKeyEndPos = filename.IndexOf(@"_CAPA") + 3;

                return filename.Substring(FileKeyStartPos, FileKeyEndPos - FileKeyStartPos);
            }
            else if (filename.IndexOf("X2", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                int FileKeyEndPos = filename.Length - 5;//.xlsx   
                int FileKeyStartPos = filename.IndexOf(@"X2", StringComparison.OrdinalIgnoreCase);

                if (filename.IndexOf("_Central", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    FileKeyEndPos = filename.IndexOf("_Central", StringComparison.OrdinalIgnoreCase);
                }
                else if (filename.IndexOf("_CompareResult", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    FileKeyEndPos = filename.IndexOf("_CompareResult", StringComparison.OrdinalIgnoreCase);
                }
                else if (filename.IndexOf("_JSearch", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    FileKeyEndPos = filename.IndexOf("_JSearch", StringComparison.OrdinalIgnoreCase);
                }

                if (filename.IndexOf("X2-1", StringComparison.OrdinalIgnoreCase) >= 0)
                    this.pjt = Define.PJT_X2_PH1;
                else
                    this.pjt = Define.PJT_X2_PH2;

                return filename.Substring(FileKeyStartPos, FileKeyEndPos - FileKeyStartPos);
            }
            else if (filename.IndexOf("P1", StringComparison.OrdinalIgnoreCase) >= 0 ||
                filename.IndexOf("P2", StringComparison.OrdinalIgnoreCase) >= 0 ||
                filename.IndexOf("P3", StringComparison.OrdinalIgnoreCase) >= 0 ||
                filename.IndexOf("V2", StringComparison.OrdinalIgnoreCase) >= 0 ||
                filename.IndexOf("E", StringComparison.OrdinalIgnoreCase) >= 0 ||
                filename.IndexOf("S3V", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                // 평택 site의 경우           
                int FileKeyStartPos = 0;
                return filename.Substring(FileKeyStartPos, 20);
            }

            return null;
        }
        */
    }
}
