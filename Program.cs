using System;
using System.IO;
using System.Threading;
using System.Windows.Forms;

namespace MaterialSkinTemplate
{
    internal static class Program
    {
        [STAThread]
        static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
            Application.ThreadException += OnThreadException;
            AppDomain.CurrentDomain.UnhandledException += OnUnhandledException;

            try
            {
                MainForm form = new MainForm();
                if (!form.IsStartupReady)
                {
                    // 라이선스 실패·초기화 실패 시 빈 폼이 뜨지 않도록 종료
                    return;
                }

                Application.Run(form);
            }
            catch (Exception ex)
            {
                WriteStartupCrash(ex);
                MessageBox.Show(
                    "기동 중 오류가 발생했습니다.\n\n" + ex.Message + "\n\n자세한 내용: Log\\startup_error.log",
                    "JBAM",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        private static void OnThreadException(object sender, ThreadExceptionEventArgs e)
        {
            WriteStartupCrash(e.Exception);
            MessageBox.Show(e.Exception.ToString(), "JBAM UI Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }

        private static void OnUnhandledException(object sender, UnhandledExceptionEventArgs e)
        {
            WriteStartupCrash(e.ExceptionObject as Exception);
        }

        private static void WriteStartupCrash(Exception ex)
        {
            try
            {
                string dir = Path.Combine(Application.StartupPath, "Log");
                Directory.CreateDirectory(dir);
                string path = Path.Combine(dir, "startup_error.log");
                File.AppendAllText(
                    path,
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "\r\n" + (ex == null ? "(null)" : ex.ToString()) + "\r\n\r\n");
            }
            catch
            {
            }
        }
    }
}
