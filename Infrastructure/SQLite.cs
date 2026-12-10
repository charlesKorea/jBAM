using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.Data;
using System.Windows.Forms;

namespace MaterialSkinTemplate
{
    public class SQLite
    {
        LogClass log = new LogClass($"{Application.StartupPath}\\DBLog\\");

#if SVDI
        public const string FILEPATH_FOR_MODELING = "X:\\SDS\\555. Common\\Modeling\\";
        public static string DBpath = $@"{FILEPATH_FOR_MODELING}" + $@"{Define.DB_NAME_RESULT_CHECK}";
#else
        public static string DBpath = Application.StartupPath + $@"\{Define.DB_NAME_RESULT_CHECK}";
#endif

        public string dataSource = $@"PRAGMA cache_size = 10000 synchronous = OFF; PRAGMA journal_mode = WAL; Data Source={DBpath}";
        SQLiteDataAdapter adpt;

        private SQLiteConnection conn = null;

        public SQLite()
        {
            LogSet set = new LogSet();
#if SVDI
            set.fWriteOn = false;
#else
            set.fWriteOn = true;
#endif
            set.fWriteTemp = true;
            set.LogPath = Application.StartupPath + "\\Log\\";
            log = new LogClass(set);

            this.dataSource = $@"PRAGMA cache_size = 10000  synchronous = OFF; PRAGMA journal_mode = WAL; Data Source={DBpath}";

            //log.WriteLog($"Set DB Path {DBPath}");
        }

        public SQLite(string DBPath)
        {
            this.dataSource = $@"PRAGMA cache_size = 10000  synchronous = OFF; PRAGMA journal_mode = WAL; Data Source={DBPath}";

            log.WriteLog($"Set DB Path {DBPath}");
        }

        public void CreateDBFile()
        {
            SQLiteConnection.CreateFile(DBpath);
        }

        public void Connect()
        {
            conn = new SQLiteConnection(dataSource);
            conn.Open();
        }

        public int CreateTable(string cmd)
        {
            SQLiteCommand command = new SQLiteCommand(cmd, conn);
            return command.ExecuteNonQuery();

            //sql = "create index idx01 on members(name)";
            //command = new SQLiteCommand(sql, conn);
            //result = command.ExecuteNonQuery();
        }

        public DataSet SelectAll(string table)
        {
            try
            {
                DataSet ds = new DataSet();

                string sql = $"SELECT * FROM {table}";
                adpt = new SQLiteDataAdapter(sql, dataSource);
                adpt.Fill(ds, table);

                if (ds.Tables.Count > 0) return ds;
                else return null;
            }
            catch (Exception e)
            {
                MessageBox.Show(e.ToString());
                throw;
            }
        }

        public DataSet SelectDetail(string table, string condition, string where = "")
        {
            try
            {
                DataSet ds = new DataSet();

                string sql = $"SELECT {condition} FROM {table} {where}";
                adpt = new SQLiteDataAdapter(sql, dataSource);
                adpt.Fill(ds, table);

                if (ds.Tables.Count > 0) return ds;
                else return null;
            }
            catch (Exception e)
            {
                MessageBox.Show(e.ToString());
                throw;
            }
        }

        public DataSet SelectWithFullCommandText(string commandText)
        {
            try
            {
                DataSet ds = new DataSet();

                string sql = commandText;
                adpt = new SQLiteDataAdapter(sql, dataSource);
                adpt.Fill(ds);

                if (ds.Tables.Count > 0) return ds;
                else return null;
            }
            catch (Exception e)
            {
                MessageBox.Show(commandText, e.ToString());
                log.WriteLog($"SelectWithFullCommandText \n {commandText}");
                throw;
            }
        }

        public int SelectSingleOut(string table, string condition, string where = "")
        {
            try
            {
                DataSet ds = new DataSet();

                string sql = $"SELECT {condition} FROM {table} {where}";
                adpt = new SQLiteDataAdapter(sql, dataSource);
                adpt.Fill(ds, table);

                if (ds.Tables.Count > 0)
                {
                    DataTable dt = ds.Tables[0];

                    foreach (DataRow dr in dt.Rows)
                    {
                        return Convert.ToInt32(dr[0]);//dr[0] as int;
                    }
                }
                else
                    return -1;
            }
            catch (Exception e)
            {
                MessageBox.Show(e.ToString());
                throw;
            }

            return -1;
        }

        public int SelectSingleOut2(string commandText)
        {
            try
            {
                DataSet ds = new DataSet();

                string sql = commandText;
                adpt = new SQLiteDataAdapter(sql, dataSource);
                adpt.Fill(ds);

                //log.WriteLog(commandText);

                if (ds.Tables.Count > 0)
                {
                    DataTable dt = ds.Tables[0];

                    foreach (DataRow dr in dt.Rows)
                    {
                        return Convert.ToInt32(dr[0]);//dr[0] as int;
                    }
                }
                else
                    return -1;
            }
            catch (Exception e)
            {
                MessageBox.Show(e.ToString());
                log.WriteLog($"SelectSingleOut2 \n {commandText}");
                throw;
            }

            return -1;
        }

        public int CustomSingleOutputCMD(string strCmd)
        {
            try
            {
                using (SQLiteConnection conn = new SQLiteConnection(dataSource))
                {
                    conn.Open();
                    //string sql = $"INSERT OR REPLACE INTO {table} VALUES ({value})";
                    SQLiteCommand cmd = new SQLiteCommand(strCmd, conn);
                    return cmd.ExecuteNonQuery();
                }
            }
            catch (Exception e)
            {
                MessageBox.Show(e.ToString());
                throw;
            }
        }

        public bool DeleteRawDataWithEQPIDList(string table, List<string> IDList)
        {
            using (SQLiteConnection conn = new SQLiteConnection(dataSource))
            {
                conn.Open();

                string sql = null;

                using (var transaction = conn.BeginTransaction())
                {
                    try
                    {
                        foreach (var value in IDList)
                        {
                            sql = $"DELETE from {table} WHERE sTag = '{value}'";
                            log.WriteLog(sql);
                            using (var cd = new SQLiteCommand(sql, conn, transaction))
                            {
                                cd.ExecuteNonQuery();
                            }
                        }

                        transaction.Commit();

                        return true;
                    }
                    catch (Exception e)
                    {
                        MessageBox.Show(e.ToString());

                        log.WriteLog(e.Message);

                        log.WriteLog($"DeleteList {sql} \n Error");

                        transaction.Rollback();

                        throw;
                    }
                }
            }
        }

        public bool DeleteList(string table, List<string> ValueList)
        {
            using (SQLiteConnection conn = new SQLiteConnection(dataSource))
            {
                conn.Open();

                string sql = null;

                using (var transaction = conn.BeginTransaction())
                {
                    try
                    {
                        foreach (var value in ValueList)
                        {
                            sql = $"DELETE from {table} WHERE {value}";
                            log.WriteLog(sql);
                            using (var cd = new SQLiteCommand(sql, conn, transaction))
                            {
                                cd.ExecuteNonQuery();
                            }
                        }

                        transaction.Commit();

                        return true;
                    }
                    catch (Exception e)
                    {
                        MessageBox.Show(e.ToString());

                        log.WriteLog(e.Message);

                        log.WriteLog($"DeleteList {sql} \n Error");

                        transaction.Rollback();

                        throw;
                    }
                }
            }
        }

        public bool InsertList(string table, List<string> ValueList)
        {
            using (SQLiteConnection conn = new SQLiteConnection(dataSource))
            {
                conn.Open();

                string sql = null;

                using (var transaction = conn.BeginTransaction())
                {
                    try
                    {
                        foreach (var value in ValueList)
                        {
                            sql = $"INSERT OR REPLACE INTO {table} VALUES ({value})";
                            //log.WriteLog(sql);
                            using (var cd = new SQLiteCommand(sql, conn, transaction))
                            {
                                cd.ExecuteNonQuery();
                            }
                        }

                        transaction.Commit();

                        return true;
                    }
                    catch (Exception e)
                    {
                        MessageBox.Show(e.ToString());

                        log.WriteLog(e.Message);

                        //log.WriteLog($"InsertList {sql} \n Error");

                        transaction.Rollback();

                        throw;
                    }
                }
            }
        }

        public bool Insert(string table, string value)
        {
            try
            {
                using (SQLiteConnection conn = new SQLiteConnection(dataSource))
                {
                    conn.Open();

                    using (var transaction = conn.BeginTransaction())
                    {
                        string sql = $"INSERT OR REPLACE INTO {table} VALUES ({value})";
                        SQLiteCommand cmd = new SQLiteCommand(sql, conn, transaction);
                        int ret = cmd.ExecuteNonQuery();

                        if (ret != 1) { return false; }

                        transaction.Commit();
                    }
                }
            }
            catch (Exception e)
            {
                MessageBox.Show(e.ToString());
                log.WriteLog($"SelectSingleOut2 \n $\"INSERT OR REPLACE INTO {table} VALUES ({value})\";");
                return false;

                throw;
            }

            return true;
        }

        public void Update(string table, string setvalue, string wherevalue = "")
        {
            try
            {
                using (SQLiteConnection conn = new SQLiteConnection(dataSource))
                {
                    conn.Open();
                    string sql;
                    if (!string.IsNullOrEmpty(wherevalue))
                    {
                        sql = $"UPDATE {table} SET {setvalue} WHERE {wherevalue}";
                    }
                    else
                    {
                        sql = $"UPDATE {table} SET {setvalue}";
                    }

                    SQLiteCommand cmd = new SQLiteCommand(sql, conn);
                    cmd.ExecuteNonQuery();
                }
            }
            catch (Exception e)
            {
                MessageBox.Show(e.ToString());
                throw;
            }
        }

        public void DeleteAll(string table)
        {
            try
            {
                using (SQLiteConnection conn = new SQLiteConnection(dataSource))
                {
                    conn.Open();
                    string sql = $"DELETE FROM {table}";
                    SQLiteCommand cmd = new SQLiteCommand(sql, conn);
                    cmd.ExecuteNonQuery();
                }
            }
            catch (Exception e)
            {
                MessageBox.Show(e.ToString());
                throw;
            }
        }

        public void DeleteDetail(string table, string wherecol, string wherevalue)
        {
            try
            {
                using (SQLiteConnection conn = new SQLiteConnection(dataSource))
                {
                    conn.Open();
                    string sql = $"DELETE FROM {table} WHERE {wherecol}='{wherevalue}'";
                    SQLiteCommand cmd = new SQLiteCommand(sql, conn);
                    cmd.ExecuteNonQuery();
                }
            }
            catch (Exception e)
            {
                MessageBox.Show(e.ToString());
                throw;
            }
        }
    }
}
