using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using Serilog;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data.SqlClient;
using System.Data.SQLite;
using System.IO;
using System.Runtime.Remoting.Messaging;
using System.Text.Json;
using System.Windows;
using System.Windows.Markup;
using static RED.ViewModel.AlertViewModel;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;

namespace RED.DataAccess
{
    public class DatabaseHelper
    {
        private readonly string connectionString, DbFileLocation;
        private readonly int DefaultDBTimeout = 0;

        public DatabaseHelper(string ControlCenter)
        {
            DbFileLocation = ConfigurationManager.AppSettings["DbFileLocation"];
            DefaultDBTimeout = Convert.ToInt32(ConfigurationManager.AppSettings["DefaultDBTimeout"]);

            if (DbFileLocation.Contains("\\") && !DbFileLocation.EndsWith("\\"))
            {
                DbFileLocation += "\\";
            }


            if (DbFileLocation.Contains("/") && !DbFileLocation.EndsWith("/"))
            {
                DbFileLocation += "/";
            }

            string DbFileName = "RED.db";
            if (DbFileLocation != "") DbFileName = DbFileLocation + DbFileName;

            if (!File.Exists(DbFileName))
            {
                throw new FileNotFoundException($"Database not found. Please restart the application once the database is available at the configured location: {DbFileName}.");
            }

            connectionString = $"Data Source={DbFileName};Version=3;FailIfMissing=True;Default Timeout={DefaultDBTimeout}";
        }

        public static void CreateDatabase(string ControlCenter)
        {
            string DbFileLocation = ConfigurationManager.AppSettings["DbFileLocation"];

            if (DbFileLocation.Contains("\\") && !DbFileLocation.EndsWith("\\"))
            {
                DbFileLocation += "\\";
            }


            if (DbFileLocation.Contains("/") && !DbFileLocation.EndsWith("/"))
            {
                DbFileLocation += "/";
            }

            string DbFileName = "";
            string[] ControlCenterArray = ControlCenter.Split(':');
            if (ControlCenterArray.Length > 1) DbFileName = ControlCenterArray[1].Trim() + ".db";
            else DbFileName = ControlCenter + ".db";

            if (DbFileLocation != "") DbFileName = DbFileLocation + DbFileName;

            if (!File.Exists(DbFileName))
                SQLiteConnection.CreateFile(DbFileName);

        }

        public void CreateTable(string TableName, string Columns,string ReOpened)
        {
            try
            {
                using (var connection = new SQLiteConnection(connectionString))
                {
                    connection.Open();
                    string sql = "CREATE TABLE IF NOT EXISTS " + TableName + " (" + Columns + ")";
                    using (var command = new SQLiteCommand(sql, connection))
                    {
                        command.ExecuteNonQuery();
                    }
                    //if (ReOpened.ToUpper() == "NO")
                    //{
                    //    sql = "PRAGMA journal_mode=WAL;";
                    //    using (var command = new SQLiteCommand(sql, connection))
                    //    {
                    //        command.ExecuteNonQuery();
                    //    }
                    //}
                }
            }
            catch (Exception ex)
            {
                Log.Error("Error: {0}", ex.ToString());
            }
        }

        public void InsertData(string TableName, string Columns, AlertMainDetails objAlertDet, string ControlCenter)
        {
            try
            {
                string Compare_table_json = JsonConvert.SerializeObject(objAlertDet.compare_table, Formatting.Indented);
                using (var connection = new SQLiteConnection(connectionString))
                {
                    connection.Open();
                    string insertQuery = "INSERT INTO " + TableName + " (" + Columns + ") VALUES (@Operator,@conversation1,@conversation2,@created_at,@processed_at" +
                        ",@compare_table,@status,@supervisor,@wav1,@wav2,@form,@control_center,@comparison_type,@filename)";
                    using (var cmd = new SQLiteCommand(insertQuery, connection))
                    {
                        cmd.Parameters.AddWithValue("@Operator", objAlertDet.Operator);
                        cmd.Parameters.AddWithValue("@conversation1", objAlertDet.conversation1);
                        cmd.Parameters.AddWithValue("@conversation2", objAlertDet.conversation2);
                        cmd.Parameters.AddWithValue("@created_at", objAlertDet.created_at.ToString("dd-MM-yyyy HH:mm:ss"));
                        cmd.Parameters.AddWithValue("@processed_at", objAlertDet.processed_at);
                        cmd.Parameters.AddWithValue("@compare_table", Compare_table_json);
                        cmd.Parameters.AddWithValue("@status", objAlertDet.status);
                        cmd.Parameters.AddWithValue("@supervisor", objAlertDet.supervisor);
                        cmd.Parameters.AddWithValue("@wav1", objAlertDet.wav1);
                        cmd.Parameters.AddWithValue("@wav2", objAlertDet.wav2);
                        cmd.Parameters.AddWithValue("@form", objAlertDet.form);
                        cmd.Parameters.AddWithValue("@control_center", ControlCenter);
                        cmd.Parameters.AddWithValue("@comparison_type", "MISMATCH");
                        cmd.Parameters.AddWithValue("@filename", objAlertDet.filename);
                        cmd.ExecuteNonQuery();
                    }
                }
            }
            catch (Exception ex)
            {
                Log.Error("Error: {0}", ex.ToString());
            }
        }

        public void InsertConfigData(string TableName, string Columns, ApplicationConfig objAlertDet)
        {
            try
            {
                //Adding common config details in both TC-Supervisor.db
                using (var alldbcon = new SQLiteConnection(connectionString))
                {
                    alldbcon.Open();

                    string insertQuery = "INSERT OR REPLACE INTO " + TableName + " (" + Columns + ") VALUES (@configid,@filesbackupdays,@isfilecleanupactive,@dbbackupdays,@isdbcleanupactive)";
                    //TC-Supervisor.db related command parameters to insert the alert details in the db
                    using (var AllDbcmd = new SQLiteCommand(insertQuery, alldbcon))
                    {
                        AllDbcmd.Parameters.AddWithValue("@configid", 1);
                        AllDbcmd.Parameters.AddWithValue("@filesbackupdays", objAlertDet.filesbackupdays);
                        AllDbcmd.Parameters.AddWithValue("@isfilecleanupactive", objAlertDet.isfilecleanupactive);
                        AllDbcmd.Parameters.AddWithValue("@dbbackupdays", objAlertDet.dbbackupdays);
                        AllDbcmd.Parameters.AddWithValue("@isdbcleanupactive", objAlertDet.isdbcleanupactive);
                        AllDbcmd.ExecuteNonQuery();
                    }
                }
            }
            catch (Exception ex)
            {
                Log.Error("Error: {0}", ex.ToString());
            }
        }
        public List<AlertMainDetails> GetAlertData(string TableName, string Columns, string ControlCenter)
        {
            string sql = "SELECT " + Columns + " FROM " + TableName;
            try
            {
                var Alerts = new List<AlertMainDetails>();

                using (var connection = new SQLiteConnection(connectionString))
                {
                    connection.Open();
                    if (ControlCenter.ToUpper().Trim() != "TC-SUPERVISOR") sql = "SELECT " + Columns + " FROM " + TableName + " where UPPER(control_center)='" + ControlCenter + "'";
                    using (var command = new SQLiteCommand(sql, connection))
                    {
                        using (var reader = command.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                Alerts.Add(new AlertMainDetails
                                {
                                    Operator = reader.IsDBNull(0) ? string.Empty : reader.GetString(0),
                                    conversation1 = reader.IsDBNull(1) ? string.Empty : reader.GetString(1),
                                    conversation2 = reader.IsDBNull(2) ? string.Empty : reader.GetString(2),
                                    created_at = Convert.ToDateTime(reader.GetString(3)),
                                    compare_table = (JArray.Parse(reader.GetString(4))).ToObject<List<object>>(),
                                    status = reader.IsDBNull(5) ? string.Empty : reader.GetString(5),
                                    supervisor = reader.IsDBNull(6) ? string.Empty : reader.GetString(6),
                                    wav1 = reader.IsDBNull(7) ? string.Empty : reader.GetString(7),
                                    wav2 = reader.IsDBNull(8) ? string.Empty : reader.GetString(8),
                                    form = reader.IsDBNull(9) ? string.Empty : reader.GetString(9),
                                    processed_at = reader.GetDouble(10),
                                    controlcentre = reader.IsDBNull(11) ? string.Empty : reader.GetString(11),
                                    action = reader.IsDBNull(12) ? string.Empty : reader.GetString(12),
                                    filename = reader.IsDBNull(13) ? string.Empty : reader.GetString(13),
                                    action_at = reader.IsDBNull(14) ? string.Empty : reader.GetString(14)
                                });
                            }
                        }
                    }
                }

                return Alerts;
            }
            catch (Exception ex)
            {
                var Alerts = new List<AlertMainDetails>();
                Log.Error("Error: {0}", ex.ToString());
                return Alerts;
            }
        }
        public ApplicationConfig GetConfigData(string TableName, string Columns)
        {
            try
            {
                var ApplicationConfig = new ApplicationConfig();

                using (var connection = new SQLiteConnection("Data Source =" + DbFileLocation + "RED.db;Version=3;Default Timeout="+DefaultDBTimeout+""))
                {
                    connection.Open();
                    string sql = "SELECT " + Columns + " FROM " + TableName + "";
                    using (var command = new SQLiteCommand(sql, connection))
                    {
                        using (var reader = command.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                ApplicationConfig.filesbackupdays = Convert.ToInt16(reader["filesbackupdays"]);
                                ApplicationConfig.isfilecleanupactive = Convert.ToInt16(reader["isfilecleanupactive"]);
                                ApplicationConfig.dbbackupdays = Convert.ToInt16(reader["dbbackupdays"]);
                                ApplicationConfig.isdbcleanupactive = Convert.ToInt16(reader["isdbcleanupactive"]);
                            }
                        }
                    }
                }

                return ApplicationConfig;
            }
            catch (Exception ex)
            {
                Log.Error("Error: {0}", ex.ToString());
                return null;
            }
        }
        public void UpdateData(string TableName, string wav1, string wav2, string status, string action, string action_at)
        {
            //Updating alert status in both All.db & selected control centre db
            using (var connection = new SQLiteConnection(connectionString))
            {
                connection.Open();
                string updateQuery = "UPDATE " + TableName + " SET status = @status,action=@action,action_at=@action_at WHERE wav1 = @wav1 and wav2=@wav2";
                using (var cmd = new SQLiteCommand(updateQuery, connection))
                {
                    cmd.Parameters.AddWithValue("@status", status);
                    cmd.Parameters.AddWithValue("@action", action);
                    cmd.Parameters.AddWithValue("@action_at", action_at);
                    cmd.Parameters.AddWithValue("@wav1", wav1);
                    cmd.Parameters.AddWithValue("@wav2", wav2);
                    cmd.ExecuteNonQuery();
                }
            }
        }
        public void DeleteData(int DataBackupDays, string TableName, string CC)
        {
            try
            {
                using (var connection = new SQLiteConnection(connectionString))
                {
                    connection.Open();
                    string sql = "delete from " + TableName + " where substr(created_at, 7, 4) || '-' || substr(created_at, 4, 2) || '-' ||" +
                    "substr(created_at, 1, 2) || ' ' || substr(created_at, 12) < datetime('now', 'localtime', '-" + @DataBackupDays + " days') and upper(control_center)='" + CC + "'";
                    using (var cmd = new SQLiteCommand(sql, connection))
                    {
                        cmd.Parameters.AddWithValue("@DataBackupDays", DataBackupDays);
                        cmd.ExecuteNonQuery();
                    }
                }
            }
            catch (Exception ex)
            {
                Log.Error("Error: {0}", ex.ToString());
            }
        }
    }
}
