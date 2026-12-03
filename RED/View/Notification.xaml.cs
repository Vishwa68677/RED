using Newtonsoft.Json;
using RED.DataAccess;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Media;
using System.Net.Mail;
using System.Net;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Forms;
using System.Windows.Input;
using System.Windows.Media.Animation;
using static RED.ViewModel.AlertViewModel;
using System.Security.Cryptography;
using static RED.Model.AlertDetails;
using System.Windows.Media.Imaging;
using Windows.System;
using System.Diagnostics;
using System.Windows.Controls;
using Microsoft.Office.Interop.Outlook;
using System.Runtime.Remoting.Channels;
using System.Threading.Channels;
using SocketIOClient;
using Serilog;
using Serilog.Core;

namespace RED.View
{
    /// <summary>
    /// Created By: Vishwanath
    /// Interaction logic for Notification.xaml
    /// </summary>
    public partial class Notification : Window
    {
        private DatabaseHelper dbHelper;
        string SourcePath = ConfigurationManager.AppSettings["SharedFolderPath"], CC = "", strController = "", strDriver = "", strEpf="", FileFullPath = "", BackSlashDel = "\\", path="", DbFileLocation = ConfigurationManager.AppSettings["DbFileLocation"];
        Model.AlertDetails.Conversation msg = new Model.AlertDetails.Conversation(); DataTable dtPopup;
        int RenameAlertCount = 1;
        private string ControlCentre = "System.Windows.Controls.ComboBoxItem: West";
        bool isDragging = false, isSharedFolderUp = false;
        private System.Windows.Point clickPosition;

        // Using Alerts page, to access few variables, LoadAlertsTabData and Bind menthods.
        private Alerts1 _Alerts;
        //private Alerts _Alerts;

        private NotifyIcon _notifyIcon;
        private ContextMenuStrip _contextMenu;
        private FileSystemWatcher watcher;
        private readonly Channel<FileSystemEventArgs> _channel = Channel.CreateUnbounded<FileSystemEventArgs>();
        private readonly CancellationTokenSource _cts = new CancellationTokenSource();
        private Task _consumerTask;
        private System.Threading.Timer _networkTimer;

        public Notification()
        {
            try
            {
                InitializeComponent();
                if (DbFileLocation.Contains("\\") && !DbFileLocation.EndsWith("\\"))
                {
                    DbFileLocation += "\\";
                }


                if (DbFileLocation.Contains("/") && !DbFileLocation.EndsWith("/"))
                {
                    DbFileLocation += "/";
                }
                var assembly = Assembly.GetExecutingAssembly();
                using (Stream iconStream = assembly.GetManifestResourceStream("RED.Resources.trains_icon.ico"))
                {
                    if (iconStream != null)
                    {
                        Icon = BitmapFrame.Create(iconStream);
                    }
                    else
                    {
                        System.Windows.MessageBox.Show("Failed to load embedded icon.");
                    }
                }
                InitializeNotifyIcon();
                _Alerts = new Alerts1();
                dbHelper = new DatabaseHelper("RED");
                CC = ConfigurationManager.AppSettings["CC"].ToUpper();
                Log.Information("Application Started");
                if (CC.ToUpper().Trim() != "TC-SUPERVISOR")
                {
                    Directory.CreateDirectory(SourcePath + BackSlashDel + "Processed" + BackSlashDel + CC);
                    Directory.CreateDirectory(SourcePath + BackSlashDel + "Duplicates" + BackSlashDel + CC);
                    Directory.CreateDirectory(SourcePath + BackSlashDel + "Resolved-Alerts");
                    GetAlerts();
                    _consumerTask = Task.Run(ConsumeAsync);
                    RenameMissingFiles();
                    DeleteOlderFiles();
                }
                else
                {
                    //If Control center is configured TC-Supervisor then it will considered as "Supervisor" login
                    _Alerts.WindowState = WindowState.Maximized;
                    _Alerts.Show();
                }
            }
            //catch (DirectoryNotFoundException ex)
            //{
            //    Log.Error(ex.ToString());
            //    System.Windows.MessageBox.Show("Shared Folder Disconnected. Please connect it & restart the application.", "Shared Folder Access", MessageBoxButton.OK, MessageBoxImage.Information);
            //}
            //catch (ArgumentException ex)
            //{
            //    Log.Error(ex.ToString());
            //    System.Windows.MessageBox.Show(ex.ToString(), "Shared Folder Access", MessageBoxButton.OK, MessageBoxImage.Information);
            //}
            //catch (IOException ex)
            //{
            //    Log.Error($"Database not found. Please verify that the shared folder ({DbFileLocation + "RED.db"}) is connected. If it is connected, restart the application once the database is available. If not, reconnect the shared folder and restart the application.");
            //    //System.Windows.MessageBox.Show($"Database not found. Please verify that the shared folder ({DbFileLocation + "RED.db"}) is connected. If it is connected, restart the application once the database is available. If not, reconnect the shared folder and restart the application.", "Shared Folder & Database Access", MessageBoxButton.OK, MessageBoxImage.Information);
            //}
            catch (System.Exception ex)
            {
                Log.Error("Error: # {0} # {1} # {2}", SourcePath, CC, ex.ToString());
            }
        }
        private async Task ConsumeAsync()
        {
            var token = _cts.Token;
            try
            {

                while (await _channel.Reader.WaitToReadAsync(token))
                {
                    while (_channel.Reader.TryRead(out var evt))
                    {
                        // Keep it fast; use Task.Run for heavy work if needed
                        Console.WriteLine($"{evt.ChangeType}: {evt.FullPath}");
                        // For heavy work:
                        // _ = Task.Run(() => Process(evt), token);
                    }
                }

            }
            catch (OperationCanceledException) { /* normal on dispose */ }
        }

        // InitializeNotifyIcon is used set the Icon image to the Taskbar Tray icon & "Open Alerts Page" menu which we use to open Alerts page by clicking on it.
        private void InitializeNotifyIcon()
        {
            _notifyIcon = new NotifyIcon();

            // Load embedded icon
            var assembly = Assembly.GetExecutingAssembly();
            using (Stream iconStream = assembly.GetManifestResourceStream("RED.Resources.trains_icon.ico"))
            {
                if (iconStream != null)
                {
                    _notifyIcon.Icon = new Icon(iconStream);
                }
            }

            _notifyIcon.Visible = true;
            _notifyIcon.Text = "Readback Error Detection System";
            // Create context menu
            _contextMenu = new ContextMenuStrip();
            _contextMenu.Items.Add("Open Alerts Page", null, OnMenuItem1Click);

            _notifyIcon.ContextMenuStrip = _contextMenu;
        }

        // Alerts Json files & DB cleanup activity, days need to be configured by TC-Supervisor and this will run only from TC-supervisor system.
        private void DeleteOlderFiles(string SharedFolderPath = "")
        {
            try
            {
                ApplicationConfig objApConf = dbHelper.GetConfigData("configurations", "filesbackupdays,isfilecleanupactive,dbbackupdays,isdbcleanupactive");
                int AlertFilesBackupDays = objApConf.filesbackupdays;
                bool IsFilesDeletionRequired = Convert.ToBoolean(objApConf.isfilecleanupactive);
                int DbBackupDays = objApConf.dbbackupdays;
                bool IsDataDeletionRequired = Convert.ToBoolean(objApConf.isdbcleanupactive);
                if (IsFilesDeletionRequired)
                {
                    int BackupDays = 0 - AlertFilesBackupDays;
                    if (SharedFolderPath != "")
                        SourcePath = SharedFolderPath;

                    if (SourcePath.Contains("\\") && !SourcePath.EndsWith("\\"))
                    {
                        SourcePath += "\\";
                    }


                    if (SourcePath.Contains("/") && !SourcePath.EndsWith("/"))
                    {
                        SourcePath += "/";
                    }
                    ////Processed folder clearing
                    //string folderPath = SourcePath + "Processed" + BackSlashDel + CC;
                    //var directoryInfo = new DirectoryInfo(folderPath);
                    //var files = directoryInfo.GetFiles()
                    //                         .Where(file => file.LastWriteTime < DateTime.Now.AddDays(BackupDays));

                    //foreach (var file in files)
                    //{
                    //    file.Delete();
                    //}
                    //Duplicates folder clearing
                    string folderPath = SourcePath + "Duplicates" + BackSlashDel + CC;
                    var directoryInfo = new DirectoryInfo(folderPath);
                    var files = directoryInfo.GetFiles()
                                             .Where(file => file.LastWriteTime < DateTime.Now.AddDays(BackupDays));

                    foreach (var file in files)
                    {
                        file.Delete();
                    }
                    //Resolved-Alerts folder clearing
                    folderPath = SourcePath + "Resolved-Alerts";
                    directoryInfo = new DirectoryInfo(folderPath);
                    files = directoryInfo.GetFiles()
                                             .Where(file => file.LastWriteTime < DateTime.Now.AddDays(BackupDays));

                    foreach (var file in files)
                    {
                        file.Delete();
                    }
                    Log.Information("{0} days old files deleted successfully.", AlertFilesBackupDays);
                }

                if (IsDataDeletionRequired)
                {
                    dbHelper.DeleteData(DbBackupDays, "comparison", CC);
                    Log.Information("{0} days old data deleted successfully.", DbBackupDays);
                }
            }
            catch (System.Exception ex)
            {
                Log.Error("An error occurred: {0}", ex.Message);
            }
        }

        // This is the main method where File watcher is called and it will call "OnNewFileAdded" on a new file added to the mismatch folder and "Watcher_Renamed"
        // when an pending mismatch file is renamed.
        private void GetAlerts(string SharedFolderPath = "")
        {
            try
            {
                DisposeWatcher();

                if (SharedFolderPath == "")
                    path = SourcePath;
                else
                    path = SharedFolderPath;
                Directory.CreateDirectory(path + BackSlashDel + "Resolved-Alerts");
                if (Directory.Exists(path))
                {
                    CreateWatcher(path);
                }
                else
                {
                    RecreateWatcher();
                }
            }
            //catch (DirectoryNotFoundException ex)
            //{
            //    Log.Error(ex.ToString());
            //    System.Windows.MessageBox.Show("Shared Folder Disconnected. Please connect it & restart the application.", "Shared Folder Access", MessageBoxButton.OK, MessageBoxImage.Information);
            //}
            //catch (ArgumentException ex)
            //{
            //    Log.Error(ex.ToString());
            //    System.Windows.MessageBox.Show("Shared Folder Disconnected. Please connect it & restart the application.", "Shared Folder Access", MessageBoxButton.OK, MessageBoxImage.Information);
            //}
            //catch (IOException ex)
            //{
            //    Log.Error($"Database not found. Please verify that the shared folder ({DbFileLocation + "RED.db"}) is connected. If it is connected, restart the application once the database is available. If not, reconnect the shared folder and restart the application.");
            //    //System.Windows.MessageBox.Show($"Database not found. Please verify that the shared folder ({DbFileLocation + "RED.db"}) is connected. If it is connected, restart the application once the database is available. If not, reconnect the shared folder and restart the application.", "Shared Folder & Database Access", MessageBoxButton.OK, MessageBoxImage.Information);
            //}
            catch (System.Exception ex)
            {
                Log.Error(ex.ToString());
            }
        }
        private void CreateWatcher(string path)
        {
            Log.Information("Creating the file watcher.");
            watcher = new FileSystemWatcher(path)
            {
                Filter = "mismatch_data_*.json",
                IncludeSubdirectories = false,
                NotifyFilter = NotifyFilters.FileName
                                    | NotifyFilters.LastWrite
                                    | NotifyFilters.CreationTime
            };

            // Buffer tuning (multiple of 4096)
            watcher.InternalBufferSize = 64 * 1024;

            watcher.Created += OnNewFileAdded;
            watcher.Renamed += Watcher_Renamed;
            //watcher.Changed += Watcher_Changed;
            watcher.Error += OnError;

            watcher.EnableRaisingEvents = true;
            Log.Information("Application waiting for the new file");
        }
        private void RecreateWatcher()
        {
            Log.Information("Recreating the file watcher.");

            _networkTimer= new System.Threading.Timer(CheckNetworkFolder);

            _networkTimer.Change(
                TimeSpan.FromSeconds(10),
                TimeSpan.FromSeconds(10));

        }
        private void CheckNetworkFolder(object state)
        {
            isSharedFolderUp = Directory.Exists(path);
            if (isSharedFolderUp)
            {
                CreateWatcher(path);
                _networkTimer?.Change(
                            Timeout.Infinite,
                            Timeout.Infinite);
                RenameMissingFiles();
                DeleteOlderFiles();
                Log.Information("File watcher recreated.");
            }
        }
        private void Watcher_Changed(object sender, FileSystemEventArgs e)
        {
            try
            {
                FileFullPath = e.FullPath;
                string[] FilePathSplit = e.FullPath.Split('\\');
                string file_Channel_no = FilePathSplit[FilePathSplit.Length - 1].Split('_')[2];
                string jsonString = "";

                if (File.Exists(e.FullPath) && ConfigurationManager.AppSettings[CC].Contains(file_Channel_no))
                {
                    Log.Information("mismatch json file replaced {0}", e.FullPath);
                    jsonString = ReadFileWithRetry(e.FullPath);
                    msg = JsonConvert.DeserializeObject<Model.AlertDetails.Conversation>(jsonString);
                    if (CC == msg.conv1.control_center.ToUpper() && _Alerts.ResolvedAlert != null && _Alerts.PendingAlert != null)
                    {
                        if ((_Alerts.ResolvedAlert.Where(alertmaindetails => alertmaindetails.wav1 == msg.conv1.wav).ToList().Count == 0) &&
                            (_Alerts.PendingAlert.Where(alertmaindetails => alertmaindetails.wav1 == msg.conv1.wav).ToList().Count == 0))
                        {
                            ShowNotificationPopup(e, FilePathSplit, jsonString, 1);
                        }
                        else
                        {
                            MoveAsDuplicate(e, FilePathSplit, jsonString);
                        }
                    }
                    else if (CC == msg.conv1.control_center.ToUpper() && _Alerts.ResolvedAlert == null && _Alerts.PendingAlert == null)
                    {
                        ShowNotificationPopup(e, FilePathSplit, jsonString, 1);
                    }
                }
            }
            catch (FileNotFoundException ex)
            {
                Log.Error("File disappeared before reading: {0}", ex.FileName);
            }
            catch (IOException ex)
            {
                Log.Error("File access issue: {0}", ex.Message);
            }
            catch (System.Exception ex)
            {
                Log.Error("Error: #Mismatch File Path: {0} #Processed Folder Path: {1}", e.FullPath, SourcePath + "\\Processed" + "\\" + CC + " # " + ex.ToString());
            }
        }

        private void DisposeWatcher()
        {
            if (watcher is null) return;
            watcher.EnableRaisingEvents = false;
            watcher.Created -= OnNewFileAdded;
            watcher.Error -= OnError;
            watcher.Renamed -= Watcher_Renamed; // if you used a dedicated handler, detach it
            watcher.Dispose();
            watcher = null;
        }
        private void OnError(object sender, ErrorEventArgs e)
        {
            // Log the error (buffer overflow, IO errors)
            Log.Error("Watcher error: {0}", e.GetException());

            // Small backoff and recreate watcher
            Thread.Sleep(1000);
            if (!_cts.IsCancellationRequested)
            {
                try
                {
                    GetAlerts();
                }
                catch (System.Exception ex)
                {
                    Log.Error("Recreate failed: {0}", ex);
                }
            }
        }

        private void OnNewFileAdded(object sender, FileSystemEventArgs e)
        {
            try
            {
                Log.Information("New mismatch json file received {0}", e.FullPath);
                Thread.Sleep(1000);
                FileFullPath = e.FullPath;
                string[] FilePathSplit = e.FullPath.Split('\\');
                string file_Channel_no = FilePathSplit[FilePathSplit.Length - 1].Split('_')[2];
                string jsonString = "";

                if (File.Exists(e.FullPath) && ConfigurationManager.AppSettings[CC].Contains(file_Channel_no))
                {
                    //using (var fs = new FileStream(
                    //    e.FullPath,
                    //    FileMode.Open,
                    //    FileAccess.Read,
                    //    FileShare.ReadWrite))
                    //{
                    //    using (var reader = new StreamReader(fs))
                    //    {
                    //        jsonString = reader.ReadToEnd();
                    //    }
                    //}
                    jsonString = ReadFileWithRetry(e.FullPath);
                    msg = JsonConvert.DeserializeObject<Model.AlertDetails.Conversation>(jsonString);
                    if (CC == msg.conv1.control_center.ToUpper() && _Alerts.ResolvedAlert != null && _Alerts.PendingAlert != null)
                    {
                        if ((_Alerts.ResolvedAlert.Where(alertmaindetails => alertmaindetails.wav1 == msg.conv1.wav).ToList().Count == 0) &&
                            (_Alerts.PendingAlert.Where(alertmaindetails => alertmaindetails.wav1 == msg.conv1.wav).ToList().Count == 0))
                        {
                            ShowNotificationPopup(e, FilePathSplit, jsonString, 1);
                        }
                        else
                        {
                            MoveAsDuplicate(e, FilePathSplit, jsonString);
                        }
                    }
                    else if (CC == msg.conv1.control_center.ToUpper() && _Alerts.ResolvedAlert == null && _Alerts.PendingAlert == null)
                    {
                        ShowNotificationPopup(e, FilePathSplit, jsonString, 1);
                    }
                }
            }
            catch (IOException ex)
            {
                Log.Error("File access issue: {0}", ex.Message);
            }
            catch (System.Exception ex)
            {
                Log.Error("Error: #Mismatch File Path: {0} #Processed Folder Path: {1}", e.FullPath, SourcePath + "\\Processed" + "\\" + CC + " # " + ex.ToString());
            }
        }
        private void ShowNotificationPopup(FileSystemEventArgs e, string[] FilePathSplit, string jsonString, int RenameCount)
        {
            if (!File.Exists(DbFileLocation + "RED.db"))
            {
                throw new FileNotFoundException($"Database not found. Please restart the application once the database is available at the configured location: {DbFileLocation + "RED.db"}.");
            }

            ShowNotification(msg, FilePathSplit, RenameCount);
            Log.Information("Alert popup is displayed.");
            if (File.Exists(e.FullPath))
            {
                if (!File.Exists(SourcePath + BackSlashDel + "Processed\\" + CC + BackSlashDel + FilePathSplit[FilePathSplit.Length - 1]))
                {
                    //File.Move(e.FullPath, SourcePath + BackSlashDel + "Processed\\" + CC + BackSlashDel + FilePathSplit[FilePathSplit.Length - 1]);
                    MoveFileWithRetry(e.FullPath, SourcePath + BackSlashDel + "Processed\\" + CC + BackSlashDel + FilePathSplit[FilePathSplit.Length - 1]);
                    Log.Information("{0} mismatch alert saved in Processed folder and updated in the db.", FilePathSplit[FilePathSplit.Length - 1]);
                }
                else
                {
                    AddFileWithAutoRename(SourcePath + BackSlashDel + "Processed\\" + CC + BackSlashDel, FilePathSplit[FilePathSplit.Length - 1], jsonString);
                    Log.Information("{0} mismatch alert saved in Processed folder and updated in the db.", FilePathSplit[FilePathSplit.Length - 1]);
                    DeleteFileWithRetry(e.FullPath);
                }
            }
            //DeleteOlderFiles();
        }
        private void MoveAsDuplicate(FileSystemEventArgs e, string[] FilePathSplit, string jsonString)
        {
            if (!File.Exists(DbFileLocation + "RED.db"))
            {
                throw new FileNotFoundException($"Database not found. Please restart the application once the database is available at the configured location: {DbFileLocation + "RED.db"}.");
            }

            if (File.Exists(FileFullPath))
            {
                if (!File.Exists(SourcePath + BackSlashDel + "Duplicates\\" + CC + BackSlashDel + FilePathSplit[FilePathSplit.Length - 1]))
                {
                    //File.Move(e.FullPath, SourcePath + BackSlashDel + "Duplicates\\" + CC + BackSlashDel + FilePathSplit[FilePathSplit.Length - 1]);
                    MoveFileWithRetry(e.FullPath, SourcePath + BackSlashDel + "Duplicates\\" + CC + BackSlashDel + FilePathSplit[FilePathSplit.Length - 1]);
                    Log.Information("{0} duplicate file saved in Duplicate folder.", FilePathSplit[FilePathSplit.Length - 1]);
                }
                else
                {
                    AddFileWithAutoRename(SourcePath + BackSlashDel + "Duplicates\\" + CC + BackSlashDel, FilePathSplit[FilePathSplit.Length - 1], jsonString);
                    Log.Information("{0} duplicate file saved in Duplicate folder.", FilePathSplit[FilePathSplit.Length - 1]);
                    //File.Delete(e.FullPath);
                    DeleteFileWithRetry(e.FullPath);
                }
            }
        }
        public void AddFileWithAutoRename(string folderPath, string fileName, string fileContent)
        {
            string fullPath = Path.Combine(folderPath, fileName);
            string nameWithoutExtension = Path.GetFileNameWithoutExtension(fileName);
            string extension = Path.GetExtension(fileName);
            int counter = 1;

            // Check if file exists and generate a new name if needed
            while (File.Exists(fullPath))
            {
                string newFileName = $"{nameWithoutExtension}_{counter}{extension}";
                fullPath = Path.Combine(folderPath, newFileName);
                counter++;
            }

            // Write the file
            File.WriteAllText(fullPath, fileContent);
        }
        private void Watcher_Renamed(object sender, RenamedEventArgs e)
        {
            try
            {
                Log.Information("New mismatch json file received {0}", e.FullPath);
                Thread.Sleep(1000);
                FileFullPath = e.FullPath;
                string[] FilePathSplit = e.FullPath.Split('\\');
                string file_Channel_no = FilePathSplit[FilePathSplit.Length - 1].Split('_')[2];

                string jsonString = "";
                if (File.Exists(e.FullPath) && ConfigurationManager.AppSettings[CC].Contains(file_Channel_no))
                {
                    //using (var fs = new FileStream(
                    //    e.FullPath,
                    //    FileMode.Open,
                    //    FileAccess.Read,
                    //    FileShare.ReadWrite))
                    //{
                    //    using (var reader = new StreamReader(fs))
                    //    {
                    //        jsonString = reader.ReadToEnd();
                    //    }
                    //}
                    jsonString = ReadFileWithRetry(e.FullPath);
                    string[] FileNameSplit = FilePathSplit[FilePathSplit.Length - 1].Split('.');

                    msg = JsonConvert.DeserializeObject<Model.AlertDetails.Conversation>(jsonString);
                    if (CC == msg.conv1.control_center.ToUpper())
                    {
                        if (_Alerts.ResolvedAlert != null && _Alerts.PendingAlert != null)
                        {
                            if ((_Alerts.ResolvedAlert.Where(alertmaindetails => alertmaindetails.wav1 == msg.conv1.wav).ToList().Count == 0) &&
                                (_Alerts.PendingAlert.Where(alertmaindetails => alertmaindetails.wav1 == msg.conv1.wav).ToList().Count == 0))
                            {
                                ShowNotificationPopup(e, FilePathSplit, jsonString, RenameAlertCount);
                            }
                            else
                            {
                                MoveAsDuplicate(e, FilePathSplit, jsonString);
                            }
                        }
                        else
                        {
                            ShowNotificationPopup(e, FilePathSplit, jsonString, 1);
                        }

                        RenameAlertCount++;
                    }
                }
            }
            catch (IOException ex)
            {
                Log.Error("File access issue: {0}", ex.Message);
            }
            catch (System.Exception ex)
            {
                Log.Error("Error: #Mismatch File Path: {0} #Processed Folder Path: {1}", e.FullPath, SourcePath + "\\Processed#" + "\\" + CC + ex.ToString());
            }
        }

        // In "ShowNotification" Notification popup's width & height is set, new alert details will be inserted to the respective DB & also to the "TC-Supervisior" DB.
        // "Pending Alerts" label loaded with the pending alerts count.
        private void ShowNotification(Model.AlertDetails.Conversation Convs, string[] FilePathSplit, int RenameAlertCount)
        {
            List<object> newlistDet;
            double windowWidth = SystemParameters.PrimaryScreenWidth;
            double windowHeight = SystemParameters.PrimaryScreenHeight;

            ControlCentre = CC;
            AlertMainDetails objAlertDet = new AlertMainDetails();
            objAlertDet.Operator = Convs.conv1.Operator;
            objAlertDet.conversation1 = Convs.conv1.text_correct;
            objAlertDet.conversation2 = Convs.conv2.text_correct;
            objAlertDet.created_at = Convert.ToDateTime(Convs.conv1.start_time);
            objAlertDet.compare_table = Convs.mismatch;
            objAlertDet.status = "PENDING";
            objAlertDet.supervisor = null;
            objAlertDet.wav1 = Convs.conv1.wav;
            objAlertDet.wav2 = Convs.conv2.wav;
            objAlertDet.form = Convs.mismatch[0].ToString();
            objAlertDet.processed_at = Convs.conv1.processed_time;
            objAlertDet.filename = FilePathSplit[FilePathSplit.Length - 1];

            var MismatchArray = JsonConvert.DeserializeObject<List<List<object>>>(Convs.mismatch[1].ToString());
            dtPopup = new DataTable();
            dtPopup.Columns.Add("Item");
            dtPopup.Columns.Add("Controller");
            dtPopup.Columns.Add("Field Operator");
            dtPopup.Columns.Add("EPF");

            foreach (var listDet in MismatchArray)
            {
                if (listDet[9].ToString().Replace("{[", "").Replace("]}", "").Replace("\"", "").Split(',')[1].Contains("#FF0000") 
                    || listDet[10].ToString().Replace("{[", "").Replace("]}", "").Replace("\"", "").Split(',')[1].Contains("#FF0000"))
                {
                    if (listDet[1].ToString().Contains("Form"))
                    {
                        newlistDet = ShortFormNames(listDet);
                    }
                    else
                    {
                        newlistDet = new List<object> { listDet[1], listDet[2], listDet[5],listDet[8] };
                    }
                    dtPopup.Rows.Add(newlistDet.ToArray());
                }
            }

            dbHelper.InsertData("comparison", "Operator,conversation1,conversation2,created_at,processed_at,compare_table,status,supervisor,wav1,wav2,form,control_center,comparison_type,filename", objAlertDet, ControlCentre);
            _Alerts.LoadAlertsTabData(ControlCentre, "no");

            this.Dispatcher.Invoke(() =>
            {
                this.Width = windowWidth;
                this.Height = windowHeight;
                ucMismatch.lblCurrentDate.Text = DateTime.Now.ToString("dd-MM-yyyy hh:mm:ss");
                ucMismatch.DataContext = dtPopup.DefaultView;
                if (RenameAlertCount == 1) PlaySound();
                ShowPopup();
                ucMismatch.TotalAlerts = "Pending Alerts:" + (_Alerts.users.Where(alertmaindetails => alertmaindetails.status.ToUpper() == "PENDING").ToList().Count - 1).ToString();
            });
        }
        private List<object> ShortFormNames(List<object> listDet)
        {
            if (listDet[2].ToString() == "track vehicle authority") strController = "TVA";
            else if (listDet[2].ToString() == "caution order") strController = "CO";
            else if (listDet[2].ToString() == "local possession authority") strController = "LPA";
            else if (listDet[2].ToString() == "track possession authority") strController = "TPA";
            else strController = listDet[2].ToString().ToUpper();

            if (listDet[5].ToString() == "track vehicle authority") strDriver = "TVA";
            else if (listDet[5].ToString() == "caution order") strDriver = "CO";
            else if (listDet[5].ToString() == "local possession authority") strDriver = "LPA";
            else if (listDet[5].ToString() == "track possession authority") strDriver = "TPA";
            else strDriver = listDet[5].ToString().ToUpper();

            if (listDet[8].ToString() == "track vehicle authority") strDriver = "TVA";
            else if (listDet[8].ToString() == "caution order") strDriver = "CO";
            else if (listDet[8].ToString() == "local possession authority") strDriver = "LPA";
            else if (listDet[8].ToString() == "track possession authority") strDriver = "TPA";
            else strEpf = listDet[8].ToString().ToUpper();

            List<object> newlistDet = new List<object> { listDet[1], strController, strDriver, strEpf };
            return newlistDet;
        }
        private void ShowPopup()
        {
            redNotification.Visibility = Visibility.Visible;
            // Get the window's dimensions
            double windowWidth = SystemParameters.PrimaryScreenWidth;
            double windowHeight = SystemParameters.PrimaryScreenHeight;

            // Set the PlacementRectangle to the bottom right corner
            popAlert.PlacementRectangle = new Rect(windowWidth - 10, windowHeight - 10, 0, 0);
            this.Left = 0;
            this.Top = 0;
            redNotification.TrayPopupResolved.IsOpen = true;

            // Assuming 'this' is your main window
            if (this.WindowState == WindowState.Minimized)
            {
                this.WindowState = WindowState.Normal; // Restore the window if it's minimized
            }
        }
        private void PlaySound()
        {
            string resourceName = ConfigurationManager.AppSettings["PopupSound"];
            var assembly = Assembly.GetExecutingAssembly();

            using (Stream stream = assembly.GetManifestResourceStream(resourceName))
            {
                if (stream != null)
                {
                    SoundPlayer player = new SoundPlayer(stream);
                    player.Play();
                }
            }
        }

        // If application is closed due to any situation and restarted after sometime, if any mismatch json files loaded in the mismatch folder will be renamed.
        private void RenameMissingFiles(string SharedFolderPath = "")
        {
            try
            {
                if (SharedFolderPath != "")
                    SourcePath = SharedFolderPath;
                // Get all files in the folder
                string[] files = Directory.GetFiles(SourcePath);

                for (int i = 0; i < files.Length; i++)
                {
                    string oldFilePath = files[i];
                    string[] oldFilePathArray = files[i].Split('\\');
                    string[] FileNameArray = oldFilePathArray[oldFilePathArray.Length - 1].Split('.');
                    if (FileNameArray[0].ToString().Contains("mismatch_data_"))
                    {
                        string newFilePath = Path.Combine(SourcePath, $"{FileNameArray[0]}_{i + 1}{Path.GetExtension(oldFilePath)}");

                        // Rename the file
                        if (File.Exists(newFilePath))
                        {
                            File.Delete(newFilePath);
                        }
                        //File.Move(oldFilePath, newFilePath);
                        MoveFileWithRetry(oldFilePath, newFilePath);
                    }
                }
                Log.Information("Renaming missing mismatch files in order to process them.");
            }
            catch (System.Exception ex)
            {
                Log.Error("Error: # Shared Folder {0}", SourcePath + "#" + ex.ToString());
            }
        }

        // Methods used to enable Notification popup drag feature.
        private void popAlert_MouseMove(object sender, System.Windows.Input.MouseEventArgs e)
        {
            myBorder.BeginAnimation(UIElement.OpacityProperty, null);
            if (isDragging)
            {
                clickPosition = e.GetPosition(this);
                popAlert.PlacementRectangle = new Rect(new System.Windows.Point(e.GetPosition(this).X,
                    e.GetPosition(this).Y), new System.Windows.Point(clickPosition.X, clickPosition.Y));

            }
        }
        private void popAlert_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            isDragging = true;
            clickPosition = e.GetPosition(null);
            ((UIElement)sender).CaptureMouse();
        }
        private void popAlert_MouseLeftButtonUp(object sender, MouseButtonEventArgs e)
        {
            isDragging = false;
            ((UIElement)sender).ReleaseMouseCapture();
        }

        // Method used to enable blinking Red border around the Notification popup
        private void popAlert_Opened(object sender, EventArgs e)
        {
            Storyboard blinkStoryboard = (Storyboard)FindResource("BlinkStoryboard");
            blinkStoryboard.Begin();
        }

        // This method handles Dismiss button actions, alert will be ignored but it will be displayed in "Pending" tab for recheck.
        private void ucMismatch_Dismiss(object sender, RoutedEventArgs e)
        {
            CallDismissApiAsync(msg.conv1.wav, msg.conv2.wav);

            redNotification.Visibility = Visibility.Collapsed;
            redNotification.TrayPopupResolved.IsOpen = false;
        }
        private void CallDismissApiAsync(string wav1, string wav2)
        {
            try
            {
                dbHelper.UpdateData("comparison", wav1, wav2, "PENDING", "", "");

                if (!_Alerts.IsVisible)
                {
                    CloseAllSimilarWindows<Alerts1>();
                }
            }
            catch (System.Exception ex)
            {
                Log.Error("Error: {0}", ex.ToString());
            }
        }

        // This method is fired on cliking the View button, we are binding the new mismatch alert details to grids and Alert window will be opened automatically.
        private void ucMismatch_ViewClick(object sender, RoutedEventArgs e)
        {
            AlertMainDetails objAlertDet = new AlertMainDetails();
            objAlertDet.Operator = msg.conv1.Operator;
            objAlertDet.conversation1 = msg.conv1.text_correct;
            objAlertDet.conversation2 = msg.conv2.text_correct;
            objAlertDet.created_at = Convert.ToDateTime(msg.conv1.start_time);
            objAlertDet.compare_table = msg.mismatch;
            objAlertDet.status = "PENDING";
            objAlertDet.supervisor = null;
            objAlertDet.wav1 = msg.conv1.wav;
            objAlertDet.wav2 = msg.conv2.wav;
            objAlertDet.form = msg.mismatch[0].ToString();

            if (!_Alerts.IsVisible)
            {
                CloseAllSimilarWindows<Alerts1>();
                Alerts1 _NewAlerts = new Alerts1();

                _NewAlerts.Show();
                _NewAlerts.Topmost = true;  // Bring to the top
                _NewAlerts.Topmost = false; // Reset topmost status
            }
            else
            {
                // Assuming 'this' is your main window
                if (_Alerts.WindowState == WindowState.Minimized)
                {
                    _Alerts.WindowState = WindowState.Normal; // Restore the window if it's minimized
                }
                _Alerts.Activate();
                _Alerts.Topmost = true;  // Bring to the top
                _Alerts.Topmost = false; // Reset topmost status
            }
            if (!_Alerts.tabPending.IsSelected) _Alerts.tabPending.IsSelected = true;
            if (_Alerts.lvCurrent.Items.Count > 0) // Check if there are items in the ListView
            {
                _Alerts.btnSave.Visibility = Visibility.Collapsed;
                _Alerts.btnRes.Visibility = Visibility.Visible;
                _Alerts.secAction.Visibility = Visibility.Visible;
                _Alerts.txtActionScroll.Visibility = Visibility.Collapsed;
                _Alerts.txtAction.Visibility = Visibility.Collapsed;
                _Alerts.btnActionEdit.Visibility = Visibility.Collapsed;
                _Alerts.spAction.Visibility = Visibility.Visible;
            }
            _Alerts.spAction.Margin = new Thickness(0, -10, 10, 0);

            redNotification.Visibility = Visibility.Collapsed;
            redNotification.TrayPopupResolved.IsOpen = false;
        }
        private void ucMismatch_CloseClick(object sender, RoutedEventArgs e)
        {
            redNotification.Visibility = Visibility.Collapsed;
            redNotification.TrayPopupResolved.IsOpen = false;
        }

        // Closing all the previously opened Alerts page and opening a new page on clicking the "Open Alerts Page".
        private void OnMenuItem1Click(object sender, EventArgs e)
        {
            CloseAllSimilarWindows<Alerts1>();
            _Alerts = new Alerts1();

            if (!_Alerts.IsVisible) _Alerts.Show();
        }
        public void CloseAllSimilarWindows<T>() where T : Window
        {
            foreach (var window in System.Windows.Application.Current.Windows.OfType<T>().ToList())
            {
                window.Close();
            }
        }
        //private void Window_Closed(object sender, EventArgs e)
        //{
        //    _notifyIcon?.Dispose();

        //    if (_cts != null)
        //    {
        //        _cts?.Cancel();
        //        _cts?.Dispose();
        //    }

        //    DisposeWatcher();
        //    base.OnClosed(e);
        //}
        public void CloseApplication(EventArgs e)
        {
            _networkTimer?.Change(Timeout.Infinite, Timeout.Infinite);
            _networkTimer?.Dispose();
            _networkTimer = null;

            _notifyIcon?.Dispose();

            _cts?.Cancel();
            _cts?.Dispose();

            DisposeWatcher();

            base.OnClosed(e);
        }
        protected override void OnClosed(EventArgs e)
        {
            CloseApplication(e);
        }
        private static string ReadFileWithRetry(string filePath)
        {
            for (int i = 0; i < 5; i++)
            {
                try
                {
                    using (var fs = new FileStream(
                        filePath,
                        FileMode.Open,
                        FileAccess.Read,
                        FileShare.ReadWrite))
                    {
                        using (var reader = new StreamReader(fs))
                        {
                            return reader.ReadToEnd();
                        }
                    }
                }
                catch (IOException)
                {
                    Thread.Sleep(1000);
                }
            }

            throw new IOException($"Unable to read {filePath}");
        }
        private static void DeleteFileWithRetry(string path)
        {
            for (int i = 0; i < 5; i++)
            {
                try
                {
                    if (File.Exists(path))
                    {
                        File.Delete(path);
                    }

                    return;
                }
                catch (IOException)
                {
                    Thread.Sleep(1000);
                }
            }
        }
        private static void MoveFileWithRetry(string SourcePath, string DestinationPath)
        {
            for (int i = 0; i < 5; i++)
            {
                try
                {
                    if (File.Exists(SourcePath))
                    {
                        File.Move(SourcePath, DestinationPath);
                    }

                    return;
                }
                catch (IOException)
                {
                    Thread.Sleep(1000);
                }
            }
        }

    }
}
