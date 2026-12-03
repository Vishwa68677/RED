using Microsoft.Office.Interop.Outlook;
using RED.DataAccess;
using Serilog;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data.SQLite;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Shapes;
using static RED.Model.AlertDetails;
using static RED.ViewModel.AlertViewModel;
using static System.Net.Mime.MediaTypeNames;

namespace RED.View
{
    /// <summary>
    /// Created By: Vishwanath
    /// This window is created to "Edit the Configurations" from an UI instead of manually updating in the exe.config file.
    /// </summary>
    public partial class ConfigEditWindow : Window
    {
        bool FileDeleteActive = false, DataDeleteActive = false;
        private Window Alerts;
        private DatabaseHelper dbHelper1;
        string ValidationSharedFolderPath = "", ValidationDbFileLocation = "";
        private ApplicationConfig objApConf;

        public ConfigEditWindow()
        {
            InitializeComponent();
            LoadSettings("no");
        }
        // When Edit configuration called from other window.
        public ConfigEditWindow(Window mainWindow)
        {
            InitializeComponent();
            LoadSettings("yes");
            this.Alerts = mainWindow;
        }
        private void AdjustWindowWidth(string text)
        {
            // Approximate width per character (depends on font)
            double charWidth = 11; // Adjust based on font size
            double padding = 50;  // Extra space for margins

            if (((text.Length * charWidth) + padding)<600) this.Width = 600;
            else this.Width = (text.Length * charWidth) + padding;
        }
        private void LoadSettings(string ReOpened)
        {
            try
            {
                ValidationSharedFolderPath = ConfigurationManager.AppSettings["SharedFolderPath"];
                ValidationDbFileLocation = ConfigurationManager.AppSettings["DbFileLocation"];
                AdjustWindowWidth(ValidationDbFileLocation);
                Directory.CreateDirectory(ValidationSharedFolderPath);
                Directory.CreateDirectory(ValidationDbFileLocation);

                if (ValidationDbFileLocation.Contains("\\") && !ValidationDbFileLocation.EndsWith("\\"))
                {
                    ValidationDbFileLocation += "\\";
                }


                if (ValidationDbFileLocation.Contains("/") && !ValidationDbFileLocation.EndsWith("/"))
                {
                    ValidationDbFileLocation += "/";
                }

                DatabaseHelper.CreateDatabase("RED");
                dbHelper1 = new DatabaseHelper("RED");
                dbHelper1.CreateTable("comparison", "id INTEGER NOT NULL,wav1 VARCHAR(50) NOT NULL,wav2 VARCHAR(50) NOT NULL,form VARCHAR(20) NOT NULL," +
                    "control_center VARCHAR(20) NOT NULL,Operator VARCHAR(255),conversation1 VARCHAR,conversation2 VARCHAR,compare_table JSON,created_at VARCHAR," +
                    "processed_at double,comparison_type VARCHAR(8) NOT NULL,supervisor VARCHAR(30),status VARCHAR(9),action TEXT,filename TEXT,action_at VARCHAR,PRIMARY KEY(id)", ReOpened);
                dbHelper1.CreateTable("configurations", "configid INTEGER NOT NULL,filesbackupdays INTEGER NOT NULL,isfilecleanupactive INTEGER NOT NULL,dbbackupdays INTEGER NOT NULL,isdbcleanupactive INTEGER NOT NULL,PRIMARY KEY(configid)", ReOpened);

                objApConf = dbHelper1.GetConfigData("configurations", "filesbackupdays,isfilecleanupactive,dbbackupdays,isdbcleanupactive");

                sharefolderTextBox.Text = ConfigurationManager.AppSettings["SharedFolderPath"];
                dbLocTextBox.Text = ConfigurationManager.AppSettings["DbFileLocation"];

                if (objApConf == null)
                {
                    ddTextBox.Text = ConfigurationManager.AppSettings["AlertFilesBackupDays"];
                    FileDeleteActive = Convert.ToBoolean(Convert.ToInt16(ConfigurationManager.AppSettings["IsFilesDeletionRequired"]));
                    dcTextBox.Text = ConfigurationManager.AppSettings["DbBackupDays"];
                    DataDeleteActive = Convert.ToBoolean(Convert.ToInt16(ConfigurationManager.AppSettings["IsDataDeletionRequired"]));
                }
                else
                {
                    ddTextBox.Text = Convert.ToString(objApConf.filesbackupdays);
                    FileDeleteActive = Convert.ToBoolean(objApConf.isfilecleanupactive);
                    dcTextBox.Text = Convert.ToString(objApConf.dbbackupdays);
                    DataDeleteActive = Convert.ToBoolean(objApConf.isdbcleanupactive);
                }

                if (FileDeleteActive) tb.IsChecked = true;
                else tb.IsChecked = false;

                if (DataDeleteActive) tbData.IsChecked = true;
                else tbData.IsChecked = false;

                var selected = selControlCenter.Items.OfType<System.Windows.Controls.ComboBoxItem>().FirstOrDefault(i => i.Content.ToString() == (ConfigurationManager.AppSettings["CC"].ToUpper()).Replace(" ", ""));
                selControlCenter.SelectedItem = selected;
                if (ConfigurationManager.AppSettings["CC"].ToUpper().Trim() == "TC-SUPERVISOR")
                {
                    ddTextBox.IsEnabled = true;
                    dcTextBox.IsEnabled = true;
                    spDataDelActive.IsEnabled = true;
                    spFileDelActive.IsEnabled = true;
                }
                else
                {
                    ddTextBox.IsEnabled = false;
                    dcTextBox.IsEnabled = false;
                    spDataDelActive.IsEnabled = false;
                    spFileDelActive.IsEnabled = false;
                }

                if (ReOpened.ToUpper() == "YES")
                {
                    selControlCenter.IsEnabled = false;
                    if (ConfigurationManager.AppSettings["CC"].ToUpper().Trim() != "TC-SUPERVISOR")
                    {
                        btnSave.Visibility = Visibility.Hidden;
                        btnCancel.Visibility = Visibility.Hidden;
                    }
                }
            }
            catch (DirectoryNotFoundException ex)
            {
                Log.Error(ex.ToString());
                System.Windows.MessageBox.Show("Shared Folder Disconnected. Please connect it & restart the application.", "Shared Folder Access", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (ArgumentException ex)
            {
                Log.Error(ex.ToString());
                System.Windows.MessageBox.Show("Shared Folder Disconnected. Please connect it & restart the application.", "Shared Folder Access", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (IOException ex)
            {
                Log.Error($"Database not found. Please verify that the shared folder ({ValidationDbFileLocation + "RED.db"}) is connected. If it is connected, restart the application once the database is available. If not, reconnect the shared folder and restart the application.");
                System.Windows.MessageBox.Show($"Database not found. Please verify that the shared folder ({ValidationDbFileLocation + "RED.db"}) is connected. If it is connected, restart the application once the database is available. If not, reconnect the shared folder and restart the application.", "Shared Folder & Database Access", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (System.Exception ex)
            {
                Log.Error(ex.ToString());
            }
        }

        private void Save_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                MessageBoxResult result;
                result = MessageBox.Show(
                        "Are you sure you want save configurations? ",
                        "Confirmation",
                        MessageBoxButton.YesNo,
                        MessageBoxImage.Question);

                if (result == MessageBoxResult.Yes)
                {
                    string ControlCenter = selControlCenter.SelectedValue.ToString().Split(':')[1].Trim();
                    ApplicationConfig objAppConfig = new ApplicationConfig();
                    Configuration config = ConfigurationManager.OpenExeConfiguration(ConfigurationUserLevel.None);

                    config.AppSettings.Settings["SharedFolderPath"].Value = sharefolderTextBox.Text;
                    config.AppSettings.Settings["DbFileLocation"].Value = dbLocTextBox.Text;
                    config.AppSettings.Settings["CC"].Value = ControlCenter;
                    config.AppSettings.Settings["IsConfigSet"].Value = "1";
                    config.AppSettings.Settings["AlertFilesBackupDays"].Value = ddTextBox.Text;
                    config.AppSettings.Settings["IsFilesDeletionRequired"].Value = FileDeleteActive.ToString();
                    config.AppSettings.Settings["DbBackupDays"].Value = dcTextBox.Text;
                    config.AppSettings.Settings["IsDataDeletionRequired"].Value = DataDeleteActive.ToString();

                    objAppConfig.filesbackupdays = Convert.ToInt16(ddTextBox.Text);
                    objAppConfig.dbbackupdays = Convert.ToInt16(dcTextBox.Text);
                    objAppConfig.isfilecleanupactive = Convert.ToInt16(FileDeleteActive);
                    objAppConfig.isdbcleanupactive = Convert.ToInt16(DataDeleteActive);


                    config.Save(ConfigurationSaveMode.Modified);
                    ConfigurationManager.RefreshSection("appSettings");
                    string DbFileLocation = ConfigurationManager.AppSettings["DbFileLocation"];

                    if (ControlCenter.ToUpper().Trim() == "TC-SUPERVISOR")
                    {
                        dbHelper1.InsertConfigData("configurations", "configid,filesbackupdays,isfilecleanupactive,dbbackupdays,isdbcleanupactive", objAppConfig);
                    }

                    MessageBox.Show("Configuration saved. Please restart the application for changes to take effect.", "Saved", MessageBoxButton.OK, MessageBoxImage.Information);
                    this.Close();

                    if (Alerts != null)
                    {
                        Alerts.Close();
                        System.Windows.Application.Current.MainWindow?.Close();
                    }
                }
                else
                {
                    // Cancel action
                    MessageBox.Show("Configurations not saved.", "Info", MessageBoxButton.OK, MessageBoxImage.Information);
                }
            }
            catch (System.Exception ex)
            {
                Log.Error("Error: {0}", ex.ToString());
            }
        }

        private void Cancel_Click(object sender, RoutedEventArgs e)
        {
            this.Close();
        }

        private void tb_Checked(object sender, RoutedEventArgs e)
        {
            FileDeleteActive = true;
        }

        private void tb_Unchecked(object sender, RoutedEventArgs e)
        {
            FileDeleteActive = false;
        }

        private void tbData_Checked(object sender, RoutedEventArgs e)
        {
            DataDeleteActive = true;
        }

        private void selControlCenter_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            string selectedControlCenter = "";
            if (selControlCenter.SelectedItem is ComboBoxItem selectedItem)
            {
                selectedControlCenter = selectedItem.Content.ToString();
                if (selectedControlCenter.ToUpper().Trim() == "TC-SUPERVISOR")
                {
                    spDataDelActive.IsEnabled = true;
                    spFileDelActive.IsEnabled = true;
                }
                else
                {
                    spDataDelActive.IsEnabled = false;
                    spFileDelActive.IsEnabled = false;
                }

                if (objApConf != null)
                {
                    ddTextBox.Text = objApConf.filesbackupdays.ToString();
                    dcTextBox.Text = objApConf.dbbackupdays.ToString();
                }
            }
        }

        private void ddTextBox_LostFocus(object sender, RoutedEventArgs e)
        {
            if (int.TryParse(ddTextBox.Text, out var num))
            {
                if (num < objApConf.filesbackupdays)
                {
                    // Coerce up to min or show a message
                    ddTextBox.Text = objApConf.filesbackupdays.ToString();
                    MessageBox.Show("Please enter value greater than default value " + objApConf.filesbackupdays + " days.", "Info", MessageBoxButton.OK, MessageBoxImage.Information);
                }
                else ddTextBox.Text = num.ToString();
            }
            else
            {
                ddTextBox.Text = objApConf.filesbackupdays.ToString();
            }
        }

        private void dcTextBox_LostFocus(object sender, RoutedEventArgs e)
        {
            if (int.TryParse(dcTextBox.Text, out var num))
            {
                if (num < objApConf.dbbackupdays)
                {
                    // Coerce up to min or show a message
                    dcTextBox.Text = objApConf.dbbackupdays.ToString();
                    MessageBox.Show("Please enter value greater than default value " + objApConf.dbbackupdays + " days.", "Info", MessageBoxButton.OK, MessageBoxImage.Information);
                }
                else dcTextBox.Text = num.ToString();
            }
            else
            {
                dcTextBox.Text = objApConf.dbbackupdays.ToString();
            }
        }

        private void tbData_Unchecked(object sender, RoutedEventArgs e)
        {
            DataDeleteActive = false;
        }
        private void NumberValidationTextBox(object sender, TextCompositionEventArgs e)
        {
            Regex regex = new Regex("[^0-9]+"); // Matches non-numeric characters
            e.Handled = regex.IsMatch(e.Text);
        }
        private void TextBox_Pasting(object sender, DataObjectPastingEventArgs e)
        {
            if (e.DataObject.GetDataPresent(typeof(string)))
            {
                string text = (string)e.DataObject.GetData(typeof(string));
                if (!Regex.IsMatch(text, "^[0-9]*$"))
                {
                    e.CancelCommand();
                }
            }
            else
            {
                e.CancelCommand();
            }
        }

    }
}
