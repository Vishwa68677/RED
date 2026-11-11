using HTMLConverter;
using Microsoft.Office.Interop.Outlook;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using RED.DataAccess;
using RED.View;
using RED.ViewModel;
using Serilog;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Configuration;
using System.Data;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Media;
using System.Reflection;
using System.Text.Json;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Forms;
using System.Windows.Input;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Animation;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using Windows.UI.Xaml.Controls.Maps;
using Windows.UI.Xaml.Data;
using static RED.Model.AlertDetails;
using static RED.ViewModel.AlertViewModel;

namespace RED
{
    /// <summary>
    /// Created By: Vishwanath
    // This is the main page for all the mismatch alerts raised, it contains an alerts list to select different alert & according to that alert details
    // will be loaded into the details panel.
    /// </summary>
    public partial class Alerts1 : System.Windows.Window
    {
        private DatabaseHelper dbHelper;
        DataTable dtPopup;
        public List<AlertMainDetails> users, ResolvedAlert, PendingAlert;
        List<AlertMainDetails> details;
        List<List<object>> MismatchArray;
        private string ControlCentre = "System.Windows.Controls.ComboBoxItem: West";
        string CC = "", OtherComment = "", BackSlashDel = "\\", SourcePath = ConfigurationManager.AppSettings["SharedFolderPath"],
            SupervisorLabel = "TC-SUPERVISOR", ValidationDbFileLocation="";
        int RefreshAlerts = Convert.ToInt16(ConfigurationManager.AppSettings["RefreshAlertsSeconds"]);
        int InactivityWindow = Convert.ToInt16(ConfigurationManager.AppSettings["InactivityWindowMin"]);
        private DispatcherTimer inactivityTimer, timer;
        private bool FirstItemSelected = false;

        // This method is staring method of this window, here if we have configured Control center as "TC-supervisor" then
        // a) Control center selection is enabled for edit
        // b) Alerts list will refresh according to the "RefreshAlerts"
        // If the window is inactive for 15 mins then it will closed automatically, user has to open a new alert window by clicking on the "Open Alerts Page" from
        // taskbar tray icon.
        public Alerts1()
        {
            try
            {
                InitializeComponent();
                ValidationDbFileLocation = ConfigurationManager.AppSettings["DbFileLocation"];
                Directory.CreateDirectory(ValidationDbFileLocation);
                var assembly = Assembly.GetExecutingAssembly();
                using (Stream iconStream = assembly.GetManifestResourceStream("RED.Resources.trains_icon.ico"))
                {
                    if (iconStream != null)
                    {
                        Icon = BitmapFrame.Create(iconStream);
                    }
                    else
                    {
                        Log.Error("Failed to load embedded icon.");
                    }
                }

                DataContext = new AlertViewModel();
                CC = ConfigurationManager.AppSettings["CC"].ToUpper();

                //If Control center is configured empty then by default it will considered as "All" 
                var itemToSelect = selCCValue.Items.OfType<System.Windows.Controls.ComboBoxItem>().FirstOrDefault(i => i.Content.ToString() == CC.Trim());
                selCCValue.SelectedValue = itemToSelect;
                if (CC.ToUpper().Trim() != SupervisorLabel)
                {
                    this.Width = SystemParameters.PrimaryScreenWidth;
                    this.Height = SystemParameters.PrimaryScreenHeight - 200;
                    selCCValue.IsEnabled = false;
                }
                else
                {
                    this.WindowState = WindowState.Maximized;
                    selCCValue.IsEnabled = true;
                    // Only for supervisor enabling the auto alerts refresh for every 1 min
                    timer = new DispatcherTimer
                    {
                        Interval = TimeSpan.FromSeconds(RefreshAlerts)
                    };
                    timer.Tick += Timer_Tick;
                    timer.Start();
                }

                if (lvCurrent.Items.Count == 0)
                {
                    tabPending.IsSelected = true;
                    ShowNorecords();
                }

                inactivityTimer = new DispatcherTimer
                {
                    Interval = TimeSpan.FromMinutes(InactivityWindow) // Set timeout duration
                };
                inactivityTimer.Tick += InactivityTimer_Tick;
                inactivityTimer.Start();

                this.MouseMove += ResetTimer;
                btnHome.Focus();
            }
            catch (System.Exception ex)
            {
                Log.Error("Error: {0}", ex.ToString());
            }
        }
        private void InactivityTimer_Tick(object sender, EventArgs e)
        {
            this.Close(); // Close the window
        }
        private void ResetTimer(object sender, EventArgs e)
        {
            inactivityTimer.Stop();
            inactivityTimer.Start();
        }
        private void Timer_Tick(object sender, EventArgs e)
        {
            LoadAlertsTabData(selCCValue.SelectedItem.ToString(), "no");
            tabPending.IsSelected = true;
        }
        private System.ComponentModel.ICollectionView _collectionCurrentView, _collectionPastView;
        public void LoadAlertsTabData(string selCCValueSelectedText, string Reload)
        {
            try
            {
                if (selCCValueSelectedText.Contains(':'))
                {
                    string[] SelectedControlCentrearray = selCCValueSelectedText.Split(':');
                    selCCValueSelectedText = SelectedControlCentrearray[1].Trim();
                }

                users = dbHelper.GetAlertData("comparison", "Operator,conversation1,conversation2,created_at,compare_table,status,ifnull(supervisor,'') supervisor,wav1,wav2,form,processed_at,control_center,action,filename,action_at", selCCValueSelectedText);

                if (users != null && users.Count > 0)
                {
                    PendingAlert = users.Where(alertmaindetails => alertmaindetails.status.ToUpper() == "PENDING").OrderByDescending(x => x.created_at).ToList();
                    ResolvedAlert = users.Where(alertmaindetails => alertmaindetails.status.ToUpper() == "RESOLVED").OrderByDescending(x => x.created_at).ToList();
                    _collectionCurrentView = System.Windows.Data.CollectionViewSource.GetDefaultView(PendingAlert);
                    _collectionPastView = System.Windows.Data.CollectionViewSource.GetDefaultView(ResolvedAlert);
                }

                this.Dispatcher.Invoke(() =>
                {
                    if (lvCurrent != null)
                    {
                        if (users != null && users.Count > 0)
                        {
                            lvCurrent.ItemsSource = PendingAlert;
                            lvPast.ItemsSource = ResolvedAlert;
                            CurrentNoRecordsTextBlock.Visibility = Visibility.Collapsed;
                            PastNoRecordsTextBlock.Visibility = Visibility.Collapsed;
                            spDetails.Visibility = Visibility.Visible;
                            NoRecordsImage.Visibility = Visibility.Hidden;

                            if (Reload.ToUpper() == "NO" && lvCurrent.Items.Count > 0)
                            {
                                FirstItemSelected = true;
                                lvCurrent.SelectedIndex = 0; // Select the latest item
                            }
                        }
                        else
                        {
                            lvCurrent.ItemsSource = null;
                            lvPast.ItemsSource = null;
                            ShowNorecords();
                        }
                    }
                });
            }
            catch (System.Exception ex)
            {
                Log.Error("Error: {0}", ex.ToString());
            }
        }
        private void txtCurrentSearch_TextChanged(object sender, TextChangedEventArgs e)
        {
            string filterText = txtCurrentSearch.Text.ToLower();
            bool isEmpty = true;
            _collectionCurrentView.Filter = item =>
            {
                if (string.IsNullOrWhiteSpace(filterText))
                {
                    HideNorecords();
                    lvCurrent.SelectedIndex = 0;
                    return true;
                }

                var data = item as AlertMainDetails;
                if (data.Operator.ToLower().Contains(filterText) || data.form.ToLower().Contains(filterText) || data.created_at.ToString().Contains(filterText))
                { 
                    HideNorecords();
                    lvCurrent.SelectedIndex = 0;
                    isEmpty =false;
                }

                if (isEmpty) ShowNorecords();
                return data.Operator.ToLower().Contains(filterText) || data.form.ToLower().Contains(filterText) || data.created_at.ToString().Contains(filterText);
            };
        }
        private void txtPastSearch_TextChanged(object sender, TextChangedEventArgs e)
        {
            string filterText = txtPastSearch.Text.ToLower();
            bool isEmpty = true;
            _collectionPastView.Filter = item =>
            {
                if (string.IsNullOrWhiteSpace(filterText))
                {
                    HideNorecords();
                    lvPast.SelectedIndex = 0;
                    return true;
                }

                var data = item as AlertMainDetails;
                if(data.Operator.ToLower().Contains(filterText) || data.form.ToLower().Contains(filterText) || data.created_at.ToString().Contains(filterText))
                {
                    HideNorecords();
                    lvPast.SelectedIndex = 0;
                    isEmpty = false;
                }

                if (isEmpty) ShowNorecords();
                return data.Operator.ToLower().Contains(filterText) || data.form.ToLower().Contains(filterText) || data.created_at.ToString().Contains(filterText);
            };
        }
        public void ShowNorecords()
        {
            CurrentNoRecordsTextBlock.Visibility = Visibility.Visible;
            PastNoRecordsTextBlock.Visibility = Visibility.Visible;
            spDetails.Visibility = Visibility.Collapsed;
            btnShowError.Visibility = Visibility.Hidden;
            btnShowAll.Visibility = Visibility.Hidden;
            NoRecordsImage.Visibility = Visibility.Visible;
        }
        public void HideNorecords()
        {
            CurrentNoRecordsTextBlock.Visibility = Visibility.Hidden;
            PastNoRecordsTextBlock.Visibility = Visibility.Hidden;
            spDetails.Visibility = Visibility.Visible;
            btnShowError.Visibility = Visibility.Visible;
            btnShowAll.Visibility = Visibility.Visible;
            NoRecordsImage.Visibility = Visibility.Hidden;
        }
        private void DataGrid_AutoGeneratingColumn(object sender, System.Windows.Controls.DataGridAutoGeneratingColumnEventArgs e)
        {
            if (e.PropertyName == "Key")
            {
                e.Column.Width = new DataGridLength(150); // Set width for the 'Name' column
            }
            else if (e.PropertyName == "Speaker1")
            {
                e.Column.Width = new DataGridLength(505); // Set width for the 'Age' column
            }
            else if (e.PropertyName == "Speaker2")
            {
                e.Column.Width = new DataGridLength(505); // Set width for the 'Age' column
            }
            else
            {
                e.Column.Width = new DataGridLength(50); // Set width for the 'Age' column
            }

            if (e.PropertyType == typeof(string))
            {
                var textColumn = e.Column as DataGridTextColumn;
                if (textColumn != null)
                {
                    textColumn.ElementStyle = new Style(typeof(System.Windows.Controls.TextBlock))
                    {
                        Setters =
                {
                    new Setter(System.Windows.Controls.TextBlock.TextWrappingProperty, TextWrapping.Wrap)
                }
                    };
                }
            }
        }
        private void dgNotDet_AutoGeneratingColumn(object sender, System.Windows.Controls.DataGridAutoGeneratingColumnEventArgs e)
        {
            if (e.PropertyName == "Item_Mismatched")
            {
                e.Column.Width = new DataGridLength(100); // Set width for the 'Name' column
            }
            else if (e.PropertyName == "Train_Controller")
            {
                e.Column.Width = new DataGridLength(100); // Set width for the 'Age' column
            }
            else if (e.PropertyName == "Field_Operative")
            {
                e.Column.Width = new DataGridLength(100); // Set width for the 'Age' column
            }
            else
            {
                e.Column.Width = new DataGridLength(50); // Set width for the 'Age' column
            }

            if (e.PropertyType == typeof(string))
            {
                var textColumn = e.Column as DataGridTextColumn;
                if (textColumn != null)
                {
                    textColumn.ElementStyle = new Style(typeof(System.Windows.Controls.TextBlock))
                    {
                        Setters =
                {
                    new Setter(System.Windows.Controls.TextBlock.TextWrappingProperty, TextWrapping.Wrap)
                }
                    };
                }
            }
        }

        // This method is used to bind the "Alert details" & "Comparision" gridviews along with highlightinh the mismatch words in the "Alert details" conversations.
        // This will also bind all the labels like "Form name","Created Date","Processed Date" & "Processed duration"
        public void BindDataGrids(AlertMainDetails selectedAlert, string BindFrom)
        {
            if (selectedAlert != null)
            {
                details = getFilterData(selectedAlert, BindFrom);

                txtDate.Text = details[0].created_at.ToString();
                txtProcessedDate.Text = ((details[0].created_at).AddSeconds(Math.Round(details[0].processed_at, 0))).ToString();
                txtProcessDur.Text = details[0].processed_at.ToString();
                // Action Taken related code changes, fetching the action value to the Action textblock#VishwanathI#06/05/2026
                string ActionVal = details[0].action.ToString();
                string[] ActionValArray = ActionVal.Split(':');

                // action_at displaying code
                string ActionAt = "";
                if (details[0].action_at != null) ActionAt = details[0].action_at.ToString();
                if (ActionAt != "") txtActionAt.Text = ActionAt;
                // action_at displaying code

                if (ActionVal != "") txtAction.Text = ActionValArray[0].Trim() + "\n" + ActionValArray[1].Trim();
                if (details[0].action != "") txtComment.Text = ActionValArray[1];
                else txtComment.Text = "";

                if (CC.ToUpper().Trim() == SupervisorLabel)
                {
                    txtCCName.Text = details[0].controlcentre;
                    spCC.Visibility = Visibility.Visible;
                    if (details[0].status == "PENDING")
                    {
                        spAction.Visibility = Visibility.Collapsed;
                        spActionAt.Visibility = Visibility.Collapsed;
                    }
                    else
                    {
                        secAction.Visibility = Visibility.Collapsed;
                        txtActionScroll.Visibility = Visibility.Visible;
                        txtAction.Visibility = Visibility.Visible;
                    }
                }
                else
                {
                    if (details[0].status.ToUpper() == "PENDING")
                    {
                        secAction.Visibility = Visibility.Visible;
                        txtActionScroll.Visibility = Visibility.Collapsed;
                        txtAction.Visibility = Visibility.Collapsed;
                        spActionAt.Visibility = Visibility.Collapsed;
                    }
                    spCC.Visibility = Visibility.Collapsed;
                }

                txtFormName.Text = details[0].form.ToUpper();
                //List<MainTableData> maindataAudios = new List<MainTableData>
                //{
                //    new MainTableData {  Speaker1 = details[0].conversation1, Speaker2 = details[0].conversation2,Speaker1Audio = @"D:\\Projects\\RTIT\\AllControl Audio\\"+details[0].wav1+".wav", Speaker2Audio = @"D:\\Projects\\RTIT\\AllControl Audio\\"+details[0].wav2+".wav" }
                //};
                List<SpaekerData> maindataDetails = new List<SpaekerData>
                {
                    new SpaekerData {  Speaker1 = details[0].conversation1, Speaker2 = details[0].conversation2,Wav1="Wav File: "+details[0].wav1,Wav2="Wav File: "+details[0].wav2 }
                };
                //string.Join(" ", details[0].conversation2.Trim().Split(new char[] { ' ' }, StringSplitOptions.RemoveEmptyEntries))
                dgAlertDetails.ItemsSource = maindataDetails;
                double windowWidth = SystemParameters.PrimaryScreenWidth;
                dgAlertDetails.MaxWidth = windowWidth - 50;
                //dgAlertDetails.ScrollIntoView(dgAlertDetails.Items[0]);
                dgAlertDetails.UpdateLayout();

                // Binding Comparision table V.I#23092024
                MismatchArray = JsonConvert.DeserializeObject<List<List<object>>>(details[0].compare_table[1].ToString());
                dtPopup = new DataTable();
                dtPopup.Columns.Add("Item");
                dtPopup.Columns.Add("Conversation1");
                dtPopup.Columns.Add("Conversation2");
                dtPopup.Columns.Add("EpfConversation");
                dtPopup.Columns.Add("ProdScoreValue");
                dtPopup.Columns.Add("ProdScoreColor");
                dtPopup.Columns.Add("EpfScoreValue");
                dtPopup.Columns.Add("EpfScoreColor");

                for (int i = 0; i < MismatchArray.Count; i++)
                {
                    if (MismatchArray[i].Count > 11)
                    {
                        JArray REDScore = JArray.FromObject(MismatchArray[i][9]);
                        JArray EPFScore = JArray.FromObject(MismatchArray[i][10]);
                        List<object> newlistDet = new List<object> { MismatchArray[i][1], MismatchArray[i][2], MismatchArray[i][5], MismatchArray[i][8], REDScore.First.ToString(), REDScore.Last.ToString(), EPFScore.First.ToString(), EPFScore.Last.ToString() };
                        dtPopup.Rows.Add(newlistDet.ToArray());
                        List<List<object>> MismatchSubItems = JsonConvert.DeserializeObject<List<List<object>>>(MismatchArray[i][11].ToString());
                        if (MismatchSubItems.Count > 0)
                        {
                            for (int j = 0; j < MismatchSubItems.Count; j++)
                            {
                                JArray ProdSubItemScore = JArray.FromObject(MismatchSubItems[j][3]);
                                JArray EpfSubItemScore = JArray.FromObject(MismatchSubItems[j][4]);
                                List<object> newlistSubItem = new List<object> { "", MismatchSubItems[j][0], MismatchSubItems[j][1], MismatchSubItems[j][2], ProdSubItemScore.First.ToString(), ProdSubItemScore.Last.ToString(), EpfSubItemScore.First.ToString(), EpfSubItemScore.Last.ToString() };
                                dtPopup.Rows.Add(newlistSubItem.ToArray());
                            }
                        }
                        if (REDScore.Last.ToString() == "#FF0000" || EPFScore.Last.ToString() == "#FF0000")
                        {
                            //dgAlertDetails.ScrollIntoView(dgAlertDetails.Items[0]);
                            dgAlertDetails.UpdateLayout();

                            foreach (var item in dgAlertDetails.Items)
                            {
                                var container = dgAlertDetails.ItemContainerGenerator.ContainerFromItem(item) as DataGridRow;
                                if (container != null)
                                {
                                    var richTextBox1 = FindVisualChild<System.Windows.Controls.RichTextBox>(container, "txtSpeaker1");
                                    var richTextBox2 = FindVisualChild<System.Windows.Controls.RichTextBox>(container, "txtSpeaker2");

                                    if (richTextBox1 != null)
                                    {
                                        HighlightSubstring(Convert.ToInt16(MismatchArray[i][3]) + 1, (Convert.ToInt16(MismatchArray[i][4]) - Convert.ToInt16(MismatchArray[i][3])), richTextBox1);
                                    }

                                    if (richTextBox2 != null)
                                    {
                                        HighlightSubstring(Convert.ToInt16(MismatchArray[i][6]) + 1, (Convert.ToInt16(MismatchArray[i][7]) - Convert.ToInt16(MismatchArray[i][6])), richTextBox2);
                                    }
                                }
                            }
                        }
                    }
                    else
                    {
                        JArray REDScore = JArray.FromObject(MismatchArray[i][8]);
                        //JArray EPFScore = JArray.FromObject(MismatchArray[i][9]);
                        List<object> newlistDet = new List<object> { MismatchArray[i][1], MismatchArray[i][2], MismatchArray[i][5], "", REDScore.First.ToString(), REDScore.Last.ToString(), "", "" };
                        dtPopup.Rows.Add(newlistDet.ToArray());
                        List<List<object>> MismatchSubItems = JsonConvert.DeserializeObject<List<List<object>>>(MismatchArray[i][10].ToString());
                        if (MismatchSubItems.Count > 0)
                        {
                            for (int j = 0; j < MismatchSubItems.Count; j++)
                            {
                                JArray ProdSubItemScore = JArray.FromObject(MismatchSubItems[j][2]);
                                //JArray EpfSubItemScore = JArray.FromObject(MismatchSubItems[j][3]);
                                List<object> newlistSubItem = new List<object> { "", MismatchSubItems[j][0], MismatchSubItems[j][1], "", ProdSubItemScore.First.ToString(), ProdSubItemScore.Last.ToString(), "", "" };
                                dtPopup.Rows.Add(newlistSubItem.ToArray());
                            }
                        }
                        if (REDScore.Last.ToString() == "#FF0000")
                        {
                            //dgAlertDetails.ScrollIntoView(dgAlertDetails.Items[0]);
                            dgAlertDetails.UpdateLayout();

                            foreach (var item in dgAlertDetails.Items)
                            {
                                var container = dgAlertDetails.ItemContainerGenerator.ContainerFromItem(item) as DataGridRow;
                                if (container != null)
                                {
                                    var richTextBox1 = FindVisualChild<System.Windows.Controls.RichTextBox>(container, "txtSpeaker1");
                                    var richTextBox2 = FindVisualChild<System.Windows.Controls.RichTextBox>(container, "txtSpeaker2");

                                    if (richTextBox1 != null)
                                    {
                                        HighlightSubstring(Convert.ToInt16(MismatchArray[i][3]) + 1, (Convert.ToInt16(MismatchArray[i][4]) - Convert.ToInt16(MismatchArray[i][3])), richTextBox1);
                                    }

                                    if (richTextBox2 != null)
                                    {
                                        HighlightSubstring(Convert.ToInt16(MismatchArray[i][6]) + 1, (Convert.ToInt16(MismatchArray[i][7]) - Convert.ToInt16(MismatchArray[i][6])), richTextBox2);
                                    }
                                }
                            }
                        }
                    }
                }

                dgComparision.DataContext = dtPopup;
                this.btnShowAll.Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#706F6F"));
                this.btnShowAll.Foreground = Brushes.White;
                this.btnShowError.Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#005468"));
                this.btnShowError.Foreground = Brushes.White;
                btnShowError.Visibility = Visibility.Visible;
                btnShowAll.Visibility = Visibility.Visible;
            }
            else
            {
                if (dgAlertDetails != null)
                {
                    dgAlertDetails.ItemsSource = null;
                    dgComparision.DataContext = null;
                }
            }
        }
        public List<AlertMainDetails> getFilterData(AlertMainDetails selectedAlert, string BindFrom)
        {
            if (BindFrom.ToUpper() == "LIST")
            {
                List<AlertMainDetails> filteredUsers = users.Where(alertmaindetails => alertmaindetails.created_at == selectedAlert.created_at).ToList();
                details = filteredUsers;
            }
            else if (BindFrom.ToUpper() == "ALERT")
            {
                List<AlertMainDetails> filteredUsers = new List<AlertMainDetails>();
                filteredUsers.Add(selectedAlert);
                details = filteredUsers;
            }
            return details;
        }
        public static void HighlightSubstring(int start, int length, System.Windows.Controls.RichTextBox richTextBox)
        {
            // Get the start TextPointer
            TextPointer startPointer = richTextBox.Document.ContentStart;
            for (int i = 0; i < start; i++)
            {
                startPointer = startPointer.GetNextInsertionPosition(LogicalDirection.Forward);
            }

            // Get the end TextPointer
            TextPointer endPointer = startPointer.GetPositionAtOffset(length);

            if (startPointer != null && endPointer != null)
            { // Create a TextRange
                TextRange textRange = new TextRange(startPointer, endPointer);

                // Apply highlighting
                textRange.ApplyPropertyValue(TextElement.BackgroundProperty, "#E60D2E");
                textRange.ApplyPropertyValue(TextElement.ForegroundProperty, Brushes.White); // Optional: Change text color
            }
        }
        private void dgAlertDetails_Loaded(object sender, RoutedEventArgs e)
        {
            if (MismatchArray != null)
            {
                for (int i = 0; i < MismatchArray.Count; i++)
                {
                    JArray ProdScore = JArray.FromObject(MismatchArray[i][9]);
                    if (MismatchArray[i].Count > 11)
                    {
                        JArray EPFScore = JArray.FromObject(MismatchArray[i][10]);

                        if (ProdScore.Last.ToString() == "#FF0000" || EPFScore.Last.ToString() == "#FF0000")
                        {
                            HighlightMismatchWords(dgAlertDetails, i);
                        }
                    }
                    else
                    {
                        if (ProdScore.Last.ToString() == "#FF0000")
                        {
                            HighlightMismatchWords(dgAlertDetails, i);
                        }
                    }
                }
            }
        }
        private void HighlightMismatchWords(System.Windows.Controls.DataGrid dgAlertDetails, int i)
        {
            foreach (var item in dgAlertDetails.Items)
            {
                var container = dgAlertDetails.ItemContainerGenerator.ContainerFromItem(item) as DataGridRow;
                if (container != null)
                {
                    var richTextBox1 = FindVisualChild<System.Windows.Controls.RichTextBox>(container, "txtSpeaker1");
                    var richTextBox2 = FindVisualChild<System.Windows.Controls.RichTextBox>(container, "txtSpeaker2");

                    if (richTextBox1 != null)
                    {
                        HighlightSubstring(Convert.ToInt16(MismatchArray[i][3]) + 1, (Convert.ToInt16(MismatchArray[i][4]) - Convert.ToInt16(MismatchArray[i][3])), richTextBox1);
                    }

                    if (richTextBox2 != null)
                    {
                        HighlightSubstring(Convert.ToInt16(MismatchArray[i][6]) + 1, (Convert.ToInt16(MismatchArray[i][7]) - Convert.ToInt16(MismatchArray[i][6])), richTextBox2);
                    }
                }
            }
        }
        public void lvCurrent_SelectionChanged(object sender, System.Windows.Controls.SelectionChangedEventArgs e)
        {
            if (lvCurrent.SelectedIndex != -1 && lvCurrent.SelectedItem is AlertMainDetails selectedAlert)
            {
                BindDataGrids(selectedAlert, "list");
                expAudio.IsExpanded = true;
                expConverse.IsExpanded = true;
                MainScrollViewer.ScrollToTop();
            }
        }
        private void lvPast_SelectionChanged(object sender, System.Windows.Controls.SelectionChangedEventArgs e)
        {
            if (lvPast.SelectedIndex != -1 && lvPast.SelectedItem is AlertMainDetails selectedAlert)
            {
                BindDataGrids(selectedAlert, "list");
                expAudio.IsExpanded = true;
                expConverse.IsExpanded = true;
                MainScrollViewer.ScrollToTop();

                if (selectedAlert.filename == "")
                {
                    spAction.Visibility = Visibility.Collapsed;
                    spActionAt.Visibility = Visibility.Collapsed;
                    btnActionEdit.Visibility = Visibility.Collapsed;
                }
                else
                {
                    if (CC.ToUpper().Trim() == SupervisorLabel)
                    {
                        spAction.Visibility = Visibility.Visible;
                        spActionAt.Visibility = Visibility.Visible;
                        btnActionEdit.Visibility = Visibility.Collapsed;
                        txtActionScroll.Margin = new Thickness(0, 0, 10, 0);
                    }
                    else
                    {
                        spAction.Margin = new Thickness(0, -10, 10, 0);
                        spAction.Visibility = Visibility.Visible;
                        spActionAt.Visibility = Visibility.Visible;
                        btnActionEdit.Visibility = Visibility.Visible;
                        secAction.Visibility = Visibility.Collapsed;
                        btnActionEdit.Margin = new Thickness(0, -65, 0, 0);
                        txtActionScroll.Visibility = Visibility.Visible;
                        txtAction.Visibility = Visibility.Visible;
                    }
                }
            }
        }
        // On clicking the "Acknowledge" button this method will be executed, which will call another method to update the changed status of the respective mismatch alert.
        //private void btnResolve_Click(object sender, RoutedEventArgs e)
        //{
        //    CallResolveApi(details[0].wav1, details[0].wav2);
        //}
        private void btnRes_Click(object sender, RoutedEventArgs e)
        {
            CallResolveApi(details[0].wav1, details[0].wav2);
        }
        private void btnActionEdit_Click(object sender, RoutedEventArgs e)
        {
            secAction.Visibility = Visibility.Visible;
            secAction.Margin = new Thickness(0, 10, 60, 0);
            btnActionEdit.Margin = new Thickness(0, -38, 0, 0);
            txtActionScroll.Visibility = Visibility.Collapsed;
            txtAction.Visibility = Visibility.Collapsed;

            string[] OtherActionValue = details[0].action.Split(':');
            var itemToSelect = selAction.Items.OfType<System.Windows.Controls.ComboBoxItem>().FirstOrDefault(i => i.Content.ToString() == OtherActionValue[0].Trim());
            selAction.SelectedValue = itemToSelect;
            // Hide overlay + popup
            Overlay.Visibility = Visibility.Collapsed;
            CommentPopup.Visibility = Visibility.Collapsed;
            btnRes.Visibility = Visibility.Collapsed;
            btnSave.Visibility = Visibility.Visible;
        }
        private void btnActionSave_Click(object sender, RoutedEventArgs e)
        {
            OtherComment = txtComment.Text.Trim();
            string[] actionvalues = selAction.SelectedItem.ToString().Split(':');
            string ActionTaken = actionvalues[1].Trim() + ": " + OtherComment.Trim();
            string json = "", ActionDate = "";
            ActionDate = DateTime.Now.ToString();
            if (!selAction.SelectedItem.ToString().Contains("Select Action"))
            {
                int PastRecordIndex = lvPast.SelectedIndex;
                dbHelper.UpdateData("comparison", details[0].wav1, details[0].wav2, "RESOLVED", ActionTaken, ActionDate);
                // Alert Json file's "action" value update & moving the file from Processed to Resolved-Alerts#Vishwanath I#12052026
                string filepath = SourcePath + BackSlashDel + "Resolved-Alerts\\" + details[0].filename;
                LoadAlertsTabData(ControlCentre, "yes");
                if (lvPast.Items.Count == 0)
                {
                    ShowNorecords();
                    this.WindowState = WindowState.Minimized;
                }
                else
                {
                    HideNorecords();
                    lvPast.SelectedIndex = PastRecordIndex;
                }
                secAction.Visibility = Visibility.Collapsed;
                txtActionScroll.Visibility = Visibility.Visible;
                txtAction.Visibility = Visibility.Visible;

                // Read
                List<Model.AlertDetails.Conversation> list;

                if (File.Exists(filepath))
                {
                    using (var fs = new FileStream(
                    filepath,
                    FileMode.Open,
                    FileAccess.Read,
                    FileShare.ReadWrite))
                    {
                        var reader = new StreamReader(fs);
                        json = reader.ReadToEnd();
                    }

                    if (json.Trim().StartsWith("["))
                    {
                        // Already an array
                        list = JsonConvert.DeserializeObject<List<Model.AlertDetails.Conversation>>(json);
                    }
                    else
                    {
                        // Single object → convert to list
                        var single = JsonConvert.DeserializeObject<Model.AlertDetails.Conversation>(json);
                        list = new List<Model.AlertDetails.Conversation> { single };
                    }
                }
                else
                {
                    list = new List<Model.AlertDetails.Conversation>();
                }
                // Modify
                list[0].action = ActionTaken;
                list[0].action_at = ActionDate;

                // Serialize
                string updatedJson = JsonConvert.SerializeObject(list[0], Formatting.Indented);
                // Debug check (important)
                Console.WriteLine(updatedJson);
                // Write
                File.WriteAllText(filepath, updatedJson);
                // Hide overlay + popup
                Overlay.Visibility = Visibility.Collapsed;
                CommentPopup.Visibility = Visibility.Collapsed;
                btnActionEdit.Margin = new Thickness(0, -65, 0, 0);
                txtCurrentSearch.Text = "";
                txtPastSearch.Text = "";
            }
            else AutoClosingMessageBox.Show("Please select any other action.", "Error", 2000);
        }
        private void CallResolveApi(string wav1, string wav2)
        {
            try
            {
                OtherComment = txtComment.Text.Trim();
                string[] actionvalues = selAction.SelectedItem.ToString().Split(':');
                string ActionTaken = actionvalues[1] + ":" + OtherComment, json = "", ActionDate = "";
                ActionDate = DateTime.Now.ToString();

                if (!selAction.SelectedItem.ToString().Contains("Select Action"))
                {
                    int CurrentRecordIndex = lvCurrent.SelectedIndex;
                    dbHelper.UpdateData("comparison", wav1, wav2, "RESOLVED", ActionTaken, ActionDate);

                    // Alert Json file's "action" value update & moving the file from Processed to Resolved-Alerts#Vishwanath I#12052026
                    string filepath = SourcePath + BackSlashDel + "Processed\\" + CC + BackSlashDel + details[0].filename;
                    // Read
                    List<Model.AlertDetails.Conversation> list;

                    if (File.Exists(filepath))
                    {
                        //var json = File.ReadAllText(filepath);
                        using (var fs = new FileStream(
                filepath,
                FileMode.Open,
                FileAccess.Read,
                FileShare.ReadWrite))
                        {
                            var reader = new StreamReader(fs);
                            json = reader.ReadToEnd();
                        }

                        if (json.Trim().StartsWith("["))
                        {
                            // Already an array
                            list = JsonConvert.DeserializeObject<List<Model.AlertDetails.Conversation>>(json);
                        }
                        else
                        {
                            // Single object → convert to list
                            var single = JsonConvert.DeserializeObject<Model.AlertDetails.Conversation>(json);
                            list = new List<Model.AlertDetails.Conversation> { single };
                        }
                    }
                    else
                    {
                        list = new List<Model.AlertDetails.Conversation>();
                    }
                    // Modify
                    list[0].action = ActionTaken;
                    list[0].action_at = ActionDate;

                    // Serialize
                    string updatedJson = JsonConvert.SerializeObject(list[0], Formatting.Indented);
                    // Debug check (important)
                    Console.WriteLine(updatedJson);
                    // Write
                    File.WriteAllText(filepath, updatedJson);

                    if (File.Exists(SourcePath + BackSlashDel + "Resolved-Alerts\\" + BackSlashDel + details[0].filename))
                    {
                        File.Delete(SourcePath + BackSlashDel + "Resolved-Alerts\\" + BackSlashDel + details[0].filename);
                    }

                    File.Move(SourcePath + BackSlashDel + "Processed\\" + CC + BackSlashDel + details[0].filename, SourcePath + BackSlashDel + "Resolved-Alerts\\" + BackSlashDel + details[0].filename);
                    Log.Information("{0} Resolved alert with Action taken value is saved in Resolved-Alerts folder and updated in the db.", details[0].filename);

                    LoadAlertsTabData(ControlCentre, "yes");
                    if (lvCurrent.Items.Count == 0)
                    {
                        ShowNorecords();
                        this.WindowState = WindowState.Minimized;
                    }
                    else
                    {
                        HideNorecords();
                        lvCurrent.SelectedIndex = CurrentRecordIndex;
                    }
                    selAction.SelectedIndex = 0;

                    Overlay.Visibility = Visibility.Collapsed;
                    CommentPopup.Visibility = Visibility.Collapsed;
                    txtCurrentSearch.Text = "";
                    txtPastSearch.Text = "";
                    AutoClosingMessageBox.Show("Alert acknowledged successfully.", "Success", 1000);
                    Log.Information("Alert Resolved: Wav1 name={0} & Wav2 name={1}", wav1, wav2);
                }
                else AutoClosingMessageBox.Show("Please select any other action.", "Error", 2000);
            }
            catch (System.Exception ex)
            {
                AutoClosingMessageBox.Show("Alert not resolved", "Error", 1000);
                Log.Error("Resolve method Error: {0}", ex.ToString());
            }
        }
        private void selCCValue_SelectionChanged(object sender, System.Windows.Controls.SelectionChangedEventArgs e)
        {
            try
            {
                DatabaseHelper.CreateDatabase("RED");
                dbHelper = new DatabaseHelper("RED");
                dbHelper.CreateTable("comparison", "id INTEGER NOT NULL,wav1 VARCHAR(50) NOT NULL,wav2 VARCHAR(50) NOT NULL,form VARCHAR(20) NOT NULL," +
                        "control_center VARCHAR(20) NOT NULL,Operator VARCHAR(255),conversation1 VARCHAR,conversation2 VARCHAR,compare_table JSON,created_at VARCHAR," +
                        "processed_at double,comparison_type VARCHAR(8) NOT NULL,supervisor VARCHAR(30),status VARCHAR(9),action TEXT,filename TEXT,action_at VARCHAR,PRIMARY KEY(id)", "yes");
                dbHelper.CreateTable("configurations", "configid INTEGER NOT NULL,filesbackupdays INTEGER NOT NULL,isfilecleanupactive INTEGER NOT NULL,dbbackupdays INTEGER NOT NULL,isdbcleanupactive INTEGER NOT NULL,PRIMARY KEY(configid)", "yes");
                txtCurrentSearch.Text = "";
                txtPastSearch.Text = "";
                LoadAlertsTabData(this.selCCValue.SelectedItem.ToString(), "no");
                ControlCentre = this.selCCValue.SelectedItem.ToString();
                if (lvCurrent != null)
                {
                    if (lvCurrent.Items.Count > 0)
                    {
                        tabPending.IsSelected = true;
                        //lvCurrent_SelectionChanged(lvCurrent, new SelectionChangedEventArgs(
                        //    System.Windows.Controls.ComboBox.SelectionChangedEvent,
                        //    new List<object>(),
                        //    new List<object> { lvCurrent.SelectedItem }));
                    }
                    else
                    {
                        tabPending.IsSelected = true;
                        ShowNorecords();
                    }
                }
            }
            catch (System.Exception ex)
            {
                Log.Error("Error: {0} {1}", ex.ToString(), this.selCCValue.SelectedItem.ToString().Trim());
            }
        }
        private void btnShowError_Click(object sender, RoutedEventArgs e)
        {
            DataView dataView = dtPopup.DefaultView;
            dataView.RowFilter = "ProdScoreColor = '#FF0000' or EpfScoreColor = '#FF0000'";
            this.btnShowError.Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#E60D2E"));
            this.btnShowError.Foreground = Brushes.White;
            this.btnShowAll.Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#005468"));
            this.btnShowAll.Foreground = Brushes.White;
            dgComparision.DataContext = dataView;
            MainScrollViewer.ScrollToBottom();
        }
        private void btnShowAll_Click(object sender, RoutedEventArgs e)
        {
            DataView dataView = dtPopup.DefaultView;
            dataView.RowFilter = "";
            this.btnShowAll.Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#706F6F"));
            this.btnShowAll.Foreground = Brushes.White;
            this.btnShowError.Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#005468"));
            this.btnShowError.Foreground = Brushes.White;
            dgComparision.DataContext = dataView;
            MainScrollViewer.ScrollToBottom();

        }
        private void btnSettings_Click(object sender, RoutedEventArgs e)
        {
            ConfigEditWindow _config = new ConfigEditWindow(this);
            _config.Show();
        }
        private void btnHome_Click(object sender, RoutedEventArgs e)
        {
            AlertsWindow.Visibility = Visibility.Visible;
            CloseAllSimilarWindows<ConfigEditWindow>();
        }

        private void tbCurrentnPastAlerts_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (!(e.Source is System.Windows.Controls.TabControl tabControl))
                return;

            if (tabControl.SelectedItem is TabItem selectedTab)
            {
                switch (selectedTab.Name)
                {
                    case "tabPending":
                        AlertMainDetails objAlert = null;
                        if (lvCurrent.Items.Count > 0) // Check if there are items in the ListView
                        {
                            if (!FirstItemSelected)
                            {
                                lvCurrent.SelectedIndex = -1;
                                lvCurrent.SelectedIndex = 0; // Select the first
                                                             // AlertMainDetails objAlert = (AlertMainDetails)lvCurrent.SelectedItem;                             //BindDataGrids(objAlert, "list"); 
                            }
                            objAlert = (AlertMainDetails)lvCurrent.SelectedItem;
                            HideNorecords();
                            expAudio.IsExpanded = true;
                            expConverse.IsExpanded = true;

                            btnActionEdit.Visibility = Visibility.Collapsed;
                            var itemToSelect = selAction.Items.OfType<System.Windows.Controls.ComboBoxItem>().FirstOrDefault(i => i.Content.ToString() == "Select Action");
                            selAction.SelectedValue = itemToSelect;
                            btnRes.Visibility = Visibility.Visible;
                            btnSave.Visibility = Visibility.Collapsed;

                            if (CC.ToUpper().Trim() == SupervisorLabel)
                            {
                                spAction.Visibility = Visibility.Collapsed;
                                spActionAt.Visibility = Visibility.Collapsed;
                            }
                            else
                            {
                                secAction.Visibility = Visibility.Visible;
                                txtActionScroll.Visibility = Visibility.Collapsed;
                                txtAction.Visibility = Visibility.Collapsed;
                                btnActionEdit.Visibility = Visibility.Collapsed;
                                spAction.Visibility = Visibility.Visible;
                            }
                        }
                        else
                        {
                            ShowNorecords();
                        }
                        lvCurrent.ScrollIntoView(objAlert);
                        break;

                    case "tabAcknowledged":
                        objAlert = null;
                        if (lvPast.Items.Count > 0) // Check if there are items in the ListView
                        {
                            lvPast.SelectedIndex = -1;
                            lvPast.SelectedIndex = 0; // Select the first item
                            FirstItemSelected = false;
                            objAlert = (AlertMainDetails)lvPast.SelectedItem;
                            //BindDataGrids(objAlert, "list");
                            HideNorecords();
                            expAudio.IsExpanded = true;
                            expConverse.IsExpanded = true;

                            if (CC.ToUpper().Trim() == SupervisorLabel)
                            {
                                spAction.Visibility = Visibility.Visible;
                                spActionAt.Visibility = Visibility.Visible;
                                btnActionEdit.Visibility = Visibility.Collapsed;
                                txtActionScroll.Margin = new Thickness(0, 0, 10, 0);
                            }
                            else
                            {
                                if (objAlert != null)
                                {
                                    if (objAlert.filename != "")
                                    {
                                        secAction.Visibility = Visibility.Collapsed;
                                        txtActionScroll.Visibility = Visibility.Visible;
                                        txtAction.Visibility = Visibility.Visible;
                                        btnActionEdit.Visibility = Visibility.Visible;
                                        spActionAt.Visibility = Visibility.Visible;
                                    }
                                    else
                                    {
                                        spAction.Visibility = Visibility.Collapsed;
                                        spActionAt.Visibility = Visibility.Collapsed;
                                    }
                                }
                            }
                            btnActionEdit.Margin = new Thickness(0, -65, 0, 0);
                        }
                        else
                        {
                            ShowNorecords();
                        }
                        lvPast.ScrollIntoView(objAlert);
                        break;
                }
            }
        }

        private void btnConfig_Click(object sender, RoutedEventArgs e)
        {
            CloseAllSimilarWindows<ConfigEditWindow>();
            ConfigEditWindow _config = new ConfigEditWindow(this);
            _config.Owner = this;
            _config.Show();
            btnHome.Focus();
        }

        private void Window_Loaded(object sender, RoutedEventArgs e)
        {
            MainScrollViewer.ScrollToTop();
        }

        // Helper method to find a child of a specific type
        // Updated helper method to find a child by name
        private T FindVisualChild<T>(DependencyObject parent, string childName) where T : DependencyObject
        {
            for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
            {
                var child = VisualTreeHelper.GetChild(parent, i);
                if (child is T typedChild && (child as FrameworkElement)?.Name == childName)
                {
                    return typedChild;
                }
                var childOfChild = FindVisualChild<T>(child, childName);
                if (childOfChild != null)
                {
                    return childOfChild;
                }
            }
            return null;
        }
        //private void selAction_SelectionChanged(object sender, SelectionChangedEventArgs e)
        //{
        //    if (selAction.SelectedItem is ComboBoxItem selectedItem)
        //    {
        //        string value = selectedItem.Content.ToString();
        //        if (value.Trim() != "Select Action")
        //        {
        //            // Show overlay + popup
        //            Overlay.Visibility = Visibility.Visible;
        //            CommentPopup.Visibility = Visibility.Visible;
        //        }
        //    }
        //}
        private void selAction_DropDownClosed(object sender, EventArgs e)
        {
            if (selAction.SelectedItem is ComboBoxItem selectedItem)
            {
                string value = selectedItem.Content.ToString();
                if (value.Trim() != "Select Action")
                {
                    // Show overlay + popup
                    Overlay.Visibility = Visibility.Visible;
                    CommentPopup.Visibility = Visibility.Visible;
                }
            }
        }
        // Stop timer when window closes to avoid leaks
        protected override void OnClosed(EventArgs e)
        {
            if (CC.ToUpper().Trim() == SupervisorLabel)
            {
                timer.Stop();
                timer.Tick -= Timer_Tick;
            }

            inactivityTimer.Stop();
            inactivityTimer.Tick -= InactivityTimer_Tick;
            base.OnClosed(e);
        }
        public void CloseAllSimilarWindows<T>() where T : Window
        {
            foreach (var window in System.Windows.Application.Current.Windows.OfType<T>().ToList())
            {
                window.Close();
            }
        }
        private void ClosePopup_Click(object sender, RoutedEventArgs e)
        {
            // Hide overlay + popup
            Overlay.Visibility = Visibility.Collapsed;
            CommentPopup.Visibility = Visibility.Collapsed;
            var itemToSelect = selAction.Items.OfType<System.Windows.Controls.ComboBoxItem>().FirstOrDefault(i => i.Content.ToString() == "Select Action");
            selAction.SelectedValue = itemToSelect;
        }

    }
    public class AlertItem
    {
        public string form { get; set; }
        public string Operator { get; set; }
        public System.DateTime created_at { get; set; }
        public bool IsSelected { get; set; } // For ListViewItem selection
    }
    public class AudioDetailsItem
    {
        public string Speaker1 { get; set; }
        public string Wav1 { get; set; }
        public string Speaker2 { get; set; }
        public string Wav2 { get; set; }
    }
    public class ComparisonItem
    {
        public string Item { get; set; }
        public string Conversation1 { get; set; }
        public string Conversation2 { get; set; }
        public int ProdScoreValue { get; set; }
        public string ProdScoreColor { get; set; } // To bind to the color
    }
    public class HtmlRichTextBoxBehavior : DependencyObject
    {
        public static readonly DependencyProperty TextProperty =
            DependencyProperty.RegisterAttached("Text", typeof(string), typeof(HtmlRichTextBoxBehavior), new UIPropertyMetadata(null, OnValueChanged));

        public static string GetText(System.Windows.Controls.RichTextBox o) => (string)o.GetValue(TextProperty);

        public static void SetText(System.Windows.Controls.RichTextBox o, string value) => o.SetValue(TextProperty, value);

        private static void OnValueChanged(DependencyObject dependencyObject, DependencyPropertyChangedEventArgs e)
        {
            var richTextBox = (System.Windows.Controls.RichTextBox)dependencyObject;
            var text = (e.NewValue ?? string.Empty).ToString();
            var xaml = HtmlToXamlConverter.ConvertHtmlToXaml(text, true);
            var flowDocument = XamlReader.Parse(xaml) as FlowDocument;
            richTextBox.Document = flowDocument;
        }
        private static IEnumerable<DependencyObject> GetVisualChildren(DependencyObject root)
        {
            foreach (var child in LogicalTreeHelper.GetChildren(root).OfType<DependencyObject>())
            {
                yield return child;
                foreach (var descendants in GetVisualChildren(child)) yield return descendants;
            }
        }

        private static void HyperlinkNavigate(object sender,
         System.Windows.Navigation.RequestNavigateEventArgs e)
        {
            Process.Start(new ProcessStartInfo(e.Uri.AbsoluteUri));
            e.Handled = true;
        }
    }
}