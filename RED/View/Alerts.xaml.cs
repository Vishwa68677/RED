using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using System;
using System.Windows.Forms;
using System.Collections.Generic;
using System.Windows.Markup;
using System.Data;
using Newtonsoft.Json;
using static RED.ViewModel.AlertViewModel;
using System.Linq;
using System.Windows.Documents;
using Newtonsoft.Json.Linq;
using HTMLConverter;
using System.IO;
using RED.ViewModel;
using System.Configuration;
using System.Text.Json;
using System.Windows.Media;
using System.Diagnostics;
using System.Media;
using System.Windows.Media.Animation;
using RED.DataAccess;
using System.Reflection;
using static RED.Model.AlertDetails;
using System.Windows.Media.Imaging;
using RED.View;
using Serilog;

namespace RED
{
    /// <summary>
    /// Created By: Vishwanath
    // This is the main page for all the mismatch alerts raised, it contains an alerts list to select different alert & according to that alert details
    // will be loaded into the details panel.
    /// </summary>
    public partial class Alerts : System.Windows.Window
    {
        private DatabaseHelper dbHelper;
        DataTable dtPopup;
        public List<AlertMainDetails> users, ResolvedAlert, PendingAlert;
        List<AlertMainDetails> details;
        List<List<object>> MismatchArray;
        private string ControlCentre = "System.Windows.Controls.ComboBoxItem: West";
        string CC = "";
        int RefreshAlerts = Convert.ToInt16(ConfigurationManager.AppSettings["RefreshAlertsSeconds"]);
        int InactivityWindow = Convert.ToInt16(ConfigurationManager.AppSettings["InactivityWindowMin"]);
        private DispatcherTimer inactivityTimer, timer;

        // This method is staring method of this window, here if we have configured Control center as "TC-supervisor" then
        // a) Control center selection is enabled for edit
        // b) Alerts list will refresh according to the "RefreshAlerts"
        // If the window is inactive for 15 mins then it will closed automatically, user has to open a new alert window by clicking on the "Open Alerts Page" from
        // taskbar tray icon.
        public Alerts()
        {
            try
            {
                InitializeComponent();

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

                this.Width = SystemParameters.PrimaryScreenWidth - 100;
                this.Height = SystemParameters.PrimaryScreenHeight - 200;
                DataContext = new AlertViewModel();
                CC = ConfigurationManager.AppSettings["CC"];
                //If Control center is configured empty then by default it will considered as "All" 
                if (CC.ToUpper().Trim() != "TC-SUPERVISOR")
                {
                    // Assuming you have a ComboBoxItem object
                    var itemToSelect = selCCValue.Items.OfType<System.Windows.Controls.ComboBoxItem>().FirstOrDefault(i => i.Content.ToString() == CC.Trim());
                    selCCValue.SelectedValue = itemToSelect;
                    selCCValue.IsEnabled = false;
                }
                LoadAlertsTabData(CC);
                if (lvCurrent.Items.Count == 0)
                {
                    tabPending.IsSelected = true;
                    ShowNorecords();
                }
                // Only for supervisor enabling the auto alerts refresh for every 1 min
                if (CC.ToUpper().Trim() == "TC-SUPERVISOR")
                {
                    timer = new DispatcherTimer
                    {
                        Interval = TimeSpan.FromSeconds(RefreshAlerts)
                    };
                    timer.Tick += Timer_Tick;
                    timer.Start();
                }

                inactivityTimer = new DispatcherTimer
                {
                    Interval = TimeSpan.FromMinutes(InactivityWindow) // Set timeout duration
                };
                inactivityTimer.Tick += InactivityTimer_Tick;
                inactivityTimer.Start();

                this.MouseLeftButtonUp += ResetTimer;

            }
            catch (Exception ex)
            {
                Log.Error("Error: {0}",ex.ToString());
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
        //private void timerReset(object sender, EventArgs e)
        //{
        //    timer.Stop();
        //    timer.Start();
        //}
        private void Timer_Tick(object sender, EventArgs e)
        {
            LoadAlertsTabData(selCCValue.SelectedItem.ToString());
            tabPending.IsSelected = true;
        }
        public void LoadAlertsTabData(string selCCValueSelectedText)
        {
            try
            {
                if (selCCValueSelectedText.Contains(':'))
                {
                    string[] SelectedControlCentrearray = selCCValueSelectedText.Split(':');
                    selCCValueSelectedText = SelectedControlCentrearray[1].Trim();
                }

                users = dbHelper.GetAlertData("comparison", "Operator,conversation1,conversation2,created_at,compare_table,status,ifnull(supervisor,'') supervisor,wav1,wav2,form,processed_at,control_center", selCCValueSelectedText);
                this.Dispatcher.Invoke(() =>
                {
                    if (lvCurrent != null)
                    {
                        if (users != null && users.Count > 0)
                        {
                            PendingAlert = users.Where(alertmaindetails => alertmaindetails.status.ToUpper() == "PENDING").OrderByDescending(x => x.created_at).ToList();
                            ResolvedAlert = users.Where(alertmaindetails => alertmaindetails.status.ToUpper() == "RESOLVED").OrderByDescending(x => x.created_at).ToList();
                            lvCurrent.ItemsSource = PendingAlert;
                            lvPast.ItemsSource = ResolvedAlert;
                            CurrentNoRecordsTextBlock.Visibility = Visibility.Collapsed;
                            PastNoRecordsTextBlock.Visibility = Visibility.Collapsed;
                            spDetails.Visibility = Visibility.Visible;
                            NoRecordsImage.Visibility = Visibility.Hidden;

                            if (lvCurrent.Items.Count > 0) // Check if there are items in the ListView
                            {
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
            catch (Exception ex)
            {
                Log.Error("Error: {0}", ex.ToString());
            }
        }
        public void ShowNorecords()
        {
            CurrentNoRecordsTextBlock.Visibility = Visibility.Visible;
            PastNoRecordsTextBlock.Visibility = Visibility.Visible;
            spDetails.Visibility = Visibility.Collapsed;
            btnResolve.Visibility = Visibility.Hidden;
            btnShowError.Visibility = Visibility.Hidden;
            btnShowAll.Visibility = Visibility.Hidden;
            NoRecordsImage.Visibility = Visibility.Visible;
        }
        public void HideNorecords(bool IsResolveVisible)
        {
            CurrentNoRecordsTextBlock.Visibility = Visibility.Hidden;
            PastNoRecordsTextBlock.Visibility = Visibility.Hidden;
            spDetails.Visibility = Visibility.Visible;

            if (IsResolveVisible)
            {
                if (CC.ToUpper().Trim() != "TC-SUPERVISOR") btnResolve.Visibility = Visibility.Visible;
                else btnResolve.Visibility = Visibility.Hidden;
            }
            else btnResolve.Visibility = Visibility.Hidden;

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

                txtDate.Text = details[0].created_at.ToString();
                txtProcessedDate.Text = ((details[0].created_at).AddSeconds(Math.Round(details[0].processed_at, 0))).ToString();
                txtProcessDur.Text = details[0].processed_at.ToString();
                if (CC.ToUpper().Trim() == "TC-SUPERVISOR")
                {
                    txtCCName.Text = details[0].controlcentre;
                    txtCCName.Visibility = Visibility.Visible;
                    txtCC.Visibility = Visibility.Visible;
                }
                else
                {
                    txtCCName.Visibility = Visibility.Hidden;
                    txtCC.Visibility = Visibility.Hidden;
                }

                txtFormName.Text = details[0].form.ToUpper();
                List<MainTableData> maindataAudios = new List<MainTableData>
                {
                    new MainTableData {  Speaker1 = details[0].conversation1, Speaker2 = details[0].conversation2,Speaker1Audio = @"D:\\Projects\\RTIT\\AllControl Audio\\"+details[0].wav1+".wav", Speaker2Audio = @"D:\\Projects\\RTIT\\AllControl Audio\\"+details[0].wav2+".wav" }
                };
                List<SpaekerData> maindataDetails = new List<SpaekerData>
                {
                    new SpaekerData {  Speaker1 = details[0].conversation1, Speaker2 = details[0].conversation2,Wav1="Wav File: "+details[0].wav1,Wav2="Wav File: "+details[0].wav2 }
                };
                //string.Join(" ", details[0].conversation2.Trim().Split(new char[] { ' ' }, StringSplitOptions.RemoveEmptyEntries))
                dgAlertDetails.ItemsSource = maindataDetails;
                double windowWidth = SystemParameters.PrimaryScreenWidth;
                dgAlertDetails.MaxWidth = windowWidth - 50;
                dgAlertDetails.ScrollIntoView(dgAlertDetails.Items[0]);
                dgAlertDetails.UpdateLayout();

                if (details[0].status.ToUpper() == "RESOLVED") btnResolve.Visibility = Visibility.Hidden;
                else
                {
                    if (CC.ToUpper().Trim() != "TC-SUPERVISOR") btnResolve.Visibility = Visibility.Visible;
                    else btnResolve.Visibility = Visibility.Hidden;
                }
                // Binding Comparision table V.I#23092024
                var options = new JsonSerializerOptions
                {
                    PropertyNameCaseInsensitive = true
                };
                MismatchArray = JsonConvert.DeserializeObject<List<List<object>>>(details[0].compare_table[1].ToString());
                dtPopup = new DataTable();
                dtPopup.Columns.Add("Item");
                dtPopup.Columns.Add("Conversation1");
                dtPopup.Columns.Add("Conversation2");
                dtPopup.Columns.Add("TrainScoreValue");
                dtPopup.Columns.Add("TrainScoreColor");
                dtPopup.Columns.Add("ProdScoreValue");
                dtPopup.Columns.Add("ProdScoreColor");

                for (int i = 0; i < MismatchArray.Count; i++)
                {
                    JArray TrainScore = JArray.FromObject(MismatchArray[i][8]);
                    JArray ProdScore = JArray.FromObject(MismatchArray[i][9]);
                    List<object> newlistDet = new List<object> { MismatchArray[i][1], MismatchArray[i][2], MismatchArray[i][5], TrainScore.First.ToString(), TrainScore.Last.ToString(), ProdScore.First.ToString(), ProdScore.Last.ToString() };
                    dtPopup.Rows.Add(newlistDet.ToArray());
                    List<List<object>> MismatchSubItems = JsonConvert.DeserializeObject<List<List<object>>>(MismatchArray[i][10].ToString());
                    if (MismatchSubItems.Count > 0)
                    {
                        for (int j = 0; j < MismatchSubItems.Count; j++)
                        {
                            JArray TrainSubItemScore = JArray.FromObject(MismatchSubItems[j][2]);
                            JArray ProdSubItemScore = JArray.FromObject(MismatchSubItems[j][3]);
                            List<object> newlistSubItem = new List<object> { "", MismatchSubItems[j][0], MismatchSubItems[j][1], TrainSubItemScore.First.ToString(), TrainSubItemScore.Last.ToString(), ProdSubItemScore.First.ToString(), ProdSubItemScore.Last.ToString() };
                            dtPopup.Rows.Add(newlistSubItem.ToArray());
                        }
                    }
                    if (ProdScore.Last.ToString() == "#FF0000")
                    {
                        dgAlertDetails.ScrollIntoView(dgAlertDetails.Items[0]);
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

                dgComparision.DataContext = dtPopup;
                this.btnShowAll.Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#706F6F"));
                this.btnShowAll.Foreground = Brushes.White;
                this.btnShowError.Background = Brushes.Transparent;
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
        public void HighlightSubstring(int start, int length, System.Windows.Controls.RichTextBox richTextBox)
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

        public void HighlightText(System.Windows.Controls.RichTextBox rtb, string textToHighlight)
        {
            TextRange searchRange = new TextRange(rtb.Document.ContentStart, rtb.Document.ContentEnd);
            string docText = searchRange.Text;

            int offset = docText.IndexOf(textToHighlight);
            if (offset < 0) return;

            // Find the exact TextPointers
            TextPointer start = GetTextPointerAtOffset(rtb.Document.ContentStart, offset);
            TextPointer end = GetTextPointerAtOffset(start, textToHighlight.Length);

            if (start != null && end != null)
            {
                // Remove the plain text first
                var range = new TextRange(start, end);
                range.Text = "";

                // Create the "Pill" UI Element
                Border highlightBorder = new Border
                {
                    Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#4A3B4E")), // Darker purple
                    BorderBrush = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#E58B8B")), // Light pink border
                    BorderThickness = new Thickness(1),
                    CornerRadius = new CornerRadius(4),
                    Padding = new Thickness(4, 0, 4, 0),
                    Child = new TextBlock
                    {
                        Text = textToHighlight,
                        Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#F8D7DA")),
                        VerticalAlignment = VerticalAlignment.Center
                    }
                };

                // Insert the border into the RichTextBox flow
                new InlineUIContainer(highlightBorder, start);
            }
        }

        private TextPointer GetTextPointerAtOffset(TextPointer start, int offset)
        {
            TextPointer ret = start;
            int i = 0;
            while (i < offset && ret != null)
            {
                if (ret.GetPointerContext(LogicalDirection.Forward) == TextPointerContext.Text)
                {
                    int len = ret.GetTextRunLength(LogicalDirection.Forward);
                    if (i + len > offset)
                    {
                        ret = ret.GetPositionAtOffset(offset - i);
                        break;
                    }
                    i += len;
                }
                ret = ret.GetNextContextPosition(LogicalDirection.Forward);
            }
            return ret;
        }
        private void dgAlertDetails_Loaded(object sender, RoutedEventArgs e)
        {
            if (MismatchArray != null)
            {
                for (int i = 0; i < MismatchArray.Count; i++)
                {
                    JArray ProdScore = JArray.FromObject(MismatchArray[i][9]);

                    if (ProdScore.Last.ToString() == "#FF0000")
                    {
                        HighlightMismatchWords(dgAlertDetails, i);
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
                        //HighlightText(richTextBox1, Convert.ToString(MismatchArray[i][2]));
                    }

                    if (richTextBox2 != null)
                    {
                        HighlightSubstring(Convert.ToInt16(MismatchArray[i][6]) + 1, (Convert.ToInt16(MismatchArray[i][7]) - Convert.ToInt16(MismatchArray[i][6])), richTextBox2);
                        //HighlightText(richTextBox2, Convert.ToString(MismatchArray[i][5]));
                    }
                }
            }
        }
        public void lvCurrent_SelectionChanged(object sender, System.Windows.Controls.SelectionChangedEventArgs e)
        {
            if (lvCurrent.SelectedItem is AlertMainDetails selectedAlert)
            {
                BindDataGrids(selectedAlert, "list");
            }
        }
        private void lvPast_SelectionChanged(object sender, System.Windows.Controls.SelectionChangedEventArgs e)
        {
            if (lvPast.SelectedItem is AlertMainDetails selectedAlert)
            {
                BindDataGrids(selectedAlert, "list");
            }
        }
        // On clicking the "Acknowledge" button this method will be executed, which will call another method to update the changed status of the respective mismatch alert.
        private void btnResolve_Click(object sender, RoutedEventArgs e)
        {
            CallResolveApiAsync(details[0].wav1, details[0].wav2);
        }
        private void CallResolveApiAsync(string wav1, string wav2)
        {
            try
            {
                int CurrentRecordIndex = lvCurrent.SelectedIndex;
                dbHelper.UpdateData("comparison", wav1, wav2, "RESOLVED");
                LoadAlertsTabData(ControlCentre);
                if (lvCurrent.Items.Count == 0)
                {
                    ShowNorecords();
                    this.WindowState = WindowState.Minimized;
                }
                else
                {
                    HideNorecords(true);
                    lvCurrent.SelectedIndex = CurrentRecordIndex;
                }
                Log.Information("Alert Resolved: Wav1 name={0} & Wav2 name={1}", wav1,wav2);
            }
            catch (Exception ex)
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
                        "processed_at double,comparison_type VARCHAR(8) NOT NULL,supervisor VARCHAR(30),status VARCHAR(9),PRIMARY KEY(id)");
                dbHelper.CreateTable("configurations", "configid INTEGER NOT NULL,filesbackupdays INTEGER NOT NULL,isfilecleanupactive INTEGER NOT NULL,dbbackupdays INTEGER NOT NULL,isdbcleanupactive INTEGER NOT NULL,PRIMARY KEY(configid)");
                LoadAlertsTabData(this.selCCValue.SelectedItem.ToString());
                ControlCentre = this.selCCValue.SelectedItem.ToString();
                if (lvCurrent != null)
                {
                    if (lvCurrent.Items.Count > 0)
                    {
                        tabPending.IsSelected = true;
                        lvCurrent_SelectionChanged(lvCurrent, new SelectionChangedEventArgs(
                            System.Windows.Controls.ComboBox.SelectionChangedEvent,
                            new List<object>(),
                            new List<object> { lvCurrent.SelectedItem }));
                    }
                    else
                    {
                        tabPending.IsSelected = true;
                        ShowNorecords();
                    }
                }
            }
            catch (Exception ex)
            {
                Log.Error("Error: {0} {1}",ex.ToString(),this.selCCValue.SelectedItem.ToString().Trim());
            }
        }
        private void btnShowError_Click(object sender, RoutedEventArgs e)
        {
            DataView dataView = dtPopup.DefaultView;
            dataView.RowFilter = "ProdScoreColor = '#FF0000'";
            this.btnShowError.Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#E60D2E"));
            this.btnShowError.Foreground = Brushes.White;
            this.btnShowAll.Background = Brushes.Transparent;
            this.btnShowAll.Foreground = Brushes.White;
            dgComparision.DataContext = dataView;
        }
        private void btnShowAll_Click(object sender, RoutedEventArgs e)
        {
            DataView dataView = dtPopup.DefaultView;
            dataView.RowFilter = "";
            this.btnShowAll.Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#706F6F"));
            this.btnShowAll.Foreground = Brushes.White;
            this.btnShowError.Background = Brushes.Transparent;
            this.btnShowError.Foreground = Brushes.White;
            dgComparision.DataContext = dataView;
        }
        private void btnSettings_Click(object sender, RoutedEventArgs e)
        {
            ConfigEditWindow _config = new ConfigEditWindow(this);
            _config.Show();
        }

        private void Acknowledged_GotFocus(object sender, RoutedEventArgs e)
        {
            if (lvPast.Items.Count > 0) // Check if there are items in the ListView
            {
                lvPast.SelectedIndex = 0; // Select the first item
                AlertMainDetails objAlert = (AlertMainDetails)lvPast.SelectedItem;
                BindDataGrids(objAlert, "list");
                HideNorecords(false);
            }
            else
            {
                ShowNorecords();
            }
        }

        private void Pending_GotFocus(object sender, RoutedEventArgs e)
        {
            if (lvCurrent.Items.Count > 0) // Check if there are items in the ListView
            {
                lvCurrent.SelectedIndex = 0; // Select the first  
                AlertMainDetails objAlert = (AlertMainDetails)lvCurrent.SelectedItem;
                BindDataGrids(objAlert, "list");
                HideNorecords(true);
            }
            else
            {
                ShowNorecords();
            }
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

        // Stop timer when window closes to avoid leaks
        protected override void OnClosed(EventArgs e)
        {
            if (CC.ToUpper().Trim() == "TC-SUPERVISOR")
            {
                timer.Stop();
                timer.Tick -= Timer_Tick;
            }

            inactivityTimer.Stop();
            inactivityTimer.Tick -= InactivityTimer_Tick;
            base.OnClosed(e);
        }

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