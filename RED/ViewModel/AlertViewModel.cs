using GalaSoft.MvvmLight.Command;
using RED.Model;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using WPFNotification.Core.Configuration;
using WPFNotification.Services;

namespace RED.ViewModel
{
    public class AlertViewModel : ViewModelBase,INotifyPropertyChanged
    {

        private readonly INotificationDialogService _dailogService;
        /// <summary>
        /// Initializes a new instance of the MainViewModel class.
        /// </summary>
        /// <param name="dailogService">The NotificationDialogService object</param>
        private DataTable _dataTable;
        public DataTable dtPopup;
        public DataTable DataTable
        {
            get { return _dataTable; }
            set
            {
                _dataTable = value;
            }
        }
        public AlertViewModel()
        {
        }
        public AlertViewModel(INotificationDialogService dailogService)
        {
            _dailogService = dailogService;
        }

        private RelayCommand _custNotification;

        /// <summary>
        /// The mail notification command.
        /// create MailNotification and NotificationConfiguration objects  and send them to NotificationDialogService to show notification. 
        /// </summary>
        public RelayCommand CustNotification
        {
            get
            {
                return _custNotification
                    ?? (_custNotification = new RelayCommand(
                    () =>
                    {
                        var newNotification = new CustomNotification()
                        {
                            Title = "Vacation Request",
                            Sender = "Mohamed Magdy",
                            Content = "I would like to request for vacation from 20/12/2015 to 30/12/2015 ............."
                        };
                        var configuration = new NotificationConfiguration(TimeSpan.Zero, null, null, Constants.CustomNotificationTemplateName, null);
                        _dailogService.ShowNotificationWindow(newNotification, configuration);
                    }));
            }
        }

        private RelayCommand _clearNotifications;

        /// <summary>
        /// The clear All notifications command.
        /// Remove all notifications from notification list and buffer list.
        /// </summary>
        public RelayCommand ClearNotifications
        {
            get
            {
                return _clearNotifications
                    ?? (_clearNotifications = new RelayCommand(
                    () =>
                    {
                        _dailogService.ClearNotifications();
                    }));
            }
        }
        public class AlertMainDetails
        {
            public string Operator { get; set; }
            public string conversation1 { get; set; }
            public string conversation2 { get; set; }
            public DateTime created_at { get; set; }
            public List<object> compare_table { get; set; }
            public string status { get; set; }
            public string supervisor { get; set; }
            public string wav1 { get; set; }
            public string wav2 { get; set; }
            public string form { get; set; }
            public double processed_at {  get; set; }
            public string controlcentre { get; set; }
            public string action { get; set; }
            public string filename { get; set; }
            public string action_at { get; set; }
        }
        public class MainTableData
        {
            public string Speaker1Audio { get; set; }
            public string Speaker2Audio { get; set; }
            public string Speaker1 { get; set; }
            public string Speaker2 { get; set; }
        }
        public class SpaekerData
        {
            public string Speaker1 { get; set; }
            public string Speaker2 { get; set; }
            public string Wav1 { get; set; }
            public string Wav2 { get; set; }
        }
        public class CompareTableData
        {
            public string Item { get; set; }
            public string Speaker1 { get; set; }
            public string Speaker2 { get; set; }
            public string TrainScore { get; set; }
            public string ProdScore { get; set; }
        }
        public class AlertGroup
        {
            public List<AlertMainDetails> AlertMainDetails { get; set; }
        }
        public static string TotalAlertsProp { get; set; } = "0";

        public class ApplicationConfig
        {
            public int filesbackupdays { get; set; } = 90;
            public int isfilecleanupactive { get; set; } = 0;
            public int dbbackupdays { get; set; } = 365;
            public int isdbcleanupactive { get; set; } = 0;
        }
    }
}
