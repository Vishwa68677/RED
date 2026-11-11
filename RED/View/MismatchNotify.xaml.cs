using System;
using System.Windows;
using System.Windows.Controls;

namespace RED.View
{

    /// <summary>
    /// Created By: Vishwanath
    /// This Custom control is created to design the Notification popup and we are using this custom control inside the "Notification" page
    /// All View & Dismiss events are triggered from this place and move to the respective methods in the "Notification" page.
    /// </summary>
    public partial class MismatchNotify : UserControl
    {
        public string TotalAlerts
        {
            get { return (string)lblPendingAlerts.Content; }
            set { lblPendingAlerts.Content = value; }
        }
        public MismatchNotify()
        {
            InitializeComponent();
            lblCurrentDate.Content = DateTime.Now.ToString("dd-MM-yyyy hh:mm:ss");
        }

        private void dgNotDet_AutoGeneratingColumn(object sender, System.Windows.Controls.DataGridAutoGeneratingColumnEventArgs e)
        {
            if (e.PropertyName == "Item")
            {
                e.Column.Width = new DataGridLength(130); // Set width for the 'Name' column
            }
            else if (e.PropertyName == "Controller")
            {
                e.Column.Width = new DataGridLength(140); // Set width for the 'Age' column
            }
            else if (e.PropertyName == "Field Operator")
            {
                e.Column.Width = new DataGridLength(140); // Set width for the 'Age' column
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
                    textColumn.ElementStyle = new Style(typeof(TextBlock))
                    {
                        Setters =
                {
                    new Setter(TextBlock.TextWrappingProperty, TextWrapping.Wrap)
                }
                    };
                }
            }
        }

        public static readonly RoutedEvent ButtonClickEvent = EventManager.RegisterRoutedEvent(
            "ButtonClick", RoutingStrategy.Bubble, typeof(RoutedEventHandler), typeof(MismatchNotify));


        public event RoutedEventHandler ButtonClick
        {
            add { AddHandler(ButtonClickEvent, value); }
            remove { RemoveHandler(ButtonClickEvent, value); }
        }
        private void btnDismiss_Click(object sender, RoutedEventArgs e)
        {
            RaiseEvent(new RoutedEventArgs(ButtonClickEvent));
        }
        public static readonly RoutedEvent CloseClickEvent = EventManager.RegisterRoutedEvent(
            "CloseClick", RoutingStrategy.Bubble, typeof(RoutedEventHandler), typeof(MismatchNotify));

        public event RoutedEventHandler CloseClick
        {
            add { AddHandler(CloseClickEvent, value); }
            remove { RemoveHandler(CloseClickEvent, value); }
        }
        private void btnClose_Click(object sender, RoutedEventArgs e)
        {
            RaiseEvent(new RoutedEventArgs(CloseClickEvent));
        }
        public static readonly RoutedEvent ViewClickEvent = EventManager.RegisterRoutedEvent(
            "ViewClick", RoutingStrategy.Bubble, typeof(RoutedEventHandler), typeof(MismatchNotify));

        public event RoutedEventHandler ViewClick
        {
            add { AddHandler(ViewClickEvent, value); }
            remove { RemoveHandler(ViewClickEvent, value); }
        }
        private void btnView_Click(object sender, RoutedEventArgs e)
        {
            RaiseEvent(new RoutedEventArgs(ViewClickEvent));
        }
    }
}
