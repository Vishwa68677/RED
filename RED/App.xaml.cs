using RED.View;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Timers;
using Serilog;
using System.Windows.Interop;
using System.Windows.Media;

namespace RED
{
    /// <summary>
    /// Interaction logic for App.xaml
    /// </summary>
    public partial class App : Application
    {

        private System.Timers.Timer _hbTimer;
        private string _hbPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "heartbeat.txt");

        private void Application_Startup(object sender, StartupEventArgs e)
        {
            string startWith = ConfigurationManager.AppSettings["IsConfigSet"];

            Window startupWindow;

            switch (startWith)
            {
                case "0":
                    startupWindow = new ConfigEditWindow();
                    break;
                case "1":
                    startupWindow = new Notification();
                    break;
                default:
                    MessageBox.Show("Invalid startup window configured.", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                    Shutdown();
                    return;
            }

            startupWindow.Show();
        }

        public static Mutex Mutex { get; set; }

        // checking for old running instance of the application, if it is running then not allowing to start another instance of the application.
        protected override void OnStartup(StartupEventArgs e)
        {
            RenderOptions.ProcessRenderMode = RenderMode.SoftwareOnly;
            const string mutexName = "RED";
            bool createdNew;

            Mutex = new Mutex(true, mutexName, out createdNew);

            if (!createdNew)
            {
                MessageBox.Show("Another instance is already running, try after 10 seconds.");
                Shutdown();
                return;
            }

            base.OnStartup(e);
            Directory.CreateDirectory(Paths.LogDirectory);

            Log.Logger = new LoggerConfiguration()
                .MinimumLevel.Debug()
                .Enrich.FromLogContext()
                .WriteTo.Async(a => a.File(Paths.LogFilePath,
                    rollingInterval: RollingInterval.Day,
                    retainedFileCountLimit: 7,
                    shared: true))
                .CreateLogger();

            Log.Information("RED WPF started.");

            _hbTimer = new System.Timers.Timer(2000);
            _hbTimer.Elapsed += (_, __) =>
            {
                try
                {
                    File.WriteAllText(_hbPath, DateTime.UtcNow.ToString("O"));
                }
                catch { /* swallow to avoid crash if path locked */ }
            };
            _hbTimer.Start();

            // Global handlers
            AppDomain.CurrentDomain.UnhandledException += (s, ex) =>
                LogFatal("AppDomain.UnhandledException", ex.ExceptionObject as Exception);

            DispatcherUnhandledException += (s, ex) =>
            {
                LogError("DispatcherUnhandledException", ex.Exception);
                ex.Handled = true; // prevent crash, consider safe recovery or restart
                TryShowNonBlockingError("Unexpected error occurred.");
            };

            TaskScheduler.UnobservedTaskException += (s, ex) =>
            {
                LogError("TaskScheduler.UnobservedTaskException", ex.Exception);
                ex.SetObserved();
            };

        }
        protected override void OnExit(ExitEventArgs e)
        {
            _hbTimer?.Stop();
            _hbTimer?.Dispose();
            Log.CloseAndFlush();
            base.OnExit(e);
        }

        public static void LogFatal(string source, Exception ex) { Log.Fatal("Application Fatal Error: {0} ##### {1}, Please close the existing application and restart.", source, ex.ToString()); }
        public static void LogError(string source, Exception ex) { Log.Error("Application Error: {0} ##### {1}",source,ex.ToString()); }
        public static void TryShowNonBlockingError(string message) { Log.Error(message); }

    }
}
