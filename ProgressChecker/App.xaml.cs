using Microsoft.Windows.AppNotifications;
using System;
using System.Diagnostics;
using System.IO;
using System.Text.Json;
using System.Windows;

namespace ProgressChecker;

public partial class App : Application
{
    public static bool NotificationsAvailable
    {
        get;
        private set;
    }

    private void OnStartup(
        object sender,
        StartupEventArgs e)
    {
        RegisterNotifications();

        var mainWindow = new MainWindow();

        MainWindow = mainWindow;
        mainWindow.Show();
    }

    private void RegisterNotifications()
    {
        try
        {
            if (!AppNotificationManager.IsSupported())
            {
                NotificationsAvailable = false;
                return;
            }

            AppNotificationManager.Default
                .NotificationInvoked +=
                OnNotificationInvoked;

            AppNotificationManager.Default.Register();

            NotificationsAvailable = true;
        }
        catch
        {
            NotificationsAvailable = false;
        }
    }

    private void OnNotificationInvoked(
        AppNotificationManager sender,
        AppNotificationActivatedEventArgs args)
    {
        Current.Dispatcher.Invoke(() =>
        {
            OpenSelectedExcel();

            if (MainWindow is not null)
            {
                if (!MainWindow.IsVisible)
                {
                    MainWindow.Show();
                }

                if (MainWindow.WindowState ==
                    WindowState.Minimized)
                {
                    MainWindow.WindowState =
                        WindowState.Normal;
                }

                MainWindow.Activate();
            }
        });
    }

    private static void OpenSelectedExcel()
    {
        try
        {
            string settingsPath = Path.Combine(
                Environment.GetFolderPath(
                    Environment.SpecialFolder
                        .LocalApplicationData),
                "ProgressChecker",
                "settings.json");

            if (!File.Exists(settingsPath))
            {
                return;
            }

            string json =
                File.ReadAllText(settingsPath);

            AppSettings? settings =
                JsonSerializer.Deserialize<AppSettings>(
                    json);

            if (settings is null ||
                string.IsNullOrWhiteSpace(
                    settings.ExcelPath) ||
                !File.Exists(settings.ExcelPath))
            {
                return;
            }

            Process.Start(new ProcessStartInfo
            {
                FileName = settings.ExcelPath,
                UseShellExecute = true
            });
        }
        catch
        {
            // 通知クリック時に開けなくても
            // アプリ自体は終了させない
        }
    }

    private void OnExit(
        object sender,
        ExitEventArgs e)
    {
              NotificationService.Dispose();
        if (!NotificationsAvailable)
        {
            return;
        }

        try
        {
            AppNotificationManager.Default
                .NotificationInvoked -=
                OnNotificationInvoked;

            AppNotificationManager.Default.Unregister();
        }
        catch
        {
            // 終了処理なのでエラー表示はしない
        }
    }
}