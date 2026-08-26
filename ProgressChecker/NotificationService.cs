using Microsoft.Windows.AppNotifications;
using Microsoft.Windows.AppNotifications.Builder;
using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text.Json;

namespace ProgressChecker;

public static class NotificationService
{
    private static
        System.Windows.Forms.NotifyIcon? _trayIcon;

    public static bool ShowOverdueNotification(
        ExcelCheckResult result)
    {
        if (result.OverdueItems.Count == 0)
        {
            return false;
        }

        OverdueItem firstItem =
            result.OverdueItems.First();

        string detailText =
            result.OverdueItems.Count == 1
                ? $"{firstItem.SheetName}・" +
                  $"{firstItem.RowNumber}行目　" +
                  $"{firstItem.ElapsedDays}日経過"
                : $"期限を超過した未完了案件が" +
                  $"{result.OverdueItems.Count}件あります";

        if (TryShowModernNotification(detailText))
        {
            return true;
        }

        return TryShowTrayNotification(detailText);
    }

    private static bool TryShowModernNotification(
        string detailText)
    {
        if (!App.NotificationsAvailable)
        {
            return false;
        }

        try
        {
            var notification =
                new AppNotificationBuilder()
                    .AddArgument(
                        "action",
                        "openExcel")
                    .AddText(
                        "進捗確認：未完了案件があります")
                    .AddText(detailText)
                    .AddText(
                        "クリックするとExcelを開きます")
                    .BuildNotification();

            AppNotificationManager.Default.Show(
                notification);

            return true;
        }
        catch
        {
            return false;
        }
    }

    private static bool TryShowTrayNotification(
        string detailText)
    {
        try
        {
            PrepareTrayIcon();

            _trayIcon!.BalloonTipTitle =
                "進捗確認：未完了案件があります";

            _trayIcon.BalloonTipText =
                $"{detailText}\n" +
                "クリックするとExcelを開きます";

            _trayIcon.BalloonTipIcon =
                System.Windows.Forms
                    .ToolTipIcon.Warning;

            _trayIcon.ShowBalloonTip(10000);

            return true;
        }
        catch
        {
            return false;
        }
    }

    private static void PrepareTrayIcon()
    {
        if (_trayIcon is not null)
        {
            return;
        }

        _trayIcon =
            new System.Windows.Forms.NotifyIcon
            {
                Text = "進捗チェッカー",
                Icon = SystemIcons.Warning,
                Visible = true
            };

        _trayIcon.BalloonTipClicked +=
            (_, _) => OpenSelectedExcel();

        _trayIcon.DoubleClick +=
            (_, _) => ShowMainWindow();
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
            // 通知クリックで開けなくても
            // アプリ自体は終了させない
        }
    }

    private static void ShowMainWindow()
    {
        System.Windows.Application.Current
            .Dispatcher.Invoke(() =>
            {
                System.Windows.Window? window =
                    System.Windows.Application.Current
                        .MainWindow;

                if (window is null)
                {
                    return;
                }

                if (!window.IsVisible)
                {
                    window.Show();
                }

                if (window.WindowState ==
                    System.Windows.WindowState.Minimized)
                {
                    window.WindowState =
                        System.Windows.WindowState.Normal;
                }

                window.Activate();
            });
    }

    public static void Dispose()
    {
        if (_trayIcon is null)
        {
            return;
        }

        _trayIcon.Visible = false;
        _trayIcon.Dispose();
        _trayIcon = null;
    }
}