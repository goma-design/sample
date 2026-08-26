using ClosedXML.Excel;
using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;

namespace ProgressChecker;

public partial class MainWindow : Window
{
    private readonly string _settingsFolderPath;
    private readonly string _settingsFilePath;
    private readonly string _oldSettingsFilePath;

    private AppSettings _settings = new();
    private bool _isLoadingSettings;

    public MainWindow()
    {
        InitializeComponent();

        _settingsFolderPath = Path.Combine(
            Environment.GetFolderPath(
                Environment.SpecialFolder.LocalApplicationData),
            "ProgressChecker");

        _settingsFilePath =
            Path.Combine(_settingsFolderPath, "settings.json");

        _oldSettingsFilePath =
            Path.Combine(_settingsFolderPath, "settings.txt");

        SelectFileButton.Click += SelectFileButton_Click;
        OpenExcelButton.Click += OpenExcelButton_Click;
        CheckNowButton.Click += CheckNowButton_Click;
        SelectSheetsButton.Click += SelectSheetsButton_Click;

        ScopeComboBox.SelectionChanged +=
            ScopeComboBox_SelectionChanged;

        IntervalComboBox.SelectionChanged +=
            IntervalComboBox_SelectionChanged;

        DaysTextBox.PreviewTextInput +=
            DaysTextBox_PreviewTextInput;

        DaysTextBox.LostFocus +=
            DaysTextBox_LostFocus;

        DaysTextBox.KeyDown +=
            DaysTextBox_KeyDown;

        LoadSettings();
    }

    private void LoadSettings()
    {
        _isLoadingSettings = true;

        try
        {
            if (File.Exists(_settingsFilePath))
            {
                string json =
                    File.ReadAllText(_settingsFilePath);

                _settings =
                    JsonSerializer.Deserialize<AppSettings>(json)
                    ?? new AppSettings();
            }
            else if (File.Exists(_oldSettingsFilePath))
            {
                _settings.ExcelPath =
                    File.ReadAllText(_oldSettingsFilePath).Trim();
            }

            CorrectInvalidSettings();
            ApplySettingsToScreen();
        }
        catch
        {
            _settings = new AppSettings();
            ApplySettingsToScreen();

            MessageBox.Show(
                this,
                "設定ファイルを読み込めなかったため、" +
                "初期設定で起動しました。",
                "進捗チェッカー",
                MessageBoxButton.OK,
                MessageBoxImage.Warning);
        }
        finally
        {
            _isLoadingSettings = false;
        }
    }

    private void CorrectInvalidSettings()
    {
        if (_settings.Days < 1 || _settings.Days > 365)
        {
            _settings.Days = 14;
        }

        int[] validIntervals =
        {
            0, 15, 30, 60, 180, 1440
        };

        if (!validIntervals.Contains(
                _settings.IntervalMinutes))
        {
            _settings.IntervalMinutes = 30;
        }

        if (_settings.Scope != "All" &&
            _settings.Scope != "Selected")
        {
            _settings.Scope = "All";
        }

        _settings.SelectedSheets ??=
            new List<string>();
    }

    private void ApplySettingsToScreen()
    {
        DaysTextBox.Text =
            _settings.Days.ToString();

        SelectComboBoxItemByTag(
            ScopeComboBox,
            _settings.Scope);

        SelectComboBoxItemByTag(
            IntervalComboBox,
            _settings.IntervalMinutes.ToString());

        UpdateFileDisplay();
        UpdateScopeDisplay();

        SettingsStatusText.Text =
            "設定は自動的に保存されます";
    }

    private static void SelectComboBoxItemByTag(
        ComboBox comboBox,
        string tag)
    {
        foreach (ComboBoxItem item in comboBox.Items)
        {
            if (item.Tag?.ToString() == tag)
            {
                comboBox.SelectedItem = item;
                return;
            }
        }
    }

    private void SaveSettings()
    {
        if (_isLoadingSettings)
        {
            return;
        }

        try
        {
            Directory.CreateDirectory(
                _settingsFolderPath);

            string json = JsonSerializer.Serialize(
                _settings,
                new JsonSerializerOptions
                {
                    WriteIndented = true
                });

            File.WriteAllText(
                _settingsFilePath,
                json);

            SettingsStatusText.Text =
                $"設定を保存しました " +
                $"{DateTime.Now:HH:mm}";
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                this,
                $"設定を保存できませんでした。\n\n" +
                $"{ex.Message}",
                "進捗チェッカー",
                MessageBoxButton.OK,
                MessageBoxImage.Warning);
        }
    }

    private void SelectFileButton_Click(
        object sender,
        RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog
        {
            Title =
                "監視するExcelファイルを選択してください",

            Filter =
                "Excelファイル (*.xlsx;*.xlsm)|" +
                "*.xlsx;*.xlsm|" +
                "すべてのファイル (*.*)|*.*",

            CheckFileExists = true,
            DefaultExt = ".xlsx"
        };

        if (dialog.ShowDialog() != true)
        {
            return;
        }

        bool fileChanged =
            !string.Equals(
                _settings.ExcelPath,
                dialog.FileName,
                StringComparison.OrdinalIgnoreCase);

        _settings.ExcelPath = dialog.FileName;

        if (fileChanged)
        {
            _settings.SelectedSheets.Clear();
        }

        UpdateFileDisplay();
        UpdateScopeDisplay();
        SaveSettings();

        MessageBox.Show(
            this,
            "監視するExcelファイルを登録しました。",
            "進捗チェッカー",
            MessageBoxButton.OK,
            MessageBoxImage.Information);
    }

    private void UpdateFileDisplay()
    {
        if (!string.IsNullOrWhiteSpace(
                _settings.ExcelPath) &&
            File.Exists(_settings.ExcelPath))
        {
            SelectedFileText.Text =
                _settings.ExcelPath;

            SelectedFileText.ToolTip =
                _settings.ExcelPath;

            FileStatusIndicator.Fill =
                new SolidColorBrush(
                    Color.FromRgb(34, 197, 94));
        }
        else if (!string.IsNullOrWhiteSpace(
                     _settings.ExcelPath))
        {
            SelectedFileText.Text =
                "前回選択したファイルが見つかりません";

            FileStatusIndicator.Fill =
                new SolidColorBrush(
                    Color.FromRgb(245, 158, 11));
        }
        else
        {
            SelectedFileText.Text =
                "まだ選択されていません";

            FileStatusIndicator.Fill =
                new SolidColorBrush(
                    Color.FromRgb(245, 158, 11));
        }
    }

    private bool SelectedFileExists()
    {
        if (!string.IsNullOrWhiteSpace(
                _settings.ExcelPath) &&
            File.Exists(_settings.ExcelPath))
        {
            return true;
        }

        MessageBox.Show(
            this,
            "先に監視するExcelファイルを" +
            "選択してください。",
            "進捗チェッカー",
            MessageBoxButton.OK,
            MessageBoxImage.Warning);

        return false;
    }

    private void OpenExcelButton_Click(
        object sender,
        RoutedEventArgs e)
    {
        if (!SelectedFileExists())
        {
            return;
        }

        try
        {
            Process.Start(new ProcessStartInfo
            {
                FileName = _settings.ExcelPath,
                UseShellExecute = true
            });
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                this,
                $"Excelファイルを開けませんでした。\n\n" +
                $"{ex.Message}",
                "進捗チェッカー",
                MessageBoxButton.OK,
                MessageBoxImage.Error);
        }
    }

    private void ScopeComboBox_SelectionChanged(
        object sender,
        SelectionChangedEventArgs e)
    {
        if (_isLoadingSettings)
        {
            return;
        }

        if (ScopeComboBox.SelectedItem
            is ComboBoxItem selectedItem)
        {
            _settings.Scope =
                selectedItem.Tag?.ToString() ?? "All";

            UpdateScopeDisplay();
            SaveSettings();
        }
    }

    private void UpdateScopeDisplay()
    {
        bool usesSelectedSheets =
            _settings.Scope == "Selected";

        SelectSheetsButton.Visibility =
            usesSelectedSheets
                ? Visibility.Visible
                : Visibility.Collapsed;

        if (usesSelectedSheets)
        {
            int count =
                _settings.SelectedSheets.Count;

            SelectSheetsButton.Content =
                count == 0
                    ? "シートを選ぶ"
                    : $"シートを選ぶ（{count}件）";
        }
    }

    private void SelectSheetsButton_Click(
        object sender,
        RoutedEventArgs e)
    {
        if (!SelectedFileExists())
        {
            return;
        }

        try
        {
            using var fileStream = new FileStream(
    _settings.ExcelPath,
    FileMode.Open,
    FileAccess.Read,
    FileShare.ReadWrite);

using var workbook =
    new XLWorkbook(fileStream);

            List<string> sheetNames =
                workbook.Worksheets
                    .Select(sheet => sheet.Name)
                    .ToList();

            if (sheetNames.Count == 0)
            {
                MessageBox.Show(
                    this,
                    "Excel内にシートが見つかりません。",
                    "進捗チェッカー",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);

                return;
            }

            List<string>? selectedSheets =
                ShowSheetSelectionWindow(sheetNames);

            if (selectedSheets is null)
            {
                return;
            }

            _settings.SelectedSheets =
                selectedSheets;

            UpdateScopeDisplay();
            SaveSettings();
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                this,
                "Excelのシート一覧を読み込めませんでした。" +
                "\nExcelを閉じてから、もう一度お試しください。" +
                $"\n\n{ex.Message}",
                "進捗チェッカー",
                MessageBoxButton.OK,
                MessageBoxImage.Error);
        }
    }

    private List<string>? ShowSheetSelectionWindow(
        List<string> sheetNames)
    {
        var dialog = new Window
        {
            Title = "監視するシートを選択",
            Owner = this,
            Width = 440,
            Height = 520,
            MinWidth = 360,
            MinHeight = 360,
            WindowStartupLocation =
                WindowStartupLocation.CenterOwner,
            Background =
                new SolidColorBrush(
                    Color.FromRgb(243, 246, 251))
        };

        var root = new Grid
        {
            Margin = new Thickness(22)
        };

        root.RowDefinitions.Add(
            new RowDefinition
            {
                Height = GridLength.Auto
            });

        root.RowDefinitions.Add(
            new RowDefinition
            {
                Height = GridLength.Auto
            });

        root.RowDefinitions.Add(
            new RowDefinition
            {
                Height = new GridLength(
                    1,
                    GridUnitType.Star)
            });

        root.RowDefinitions.Add(
            new RowDefinition
            {
                Height = GridLength.Auto
            });

        var description = new TextBlock
        {
            Text =
                "監視するシートにチェックを付けてください。",
            FontSize = 15,
            Margin =
                new Thickness(0, 0, 0, 14)
        };

        Grid.SetRow(description, 0);
        root.Children.Add(description);

        var selectionButtons = new StackPanel
        {
            Orientation = Orientation.Horizontal,
            Margin =
                new Thickness(0, 0, 0, 10)
        };

        var selectAllButton = new Button
        {
            Content = "すべて選択",
            Padding =
                new Thickness(10, 5, 10, 5),
            Margin =
                new Thickness(0, 0, 8, 0)
        };

        var clearButton = new Button
        {
            Content = "すべて解除",
            Padding =
                new Thickness(10, 5, 10, 5)
        };

        selectionButtons.Children.Add(
            selectAllButton);

        selectionButtons.Children.Add(
            clearButton);

        Grid.SetRow(selectionButtons, 1);
        root.Children.Add(selectionButtons);

        var sheetPanel = new StackPanel();

        List<CheckBox> checkBoxes =
            sheetNames.Select(name =>
                new CheckBox
                {
                    Content = name,
                    IsChecked =
                        _settings.SelectedSheets.Contains(
                            name,
                            StringComparer.OrdinalIgnoreCase),

                    FontSize = 15,
                    Margin =
                        new Thickness(4, 7, 4, 7)
                })
                .ToList();

        foreach (CheckBox checkBox in checkBoxes)
        {
            sheetPanel.Children.Add(checkBox);
        }

        var scrollViewer = new ScrollViewer
        {
            Content = sheetPanel,
            VerticalScrollBarVisibility =
                ScrollBarVisibility.Auto
        };

        var sheetBorder = new Border
        {
            Background = Brushes.White,
            BorderBrush =
                new SolidColorBrush(
                    Color.FromRgb(203, 213, 225)),
            BorderThickness = new Thickness(1),
            CornerRadius = new CornerRadius(8),
            Padding = new Thickness(12),
            Child = scrollViewer
        };

        Grid.SetRow(sheetBorder, 2);
        root.Children.Add(sheetBorder);

        var actionButtons = new StackPanel
        {
            Orientation = Orientation.Horizontal,
            HorizontalAlignment =
                HorizontalAlignment.Right,
            Margin =
                new Thickness(0, 16, 0, 0)
        };

        var cancelButton = new Button
        {
            Content = "キャンセル",
            IsCancel = true,
            MinWidth = 100,
            Padding =
                new Thickness(14, 8, 14, 8),
            Margin =
                new Thickness(0, 0, 10, 0)
        };

        var saveButton = new Button
        {
            Content = "選択を保存",
            IsDefault = true,
            MinWidth = 110,
            Padding =
                new Thickness(14, 8, 14, 8),
            Background =
                new SolidColorBrush(
                    Color.FromRgb(37, 99, 235)),
            Foreground = Brushes.White,
            BorderThickness = new Thickness(0)
        };

        actionButtons.Children.Add(cancelButton);
        actionButtons.Children.Add(saveButton);

        Grid.SetRow(actionButtons, 3);
        root.Children.Add(actionButtons);

        selectAllButton.Click += (_, _) =>
        {
            foreach (CheckBox checkBox in checkBoxes)
            {
                checkBox.IsChecked = true;
            }
        };

        clearButton.Click += (_, _) =>
        {
            foreach (CheckBox checkBox in checkBoxes)
            {
                checkBox.IsChecked = false;
            }
        };

        saveButton.Click += (_, _) =>
        {
            List<string> selected =
                checkBoxes
                    .Where(box =>
                        box.IsChecked == true)
                    .Select(box =>
                        box.Content?.ToString()
                        ?? string.Empty)
                    .Where(name =>
                        !string.IsNullOrWhiteSpace(name))
                    .ToList();

            if (selected.Count == 0)
            {
                MessageBox.Show(
                    dialog,
                    "最低1つのシートを選択してください。",
                    "進捗チェッカー",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);

                return;
            }

            dialog.Tag = selected;
            dialog.DialogResult = true;
        };

        dialog.Content = root;

        bool? result = dialog.ShowDialog();

        return result == true
            ? dialog.Tag as List<string>
            : null;
    }

    private void DaysTextBox_PreviewTextInput(
        object sender,
        TextCompositionEventArgs e)
    {
        e.Handled =
            e.Text.Any(character =>
                !char.IsDigit(character));
    }

    private void DaysTextBox_LostFocus(
        object sender,
        RoutedEventArgs e)
    {
        ValidateDaysAndSave();
    }

    private void DaysTextBox_KeyDown(
        object sender,
        KeyEventArgs e)
    {
        if (e.Key != Key.Enter)
        {
            return;
        }

        ValidateDaysAndSave();
        CheckNowButton.Focus();
        e.Handled = true;
    }

    private void ValidateDaysAndSave()
    {
        if (_isLoadingSettings)
        {
            return;
        }

        if (!int.TryParse(
                DaysTextBox.Text,
                out int days) ||
            days < 1 ||
            days > 365)
        {
            MessageBox.Show(
                this,
                "通知条件は1～365日の範囲で" +
                "入力してください。",
                "進捗チェッカー",
                MessageBoxButton.OK,
                MessageBoxImage.Warning);

            DaysTextBox.Text =
                _settings.Days.ToString();

            return;
        }

        _settings.Days = days;
        SaveSettings();
    }

    private void IntervalComboBox_SelectionChanged(
        object sender,
        SelectionChangedEventArgs e)
    {
        if (_isLoadingSettings)
        {
            return;
        }

        if (IntervalComboBox.SelectedItem
            is ComboBoxItem selectedItem &&
            int.TryParse(
                selectedItem.Tag?.ToString(),
                out int minutes))
        {
            _settings.IntervalMinutes = minutes;
            SaveSettings();
        }
    }

    private void CheckNowButton_Click(
    object sender,
    RoutedEventArgs e)
{
    if (!SelectedFileExists())
    {
        return;
    }

    if (_settings.Scope == "Selected" &&
        _settings.SelectedSheets.Count == 0)
    {
        MessageBox.Show(
            this,
            "監視するシートを選択してください。",
            "進捗チェッカー",
            MessageBoxButton.OK,
            MessageBoxImage.Warning);

        return;
    }

    try
    {
        ExcelCheckResult result =
            ExcelChecker.Check(_settings);

        if (result.CheckedSheetCount == 0)
        {
            MessageBox.Show(
                this,
                "監視対象のシートが見つかりません。",
                "進捗チェッカー",
                MessageBoxButton.OK,
                MessageBoxImage.Warning);

            return;
        }

        if (result.OverdueItems.Count == 0)
        {
            MessageBox.Show(
                this,
                $"確認が完了しました。\n\n" +
                $"監視したシート：{result.CheckedSheetCount}枚\n" +
                $"期限を超過した未完了案件：0件",
                "進捗チェッカー",
                MessageBoxButton.OK,
                MessageBoxImage.Information);

            return;
        }
        if (NotificationService
            .ShowOverdueNotification(result))
        {
            SettingsStatusText.Text =
                $"Windows通知を送信しました " +
                $"{DateTime.Now:HH:mm}";

            return;
        }

        string itemDetails = string.Join(
            "\n\n",
            result.OverdueItems
                .Take(10)
                .Select(item =>
                    $"■ {item.SheetName}・{item.RowNumber}行目\n" +
                    $"入力日：{item.InputDate:yyyy/MM/dd} " +
                    $"（{item.ElapsedDays}日経過）\n" +
                    $"状態：{item.Status}\n" +
                    $"内容：{item.Summary}"));

        string remainingText =
            result.OverdueItems.Count > 10
                ? $"\n\nほか" +
                  $"{result.OverdueItems.Count - 10}件あります。"
                : "";

        MessageBox.Show(
            this,
            $"期限を超過した未完了案件が" +
            $"{result.OverdueItems.Count}件あります。\n\n" +
            itemDetails +
            remainingText,
            "進捗チェッカー",
            MessageBoxButton.OK,
            MessageBoxImage.Warning);
    }
    catch (Exception ex)
    {
        MessageBox.Show(
            this,
            "Excelを確認できませんでした。" +
            "\nExcelを保存してから、もう一度お試しください。" +
            $"\n\n{ex.Message}",
            "進捗チェッカー",
            MessageBoxButton.OK,
            MessageBoxImage.Error);
    }
}

    private string GetIntervalText()
    {
        return _settings.IntervalMinutes switch
        {
            0 => "再通知しない",
            15 => "15分ごと",
            30 => "30分ごと",
            60 => "1時間ごと",
            180 => "3時間ごと",
            1440 => "1日ごと",
            _ => $"{_settings.IntervalMinutes}分ごと"
        };
    }
}

public sealed class AppSettings
{
    public string ExcelPath { get; set; } = "";

    public string Scope { get; set; } = "All";

    public int Days { get; set; } = 14;

    public int IntervalMinutes { get; set; } = 30;

    public List<string> SelectedSheets { get; set; } =
        new();
}