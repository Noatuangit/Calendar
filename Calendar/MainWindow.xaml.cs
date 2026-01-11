using System.Diagnostics;
using System.Windows;
using Microsoft.Win32;

namespace Calendar;

public partial class MainWindow : Window
{
    static MLogger _logger = MLogger.GetInstance();

    public MainWindow()
    {
        InitializeComponent();
        
        DateTime today = DateTime.Today;

        int daysUntilNextMonday =
            ((int)DayOfWeek.Monday - (int)today.DayOfWeek + 7) % 7;

        if (daysUntilNextMonday == 0)
            daysUntilNextMonday = 7;

        dpStartDate.SelectedDate = today.AddDays(daysUntilNextMonday);
    }
    private void RbTinhLuong_Checked(object sender, RoutedEventArgs e)
    {
        DateTime today = DateTime.Today;

        DateTime start = new DateTime(today.Year, today.Month, 1);
        DateTime end = start.AddMonths(1).AddDays(-1);

        dpStartDate.SelectedDate = start;
        dpEndDate.SelectedDate = end;
    }  
    private void RbInlich_Checked(object sender, RoutedEventArgs e)
    {
        DateTime today = DateTime.Today;

        int daysUntilNextMonday =
            ((int)DayOfWeek.Monday - (int)today.DayOfWeek + 7) % 7;

        if (daysUntilNextMonday == 0)
            daysUntilNextMonday = 7;

        dpStartDate.SelectedDate = today.AddDays(daysUntilNextMonday);
    }
    private void BtnBrowse_Click(object sender, RoutedEventArgs e)
    {
        OpenFileDialog dialog = new OpenFileDialog();
        dialog.CheckFileExists = false;
        dialog.FileName = "Select Folder";

        if (dialog.ShowDialog() == true)
        {
            txtFolder.Text = System.IO.Path.GetDirectoryName(dialog.FileName);
        }
    }
    private void BtnGenerate_Click(object sender, RoutedEventArgs e)
    {
        // var folder = txtFolder.Text;
        var folder = "C:\\Users\\USER\\Desktop\\Calendar";
        var commonService = new CommonService();
        try
        {
            if (isValidateData(folder))
            {
                if (rbTinhLuong.IsChecked == true)
                {
                    commonService.ExecuteMainSalaryService(folder, dpStartDate.SelectedDate, dpEndDate.SelectedDate);
                }
                else
                {
                    commonService.ExecuteMainCalendarService(folder, dpStartDate.SelectedDate);
                }
                Process.Start("explorer.exe", folder);
            }
        }
        catch (Exception exception)
        {
            MessageBox.Show($"Lỗi {exception.Message}",
                "Lỗi chưa xác định",
                MessageBoxButton.OK,
                MessageBoxImage.Error);
            _logger.Error($"Error when execute BtnGenerate_Click. Error {exception}");
        }

    }

    private bool isValidateData(string folder)
    {
        if (string.IsNullOrEmpty(folder))
        {
            MessageBox.Show("Tìm không thấy thư mục.",
                "Thư mục rỗng",
                MessageBoxButton.OK,
                MessageBoxImage.Warning);
            return false;
        }
        if (rbTinhLuong.IsChecked == true)
        {
            if (dpEndDate.SelectedDate.Value.Day < dpStartDate.SelectedDate.Value.Day )
            {
                MessageBox.Show("Ngày kết thúc tính lương phải là sau ngày bắt đầu tính lương.",
                    "Sai ngày kết thúc",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return false;
            }

            if (dpStartDate.SelectedDate.Value.Year != dpEndDate.SelectedDate.Value.Year || dpStartDate.SelectedDate.Value.Month != dpEndDate.SelectedDate.Value.Month)
            {
                MessageBox.Show("Ngày bắt đầu và ngày kết thúc phải cùng tháng.");
                return false;
            }
        }
        else
        {
            if (dpStartDate.SelectedDate.Value.DayOfWeek != DayOfWeek.Monday)
            {
                MessageBox.Show("Ngày bắt đầu in lịch phải là Thứ 2.",
                    "Sai ngày bắt đầu",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return false;
            }
        }
        return true;
    }
}