using System.Windows;
using System.Windows.Input;
using ProjectionManager.Services;

namespace ProjectionManager;

/// <summary>
/// 讓使用者從「PowerPoint 目前開著的簡報」挑一份設為主 PPT。
/// 只回傳選擇結果，登記主 PPT 的動作留給 MainWindow，避免這裡碰到設定與版面。
/// </summary>
public partial class PresentationPickerDialog : Window
{
    public PresentationPickerDialog(IReadOnlyList<OpenPresentationInfo> items)
    {
        InitializeComponent();

        PresentationList.ItemsSource = items;

        var first = items.FirstOrDefault(item => item.CanTakeOver);
        if (first is not null)
        {
            PresentationList.SelectedItem = first;
        }

        if (items.Count == 0)
        {
            HintText.Text = "PowerPoint 目前沒有開著任何簡報。";
            ConfirmButton.IsEnabled = false;
            return;
        }

        if (first is null)
        {
            HintText.Text = "PowerPoint 開著的簡報都還沒存檔，沒有檔案路徑可以接管。";
        }
    }

    /// <summary>使用者確認的那一份；取消時為 null。</summary>
    public OpenPresentationInfo? Selected { get; private set; }

    private void Confirm_Click(object sender, RoutedEventArgs e) => Accept();

    private void Cancel_Click(object sender, RoutedEventArgs e)
    {
        // IsCancel 會自動關閉視窗；這裡保持 Selected 為 null
    }

    private void PresentationList_MouseDoubleClick(object sender, MouseButtonEventArgs e) => Accept();

    private void PresentationList_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
        {
            Accept();
            e.Handled = true;
        }
    }

    private void Accept()
    {
        if (PresentationList.SelectedItem is OpenPresentationInfo info)
        {
            if (!info.CanTakeOver)
            {
                FootText.Text = "這份簡報還沒有存檔，接管前請先在 PowerPoint 按「存檔」，讓它有一個檔案路徑。";
                return;
            }

            Selected = info;
            DialogResult = true;
            return;
        }

        FootText.Text = "請先在上面選一份簡報。";
    }
}