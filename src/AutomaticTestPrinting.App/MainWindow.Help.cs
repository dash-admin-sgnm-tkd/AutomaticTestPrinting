using System.Diagnostics;
using System.IO;
using System.Windows;

namespace AutomaticTestPrinting.App;

public partial class MainWindow
{
    private void InputRules_Click(object sender, RoutedEventArgs e)
        => new MaterialInputRulesWindow { Owner = this }.ShowDialog();

    private void Manual_Click(object sender, RoutedEventArgs e)
    {
        var path = Path.Combine(AppContext.BaseDirectory, "確認テスト作成_はじめての使い方.pdf");
        if (!File.Exists(path)) {
            MessageBox.Show(this, "マニュアルが見つかりません。配布ZIPをフォルダーごと展開し直してください。アプリ単体ではなく同梱ファイルも必要です。",
                "マニュアルを開けません", MessageBoxButton.OK, MessageBoxImage.Information); return;
        }
        try { Process.Start(new ProcessStartInfo(path) { UseShellExecute = true }); }
        catch (Exception exception) when (exception is System.ComponentModel.Win32Exception or InvalidOperationException) {
            MessageBox.Show(this, "PDFを開けませんでした。アプリと同じフォルダーの「確認テスト作成_はじめての使い方.pdf」をEdgeなどで開いてください。\n" + exception.Message,
                "マニュアルを開けません", MessageBoxButton.OK, MessageBoxImage.Information);
        }
    }
}
