using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.App;

public sealed class MaterialInputRulesWindow : Window
{
    public MaterialInputRulesWindow()
    {
        Title = "教材ごとの入力ルール";
        Width = 980; Height = 720; MinWidth = 750; MinHeight = 520;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        Background = Brushes.White;
        var root = new DockPanel { Margin = new Thickness(20), Background = Brushes.White };
        Content = root;
        var header = new StackPanel(); DockPanel.SetDock(header, Dock.Top); root.Children.Add(header);
        header.Children.Add(new TextBlock { Text = "教材ごとの入力ルール", FontSize = 23, FontWeight = FontWeights.Bold });
        header.Children.Add(new TextBlock { Margin = new Thickness(0, 8, 0, 12), TextWrapping = TextWrapping.Wrap,
            Text = "講師が確認した記入方法を掲載しています。説明の追記だけでは自動作成は有効になりません。作成可否は確認画面の判定に従ってください。" });
        var search = new TextBox { Padding = new Thickness(8), Margin = new Thickness(0, 0, 0, 12),
            ToolTip = "教材名・科目・キーワードで検索（例：古文 レベル別）" };
        header.Children.Add(new TextBlock { Text = "教材名・科目・キーワードで検索" }); header.Children.Add(search);
        var grid = new Grid(); grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(320) });
        grid.ColumnDefinitions.Add(new ColumnDefinition()); root.Children.Add(grid);
        var list = new ListBox { DisplayMemberPath = nameof(MaterialInputRule.Heading) };
        grid.Children.Add(list);
        var detail = new TextBlock { Margin = new Thickness(18, 0, 0, 0), FontSize = 15, TextWrapping = TextWrapping.Wrap,
            Foreground = Brushes.Black };
        var scroll = new ScrollViewer { Content = detail, VerticalScrollBarVisibility = ScrollBarVisibility.Auto };
        Grid.SetColumn(scroll, 1); grid.Children.Add(scroll);
        list.SelectionChanged += (_, _) => {
            detail.Text = list.SelectedItem is MaterialInputRule rule
                ? rule.Heading + "\n\n" + rule.DisplayInstructions + "\n\n出典：" + rule.SourceLocation
                : "教材を選択してください。";
        };
        void Filter() { list.ItemsSource = MaterialInputRules.Search(search.Text); if (list.Items.Count > 0) list.SelectedIndex = 0;
            else detail.Text = "一致する教材がありません。教材名の一部分で検索してください。"; }
        search.TextChanged += (_, _) => Filter(); Filter();
    }
}
