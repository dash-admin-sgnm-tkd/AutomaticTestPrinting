using System.IO;
using System.Globalization;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using AutomaticTestPrinting.App.Services;
using AutomaticTestPrinting.Core.Models;
using AutomaticTestPrinting.Core.Services;
using Microsoft.Win32;

namespace AutomaticTestPrinting.App;

public partial class MaterialRegistrationWindow : Window
{
    private readonly string[] _materialFolders;
    private readonly ExcelTemplateProfileLoadResult _configuration;
    private ExcelTemplateProfile? _editingProfile;

    public MaterialRegistrationWindow(IReadOnlyCollection<string> materialFolders, SharedMaterialEntry? catalogEntry = null,
        ExcelTemplateProfile? editingProfile = null)
    {
        InitializeComponent();
        _materialFolders = materialFolders
            .Where(Directory.Exists)
            .Select(Path.GetFullPath)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
        _configuration = ExcelTemplateProfileStore.ReloadDefault();

        ReferenceProfileComboBox.ItemsSource = _configuration.Profiles;
        ReferenceProfileComboBox.SelectedIndex = _configuration.Profiles.Count > 0 ? 0 : -1;
        if (editingProfile is not null)
            BeginEditing(editingProfile);
        if (catalogEntry is not null)
        {
            ReferenceProfileComboBox.SelectedIndex = -1;
            DisplayNameTextBox.Text = catalogEntry.DisplayName;
            KeywordsTextBox.Text = string.Join(Environment.NewLine, catalogEntry.Aliases);
            MaximumRangeTextBox.Clear();
            MaximumQuestionCountTextBox.Clear();
            RegistrationStatusText.Text = "カタログの教材名を入力済みです。使用ファイル・形式・上限を確認してください。";
            var registered = ExcelMaterialEditingService.FindRegistered(_configuration.Profiles,
                catalogEntry.FileNames, catalogEntry.DisplayName);
            if (registered.Count == 1) BeginEditing(registered[0]);
            else if (registered.Count > 1)
            {
                RegistrationStatusText.Text = "登録先が複数あります。重複する設定の確認が必要です：" +
                    string.Join(" / ", registered.Select(p => p.DisplayName));
                RegisterButton.IsEnabled = false;
            }
            var fileName = _editingProfile?.WorkbookFileName;
            if (string.IsNullOrWhiteSpace(fileName))
                fileName = catalogEntry.FileNames.Count > 0 ? catalogEntry.FileNames[0] : null;
            var paths = _materialFolders.SelectMany(folder => new[] {
                Path.Combine(folder, catalogEntry.SourceRelativePath.Replace('/', Path.DirectorySeparatorChar)),
                Path.Combine(folder, fileName ?? "") })
                .Where(path => File.Exists(path) && IsInsideMaterialFolder(path) &&
                    string.Equals(Path.GetFileName(path), fileName, StringComparison.OrdinalIgnoreCase))
                .Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
            if (paths.Length == 1 && !MaterialLocationPolicy.IsExcluded(paths[0]))
                WorkbookPathTextBox.Text = paths[0];
            if (_editingProfile is null && fileName is { Length: > 0 })
                Loaded += async (_, _) => await FindCatalogWorkbookAsync(fileName);
        }
    }

    private async Task FindCatalogWorkbookAsync(string fileName)
    {
        if (WorkbookPathTextBox.Text.Length == 0)
        {
            RegistrationStatusText.Text = "登録するExcelを教材フォルダーから探しています…";
            var found = await Task.Run(() => WorkbookResolutionService.Resolve(_materialFolders,
                new ExcelTemplateProfile { WorkbookFileName = fileName }));
            if (!IsLoaded || _editingProfile is not null || WorkbookPathTextBox.Text.Length != 0) return;
            if (found.Path is null)
            {
                RegistrationStatusText.Text = found.Candidates.Count > 1
                    ? "同名Excelが複数あります。「参照」から使うファイルを選んでください。"
                    : $"「{fileName}」を確認できません。「参照」から教材ファイルを選んでください。";
                return;
            }
            WorkbookPathTextBox.Text = found.Path;
        }
        await SuggestFormatAsync(WorkbookPathTextBox.Text);
    }

    private void BeginEditing(ExcelTemplateProfile profile)
    {
        _editingProfile = profile;
        Title = "登録済み教材を編集";
        HeadingText.Text = "登録済み教材を編集";
        DescriptionText.Text = "この教材の現在の設定を表示しています。変更後は「確認して保存」を押してください。他の教材は変更しません。";
        ReferenceProfileComboBox.SelectedItem = profile;
        DisplayNameTextBox.Text = profile.DisplayName;
        KeywordsTextBox.Text = string.Join(Environment.NewLine, profile.MaterialNameKeywords);
        MaximumRangeTextBox.Text = profile.MaximumQuestionNumber.ToString(CultureInfo.CurrentCulture);
        MaximumQuestionCountTextBox.Text = profile.EffectiveMaximumQuestionCount.ToString(CultureInfo.CurrentCulture);
        RegisterButton.Content = "確認して保存";
        RegistrationStatusText.Text = $"「{profile.DisplayName}」の設定を編集中。使用するExcelファイルを確認してください。";
    }

    public string RegisteredDisplayName { get; private set; } = string.Empty;

    private void ReferenceProfileComboBox_SelectionChanged(
        object sender,
        SelectionChangedEventArgs e)
    {
        if (ReferenceProfileComboBox.SelectedItem is not ExcelTemplateProfile profile)
        {
            return;
        }

        MaximumRangeTextBox.Text = profile.MaximumQuestionNumber.ToString(CultureInfo.CurrentCulture);
        MaximumQuestionCountTextBox.Text = profile.EffectiveMaximumQuestionCount.ToString(CultureInfo.CurrentCulture);
    }

    private async void BrowseWorkbook_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog
        {
            Title = "登録する教材のExcelファイルを選択",
            Filter = "マクロ有効Excelファイル (*.xlsm)|*.xlsm",
            InitialDirectory = _materialFolders.Length > 0 ? _materialFolders[0] : null,
            CheckFileExists = true,
            Multiselect = false
        };

        if (dialog.ShowDialog(this) == true)
        {
            WorkbookPathTextBox.Text = dialog.FileName;
            if (_editingProfile is null)
            {
                var registered = ExcelMaterialEditingService.FindRegistered(_configuration.Profiles,
                    [Path.GetFileName(dialog.FileName)], "");
                if (registered.Count == 1 && MessageBox.Show(this,
                    $"このExcelは「{registered[0].DisplayName}」として登録済みです。現在の設定を開いて編集しますか？",
                    "登録済み教材", MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes)
                    BeginEditing(registered[0]);
                else if (registered.Count == 0)
                    await SuggestFormatAsync(dialog.FileName);
            }
        }
    }

    private async Task SuggestFormatAsync(string path)
    {
        RegistrationStatusText.Text = "選んだExcelの形式を判定中…";
        try
        {
            var (format, maximum) = await Task.Run(() =>
                WorkbookDiscoveryService.SuggestFormat(path, _configuration.Profiles));
            if (!string.Equals(WorkbookPathTextBox.Text, path, StringComparison.Ordinal) || _editingProfile is not null) return;
            ReferenceProfileComboBox.SelectedItem = format;
            if (maximum > 0) MaximumRangeTextBox.Text = maximum.ToString(CultureInfo.CurrentCulture);
            RegistrationStatusText.Text = format is null
                ? "対応する形式を一意に判定できません。形式を選ぶか、この教材を保留してください。"
                : $"「{format.FinishedLayoutName}」を候補に設定しました。形式・上限を確認して登録してください。";
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or System.Xml.XmlException)
        {
            RegistrationStatusText.Text = $"Excelの形式を確認できません：{exception.Message}";
        }
    }

    private async void Register_Click(object sender, RoutedEventArgs e)
    {
        if (!TryBuildProfile(out var newProfile, out var message) || newProfile is null)
        {
            MessageBox.Show(this, message, "入力内容を確認してください",
                MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        RegisterButton.IsEnabled = false;
        RegistrationStatusText.Text = "Excelの形式を確認しています…";
        try
        {
            var referenceProfile = (ExcelTemplateProfile)ReferenceProfileComboBox.SelectedItem;
            var validation = await ExcelMaterialRegistrationValidator.ValidateAsync(
                WorkbookPathTextBox.Text,
                newProfile);
            if (!validation.IsValid)
            {
                MessageBox.Show(this, validation.Message, "Excelの形式を確認してください",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                RegistrationStatusText.Text = "形式が近い教材を選び直してください";
                return;
            }

            var saved = ExcelTemplateProfileStore.SaveUserProfileUpdates([newProfile]);
            if (!saved.IsValid)
            {
                MessageBox.Show(this, saved.Message, "教材を登録できませんでした",
                    MessageBoxButton.OK, MessageBoxImage.Error);
                RegistrationStatusText.Text = "保存できませんでした";
                return;
            }

            RegisteredDisplayName = newProfile.DisplayName;
            DialogResult = true;
        }
        finally
        {
            RegisterButton.IsEnabled = true;
        }
    }

    private bool TryBuildProfile(
        out ExcelTemplateProfile? profile,
        out string message)
    {
        profile = null;
        message = string.Empty;

        if (ReferenceProfileComboBox.SelectedItem is not ExcelTemplateProfile referenceProfile)
        {
            message = "形式が近い教材を選んでください。";
            return false;
        }

        var displayName = DisplayNameTextBox.Text.Trim();
        if (displayName.Length == 0)
        {
            message = "教材名を入力してください。";
            return false;
        }

        var workbookPath = WorkbookPathTextBox.Text.Trim();
        if (!File.Exists(workbookPath) ||
            !string.Equals(Path.GetExtension(workbookPath), ".xlsm", StringComparison.OrdinalIgnoreCase))
        {
            message = "教材の .xlsm ファイルを選択してください。";
            return false;
        }

        if (!IsInsideMaterialFolder(workbookPath))
        {
            message = "Excelファイルは、最初の画面で追加した教材フォルダーのいずれかに置いてください。";
            return false;
        }

        if (!int.TryParse(MaximumRangeTextBox.Text, out var maximumRange) || maximumRange < 1)
        {
            message = "最大の問題番号を1以上の数字で入力してください。";
            return false;
        }

        if (!int.TryParse(MaximumQuestionCountTextBox.Text, out var maximumQuestionCount) ||
            maximumQuestionCount < 1)
        {
            message = "1回の最大問題数を1以上の数字で入力してください。";
            return false;
        }

        var workbookKeyword = Path.GetFileNameWithoutExtension(workbookPath);
        var otherProfiles = _configuration.Profiles.Where(item =>
            !string.Equals(item.Id, _editingProfile?.Id, StringComparison.OrdinalIgnoreCase)).ToArray();
        var duplicate = otherProfiles.FirstOrDefault(item =>
                string.Equals(item.DisplayName, displayName, StringComparison.OrdinalIgnoreCase) ||
                string.Equals(item.WorkbookNameKeyword, workbookKeyword, StringComparison.OrdinalIgnoreCase) ||
                string.Equals(item.WorkbookFileName, Path.GetFileName(workbookPath), StringComparison.OrdinalIgnoreCase));
        if (duplicate is not null)
        {
            message = $"「{duplicate.DisplayName}」で同じ教材名またはExcelファイルが登録済みです。カタログからその教材を選び「選択教材の登録・修正」で編集してください。";
            return false;
        }

        var keywords = KeywordsTextBox.Text
            .Split(['\r', '\n', ',', '、', ';'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Prepend(displayName)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
        var existingKeywords = otherProfiles
            .SelectMany(item => item.MaterialNameKeywords)
            .Select(NormalizeForComparison)
            .ToHashSet(StringComparer.Ordinal);
        var duplicateKeyword = keywords.FirstOrDefault(keyword =>
            existingKeywords.Contains(NormalizeForComparison(keyword)));
        if (duplicateKeyword is not null)
        {
            message = $"「{duplicateKeyword}」は別の教材ですでに使われている名前です。";
            return false;
        }

        var uniqueSuffix = Guid.NewGuid().ToString("N")[..6];
        var preserveUnitMapping = _editingProfile is not null && referenceProfile.Id == _editingProfile.Id &&
            string.Equals(_editingProfile.WorkbookFileName, Path.GetFileName(workbookPath), StringComparison.OrdinalIgnoreCase);
        if (_editingProfile?.VerifiedInputUnitRanges.Count > 0 && !preserveUnitMapping)
        {
            message = "この教材には検証済みの単元対応表があります。使用Excel・印刷形式を変更する場合は対応表の再確認が必要です。";
            return false;
        }

        profile = referenceProfile with
        {
            Id = _editingProfile?.Id ?? $"custom-{DateTime.UtcNow:yyyyMMddHHmmss}-{uniqueSuffix}",
            DisplayName = displayName,
            WorkbookNameKeyword = workbookKeyword,
            WorkbookFileName = Path.GetFileName(workbookPath),
            VerifiedWorkbookSha256 = preserveUnitMapping && _editingProfile!.VerifiedInputUnitRanges.Count > 0 ? _editingProfile.VerifiedWorkbookSha256 : string.Empty,
            VerifiedAlternativeWorkbooks = new Dictionary<string, string>(),
            ChapterUnitQuestionRanges = new Dictionary<string, int[]>(),
            VerifiedInputUnitRanges = preserveUnitMapping ? _editingProfile!.VerifiedInputUnitRanges : new Dictionary<int, int[]>(),
            UnavailableQuestionNumbers = [],
            AdditionalQuestionCounts = new Dictionary<int, int>(),
            RangeQuestionCounts = new Dictionary<int, int>(),
            WorkbookNameExcludedKeywords = _editingProfile is not null &&
                string.Equals(_editingProfile.WorkbookNameKeyword, workbookKeyword, StringComparison.OrdinalIgnoreCase)
                ? _editingProfile.WorkbookNameExcludedKeywords : [],
            MaterialNameKeywords = keywords,
            ExactMaterialNameOnly = _editingProfile?.ExactMaterialNameOnly ?? false,
            MaximumQuestionNumber = maximumRange,
            MaximumQuestionCount = maximumQuestionCount,
            HeaderTitle = _editingProfile is not null && referenceProfile.Id == _editingProfile.Id
                ? _editingProfile.HeaderTitle : null
        };
        try
        {
            var table = WorkbookQuestionTableAnalyzer.Analyze(workbookPath);
            if (table.IsSupported && WorkbookQuestionTableAnalyzer.CanCombine(profile))
                profile = WorkbookQuestionTableAnalyzer.Apply(profile, table);
            else if (profile.UseConfiguredQuestionTable)
            {
                message = table.Message;
                return false;
            }
        }
        catch (Exception exception) when (exception is IOException or InvalidDataException or InvalidOperationException or System.Xml.XmlException)
        {
            message = $"問題リストの確認に失敗しました：{exception.Message}";
            return false;
        }
        return true;
    }

    private bool IsInsideMaterialFolder(string workbookPath)
    {
        var fullWorkbookPath = Path.GetFullPath(workbookPath);
        return _materialFolders.Any(folder =>
        {
            var folderWithSeparator = Path.TrimEndingDirectorySeparator(folder)
                + Path.DirectorySeparatorChar;
            return fullWorkbookPath.StartsWith(folderWithSeparator, StringComparison.OrdinalIgnoreCase);
        });
    }

    private static string NormalizeForComparison(string value)
    {
        var normalized = value.Normalize(NormalizationForm.FormKC);
        return string.Concat(normalized
            .Where(char.IsLetterOrDigit)
            .Select(char.ToLowerInvariant));
    }

    private void Cancel_Click(object sender, RoutedEventArgs e)
    {
        DialogResult = false;
    }
}
