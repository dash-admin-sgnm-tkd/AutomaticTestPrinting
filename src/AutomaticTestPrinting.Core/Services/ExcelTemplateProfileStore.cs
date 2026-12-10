using System.Reflection;
using System.Text.Json;
using AutomaticTestPrinting.Core.Models;

namespace AutomaticTestPrinting.Core.Services;

public static class ExcelTemplateProfileStore
{
    public const string DefaultFileName = "materials.json";

    private const string EmbeddedResourceName =
        "AutomaticTestPrinting.Core.Configuration.materials.json";

    private static readonly JsonSerializerOptions SerializerOptions = new()
    {
        AllowTrailingCommas = true,
        PropertyNameCaseInsensitive = true,
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        ReadCommentHandling = JsonCommentHandling.Skip,
        WriteIndented = true
    };

    private static readonly object CacheLock = new();
    private static ExcelTemplateProfileLoadResult? _cachedDefault;

    public static string UserConfigurationPath => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "AutomaticTestPrinting",
        DefaultFileName);

    public static ExcelTemplateProfileLoadResult LoadDefault()
    {
        lock (CacheLock)
        {
            return _cachedDefault ??= LoadDefaultCore();
        }
    }

    public static ExcelTemplateProfileLoadResult ReloadDefault()
    {
        lock (CacheLock)
        {
            return _cachedDefault = LoadDefaultCore();
        }
    }

    public static ExcelTemplateProfileLoadResult LoadFromFile(string path)
    {
        if (string.IsNullOrWhiteSpace(path))
        {
            return Failure("教材設定ファイルの場所が指定されていません。", path);
        }

        try
        {
            using var stream = File.OpenRead(path);
            return Load(stream, path);
        }
        catch (FileNotFoundException)
        {
            return Failure($"教材設定ファイルが見つかりません：{path}", path);
        }
        catch (UnauthorizedAccessException)
        {
            return Failure($"教材設定ファイルを読み取れません：{path}", path);
        }
        catch (IOException exception)
        {
            return Failure(
                $"教材設定ファイルの読み取りに失敗しました：{exception.Message}",
                path);
        }
    }

    public static ExcelTemplateProfileLoadResult SaveUserProfiles(
        IReadOnlyList<ExcelTemplateProfile> profiles)
    {
        var configuration = new ExcelTemplateConfiguration
        {
            SchemaVersion = 1,
            Materials = profiles
        };
        var validationMessage = Validate(configuration);
        if (validationMessage is not null)
        {
            return Failure(validationMessage, UserConfigurationPath);
        }

        var path = UserConfigurationPath;
        var temporaryPath = $"{path}.{Guid.NewGuid():N}.tmp";
        try
        {
            var directory = Path.GetDirectoryName(path)
                ?? throw new InvalidOperationException("教材設定の保存先を作成できません。");
            Directory.CreateDirectory(directory);

            if (File.Exists(path))
            {
                File.Copy(path, $"{path}.backup", true);
            }
            File.WriteAllText(
                temporaryPath,
                JsonSerializer.Serialize(configuration, SerializerOptions));
            File.Move(temporaryPath, path, true);

            lock (CacheLock)
            {
                _cachedDefault = LoadDefaultCore();
                return _cachedDefault;
            }
        }
        catch (UnauthorizedAccessException)
        {
            return Failure("教材設定を保存する権限がありません。", path);
        }
        catch (IOException exception)
        {
            return Failure($"教材設定を保存できませんでした：{exception.Message}", path);
        }
        finally
        {
            try
            {
                File.Delete(temporaryPath);
            }
            catch (IOException)
            {
            }
            catch (UnauthorizedAccessException)
            {
            }
        }
    }

    public static ExcelTemplateProfileLoadResult SaveUserProfileUpdates(IReadOnlyList<ExcelTemplateProfile> updates)
    {
        // Read the actual override file, not a custom-ID subset of the merged catalog.
        // Built-in IDs can have user overrides, which must survive later registrations.
        var user = File.Exists(UserConfigurationPath) ? LoadFromFile(UserConfigurationPath) : null;
        if (user is not null && !user.IsValid) return user;
        return SaveUserProfiles(ExcelMaterialEditingService.Upsert(user?.Profiles ?? [], updates));
    }

    private static ExcelTemplateProfileLoadResult LoadDefaultCore()
    {
        var externalPath = Path.Combine(AppContext.BaseDirectory, DefaultFileName);
        ExcelTemplateProfileLoadResult baseConfiguration;
        if (File.Exists(externalPath))
        {
            baseConfiguration = LoadFromFile(externalPath);
        }
        else
        {
            var assembly = Assembly.GetExecutingAssembly();
            using var stream = assembly.GetManifestResourceStream(EmbeddedResourceName);
            baseConfiguration = stream is null
                ? Failure("内蔵の教材設定を読み込めませんでした。アプリを再配置してください。", externalPath)
                : Load(stream, "内蔵設定");
        }

        if (!baseConfiguration.IsValid || !File.Exists(UserConfigurationPath))
        {
            return baseConfiguration;
        }

        var userConfiguration = LoadFromFile(UserConfigurationPath);
        if (!userConfiguration.IsValid)
        {
            return userConfiguration;
        }

        var merged = baseConfiguration.Profiles
            .Concat(userConfiguration.Profiles)
            .GroupBy(profile => profile.Id, StringComparer.OrdinalIgnoreCase)
            .Select(group => group.Last())
            .ToArray();
        return new ExcelTemplateProfileLoadResult(
            true,
            $"教材設定を{merged.Length}件読み込みました。",
            merged,
            $"{baseConfiguration.Source} + {userConfiguration.Source}");
    }

    private static ExcelTemplateProfileLoadResult Load(Stream stream, string source)
    {
        try
        {
            var configuration = JsonSerializer.Deserialize<ExcelTemplateConfiguration>(
                stream,
                SerializerOptions);
            if (configuration is null)
            {
                return Failure("教材設定ファイルが空です。", source);
            }

            var validationMessage = Validate(configuration);
            return validationMessage is null
                ? new ExcelTemplateProfileLoadResult(
                    true,
                    $"教材設定を{configuration.Materials.Count}件読み込みました。",
                    configuration.Materials,
                    source)
                : Failure(validationMessage, source);
        }
        catch (JsonException exception)
        {
            return Failure(
                $"教材設定ファイルの形式が正しくありません：{exception.Message}",
                source);
        }
    }

    private static string? Validate(ExcelTemplateConfiguration configuration)
    {
        if (configuration.SchemaVersion != 1)
        {
            return $"教材設定のschemaVersionは1を指定してください（現在：{configuration.SchemaVersion}）。";
        }

        if (configuration.Materials is null || configuration.Materials.Count == 0)
        {
            return "教材設定が1件も登録されていません。";
        }

        var duplicateId = configuration.Materials
            .Where(profile => !string.IsNullOrWhiteSpace(profile.Id))
            .GroupBy(profile => profile.Id, StringComparer.OrdinalIgnoreCase)
            .FirstOrDefault(group => group.Count() > 1)?.Key;
        if (duplicateId is not null)
        {
            return $"教材ID「{duplicateId}」が重複しています。";
        }

        foreach (var profile in configuration.Materials)
        {
            if (profile.NamedQuestionRanges is null || profile.IncludedQuestionNumbers is null ||
                ((profile.NamedQuestionRanges.Count > 0 || profile.IncludedQuestionNumbers.Count > 0) &&
                 (profile.VerifiedWorkbookSha256.Length != 64 || !profile.VerifiedWorkbookSha256.All(Uri.IsHexDigit))) ||
                profile.NamedQuestionRanges.Any(p => string.IsNullOrWhiteSpace(p.Key) || p.Value is null || p.Value.Length != 2 ||
                    p.Value[0] < profile.MinimumQuestionNumber || p.Value[1] < p.Value[0] || p.Value[1] > profile.MaximumQuestionNumber) ||
                profile.NamedQuestionRanges.Keys.Select(PdfMaterialProfileStore.NormalizeName).Distinct().Count() != profile.NamedQuestionRanges.Count ||
                (profile.NamedQuestionRanges.Count > 0 && profile.VerifiedInputUnitRanges is { Count: > 0 }) ||
                profile.IncludedQuestionNumbers.Any(n => n < profile.MinimumQuestionNumber || n > profile.MaximumQuestionNumber) ||
                profile.IncludedQuestionNumbers.Distinct().Count() != profile.IncludedQuestionNumbers.Count ||
                (profile.IncludedQuestionNumbers.Count > 0 && !profile.UseStandardQuestionTable))
                return "名前付き範囲・出題対象番号と検証済みExcelの設定を確認してください。";
            if (profile.VerticalJapaneseQuestionsPerPage is < 1 or > VerticalJapaneseQuestionLayout.MaximumColumns)
                return "国語の縦書きレイアウトは1ページ1〜25問で指定してください。";
            if (!string.IsNullOrEmpty(profile.WorkbookFileName) &&
                (profile.WorkbookFileName != Path.GetFileName(profile.WorkbookFileName) ||
                 profile.WorkbookFileName.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 ||
                 !profile.WorkbookFileName.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase)))
                return "使用Excelはパスではなく.xlsmのファイル名だけを指定してください。";
            if (profile.VerifiedAlternativeWorkbooks is null || profile.VerifiedAlternativeWorkbooks.Any(pair =>
                string.IsNullOrWhiteSpace(pair.Key) || pair.Key != Path.GetFileName(pair.Key) ||
                !pair.Key.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase) || pair.Value is null ||
                pair.Value.Length != 64 || !pair.Value.All(Uri.IsHexDigit)))
                return "検証済みExcel候補のファイル名または内容照合値が正しくありません。";
            var name = string.IsNullOrWhiteSpace(profile.DisplayName)
                ? profile.Id
                : profile.DisplayName;
            if (profile.VerifiedInputUnitRanges is null || (profile.VerifiedInputUnitRanges.Count > 0 &&
                (profile.VerifiedWorkbookSha256.Length != 64 || !profile.VerifiedWorkbookSha256.All(Uri.IsHexDigit) ||
                 profile.RangeUsesSectionMapping || profile.QuestionListUsesSectionNumbers || profile.SourceRangeColumn.Length > 0 ||
                 profile.ChapterUnitQuestionRanges.Count > 0 ||
                 profile.MaximumQuestionNumber > 100000 || profile.MinimumQuestionNumber < 1 ||
                 profile.VerifiedInputUnitRanges.Count != profile.MaximumQuestionNumber - profile.MinimumQuestionNumber + 1 ||
                 profile.VerifiedInputUnitRanges.Any(pair => pair.Key < profile.MinimumQuestionNumber || pair.Key > profile.MaximumQuestionNumber ||
                    pair.Value is null || pair.Value.Length != 2 || pair.Value[0] < 1 || pair.Value[1] < pair.Value[0] || pair.Value[1] > 100000) ||
                 profile.VerifiedInputUnitRanges.OrderBy(pair => pair.Key).Zip(profile.VerifiedInputUnitRanges.OrderBy(pair => pair.Key).Skip(1),
                    (a,b) => a.Value[1]+1 != b.Value[0]).Any(invalid => invalid))))
                return $"教材「{name}」の単元対応表と検証済みファイルの内容照合値を確認してください。";
            if (profile.ChapterUnitQuestionRanges is null || profile.ChapterUnitQuestionRanges.Any(pair =>
                pair.Value is null || pair.Value.Length != 2 || pair.Value[0] < 1 || pair.Value[1] < pair.Value[0] ||
                pair.Value[1] > profile.MaximumQuestionNumber) ||
                (profile.ChapterUnitQuestionRanges.Count > 0 && (profile.VerifiedWorkbookSha256.Length != 64 ||
                    !profile.VerifiedWorkbookSha256.All(Uri.IsHexDigit))))
                return $"教材「{name}」の章・単元対応表と検証済みファイルの内容照合値を確認してください。";
            if (string.IsNullOrWhiteSpace(profile.Id) ||
                string.IsNullOrWhiteSpace(profile.DisplayName) ||
                string.IsNullOrWhiteSpace(profile.WorkbookNameKeyword) ||
                profile.MaterialNameKeywords is null ||
                profile.MaterialNameKeywords.Count == 0 ||
                profile.MaterialNameKeywords.Any(string.IsNullOrWhiteSpace) ||
                profile.WorkbookNameExcludedKeywords is null ||
                profile.WorkbookNameExcludedKeywords.Any(string.IsNullOrWhiteSpace) ||
                profile.MinimumQuestionNumber < 1 ||
                profile.MaximumQuestionNumber < profile.MinimumQuestionNumber ||
                profile.MaximumQuestionCount < 1 ||
                string.IsNullOrWhiteSpace(profile.WorkingSheetName) ||
                string.IsNullOrWhiteSpace(profile.QuestionListSheetName) ||
                string.IsNullOrWhiteSpace(profile.TeacherSheetName) ||
                string.IsNullOrWhiteSpace(profile.StudentSheetName))
            {
                return $"教材「{name}」に必須設定の不足または不正な数値があります。";
            }

            if (!profile.RangeUsesSectionMapping &&
                (string.IsNullOrWhiteSpace(profile.RangeStartCell) ||
                 string.IsNullOrWhiteSpace(profile.RangeEndCell)))
            {
                return $"教材「{name}」の範囲入力セルが設定されていません。";
            }

            if (profile.RangeUsesSectionMapping &&
                string.IsNullOrWhiteSpace(profile.SectionMappingSheetName))
            {
                return $"教材「{name}」の範囲対応表シートが設定されていません。";
            }

            if ((profile.UseOriginalGrammarLayout || profile.UsePortraitReadingLayout || profile.UseStandardQuestionTable) &&
                (profile.OriginalGrammarQuestionsPerPage < 1 || profile.OriginalGrammarQuestionsPerPage > (profile.UseStandardQuestionTable ? 50 : 25) ||
                 !double.IsFinite(profile.OriginalGrammarRowHeight) || profile.OriginalGrammarRowHeight <= 0))
            {
                return $"教材「{name}」の1ページあたりの問題数または行の高さが不正です。";
            }
            if (profile.UsePortraitReadingLayout && profile.UseLandscapeReadingLayout)
                return $"教材「{name}」の縦向き・横向きの指定が重複しています。";
            if ((profile.UseStandardQuestionTable || profile.UseConfiguredQuestionTable) && new[] { profile.SourceNumberColumn, profile.SourceQuestionColumn, profile.SourceAnswerColumn }
                .Append(profile.SourceDisplayNumberColumn).Append(profile.SourceRangeColumn).Where(column => column.Length > 0).Any(column => column.Length != 1 || column[0] < 'A' || column[0] > 'H'))
                return $"教材「{name}」の元データの列はA〜Hで指定してください。";
            if (profile.UseConfiguredQuestionTable && (!WorkbookQuestionTableAnalyzer.CanCombine(profile) ||
                profile.SourceNumberColumn == profile.SourceQuestionColumn || profile.SourceNumberColumn == profile.SourceAnswerColumn ||
                profile.SourceQuestionColumn == profile.SourceAnswerColumn))
                return $"教材「{name}」の共通リスト設定と印刷形式・番号単位が一致しません。";
            if (profile.UseStandardQuestionTable &&
                (profile.SourceNumberColumn == profile.SourceQuestionColumn || profile.SourceNumberColumn == profile.SourceAnswerColumn ||
                 profile.SourceQuestionColumn == profile.SourceAnswerColumn || !double.IsFinite(profile.StandardTableTopMargin) ||
                 profile.StandardTableTopMargin is < 12 or > 100 || profile.OriginalGrammarRowHeight > 409))
                return $"教材「{name}」の問題・解答の列、余白または行の高さを確認してください。";
            if (profile.QuestionExpansionProfileId.Length > 0 && !PolarisSubquestionExpander.Supports(profile.QuestionExpansionProfileId))
                return $"教材「{name}」の小問分割方式に対応していません。";
            if ((profile.SectionMappingUsesRowPairs && !profile.RangeUsesSectionMapping) ||
                (profile.SourceRangeUsesPrefix && profile.SourceRangeColumn.Length==0))
                return $"教材「{name}」の単元・テーマ番号の指定が不正です。";
            if (profile.UseOriginalWordPairLayout &&
                (profile.OriginalWordPairQuestionsPerPage is < 1 or > 50 ||
                 profile.OriginalWordPairFormatRows is < 1 or > 50 ||
                 profile.MaximumQuestionCount > profile.OriginalWordPairQuestionsPerPage * 2 ||
                 !double.IsFinite(profile.OriginalWordPairRowHeight) || profile.OriginalWordPairRowHeight <= 0))
            {
                return $"教材「{name}」の英単語レイアウトの問題数または行の高さが不正です。";
            }

            if (profile.UseWideAnswerLayout &&
                (profile.QuestionColumnWidth <= 0 ||
                 profile.AnswerColumnWidth <= 0 ||
                 profile.OutputRowHeight <= 0))
            {
                return $"教材「{name}」のPDFレイアウト設定が正しくありません。";
            }
        }

        return null;
    }

    private static ExcelTemplateProfileLoadResult Failure(string message, string? source) =>
        new(false, message, [], source ?? string.Empty);
}
