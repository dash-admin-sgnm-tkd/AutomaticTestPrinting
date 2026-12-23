using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using AutomaticTestPrinting.Core.Models;

namespace AutomaticTestPrinting.Core.Services;

public static partial class ExcelTemplateCatalog
{
    public static ExcelRequestPreparation Prepare(
        NormalTestRequestCandidate request,
        string? materialFolder) =>
        Prepare(
            request,
            string.IsNullOrWhiteSpace(materialFolder) ? [] : [materialFolder]);

    public static ExcelRequestPreparation Prepare(
        NormalTestRequestCandidate request,
        IReadOnlyCollection<string> materialFolders,
        IReadOnlyList<string>? knownWorkbookCandidates = null,
        string? workbookChoicesPath = null,
        IReadOnlyList<ExcelTemplateProfile>? profiles = null)
    {
        var catalog = profiles is null ? ExcelTemplateProfileStore.LoadDefault() :
            new ExcelTemplateProfileLoadResult(true, "", profiles, "明示的な教材設定");
        if (!catalog.IsValid)
        {
            return new ExcelRequestPreparation(
                false,
                false,
                $"教材設定を読み込めません。{catalog.Message}");
        }

        var lead = LeadLightScience.Resolve(request);
        if (lead.Handled)
        {
            if (lead.Error is not null) return new ExcelRequestPreparation(true, false, lead.Error);
            request = request with { MaterialName = lead.MaterialName! };
        }
        var normalizedMaterialName = NormalizeName(request.MaterialName);
        var (mappedProfile, aliasReview) = ReportExcelAliases.Resolve(catalog.Profiles, request.MaterialName);
        var matches = mappedProfile is null ? ExcelMaterialNameMatcher.FindBestMatches(catalog.Profiles, request.MaterialName) : [mappedProfile];
        var variant = ReportMaterialVariantResolver.Resolve(request, catalog.Profiles, matches);
        if (variant.Handled)
        {
            if (variant.Profile is null) return new ExcelRequestPreparation(true, false, variant.Message);
            matches = [variant.Profile];
        }
        if (matches.Count > 1)
            return new ExcelRequestPreparation(true, false,
                "教材名が複数の登録に一致しています。カタログで教材名・略称を区別してください：" +
                string.Join(" / ", matches.Select(p => p.DisplayName)));
        var profile = matches.Count == 1 ? matches[0] : null;

        if (profile is null)
        {
            if (aliasReview is not null)
                return new ExcelRequestPreparation(true, false, aliasReview);

            try
            {
                var pending = SharedMaterialCatalog.Load().Items.FirstOrDefault(item => item.Kind == "Excel" &&
                    item.Aliases.Append(item.DisplayName).Any(alias => NormalizeName(alias) == normalizedMaterialName));
                if (pending is not null)
                    return new ExcelRequestPreparation(!string.IsNullOrWhiteSpace(pending.RegistrationReviewReason), false,
                        string.IsNullOrWhiteSpace(pending.RegistrationReviewReason)
                            ? "共通カタログにあるExcel教材ですが作成設定は未登録です。「教材カタログ」から使用ファイル・形式・上限を確認して登録してください。"
                            : "教材原本・版の確認が必要です：" + pending.RegistrationReviewReason);
            }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or System.Text.Json.JsonException or ArgumentException)
            {
                return new ExcelRequestPreparation(false, false, $"共通教材カタログを確認してください：{exception.Message}");
            }
            return new ExcelRequestPreparation(
                false,
                false,
                "教材名がExcel・PDFの登録と一致しません。読み取り結果・版・略称を原本と照合し、未登録なら「教材カタログ」または「PDF教材を登録」で設定してください。");
        }

        // The legacy vocabulary sheet has two fixed 50-question areas. Larger
        // requests use the existing paginated table rather than overflowing it.
        if (request.QuestionCount > 100 && profile.Id == "target-1900-sixth-edition")
            profile = profile with { UseStandardQuestionTable = true, UseOriginalWordPairLayout = false,
                OriginalGrammarQuestionsPerPage = 50, OriginalGrammarRowHeight = 30,
                QuestionColumnWidth = 60, AnswerColumnWidth = 120, HeaderTitle = profile.HeaderTitle ?? profile.DisplayName };
        string? namedLabel = null;
        var namedRange = profile.NamedQuestionRanges.SingleOrDefault(p => PdfMaterialProfileStore.NormalizeName(p.Key) == PdfMaterialProfileStore.NormalizeName(request.Range));
        if (namedRange.Value is { Length: 2 })
        {
            namedLabel = namedRange.Key;
            request = request with { Range = $"{namedRange.Value[0]}-{namedRange.Value[1]}" };
            profile = profile with { HeaderTitle = (profile.HeaderTitle ?? profile.DisplayName) + " / " + namedLabel };
        }
        if (ReportRequestExpansion.IsWholeRange(request.Range))
            request = request with { Range = $"{profile.MinimumQuestionNumber}-{profile.MaximumQuestionNumber}" };
        var rangeMatch = RangeRegex().Match(request.Range);
        var structured = ChapterQuestionAddress.IsStructured(request.Range);
        var start = 0; var end = 0;
        WorkbookResolution? addressResolution = null;
        string? addressLabel = null;
        if (structured)
        {
            if (!ChapterQuestionAddress.TryParseRange(request.Range, out var firstAddress, out var lastAddress))
                return new ExcelRequestPreparation(true,false,"章_問番号は「2_3」または「2_3-2_5」の形で指定してください。",profile);
            try
            {
                WorkbookChoiceStore.Load(workbookChoicesPath).TryGetValue(profile.Id,out var choice);
                addressResolution=WorkbookResolutionService.Resolve(materialFolders,profile,choice,knownWorkbookCandidates);
                if(addressResolution.Path is null)
                    return new ExcelRequestPreparation(true,false,addressResolution.Message.Length>0?addressResolution.Message:"章_問番号の照合に使うExcelが見つかりません。教材フォルダーと登録ファイルを確認してください。",profile,
                        WorkbookCandidates:addressResolution.Candidates);
                var address=WorkbookQuestionAddressReader.Resolve(addressResolution.Path,profile,firstAddress,lastAddress);
                (start,end,addressLabel)=(address.Start,address.End,address.Label);
                profile=profile with
                {
                    MinimumQuestionNumber=address.Minimum,MaximumQuestionNumber=address.Maximum,
                    RangeUsesSectionMapping=false,SectionMappingUsesRowPairs=false,QuestionListUsesSectionNumbers=false,
                    SourceRangeColumn="",SourceRangeUsesPrefix=false,ReadNumberedVocabularyDirectly=true,
                    RangeQuestionCounts=new Dictionary<int,int>(),AdditionalQuestionCounts=new Dictionary<int,int>(),
                    VerifiedInputUnitRanges=new Dictionary<int,int[]>(),ChapterUnitQuestionRanges=new Dictionary<string,int[]>(),
                    HeaderTitle=(profile.HeaderTitle??profile.DisplayName)+" / "+address.Label
                };
            }
            catch(Exception exception) when(exception is IOException or InvalidOperationException or UnauthorizedAccessException or System.Xml.XmlException)
            { return new ExcelRequestPreparation(true,false,exception.Message,profile); }
        }
        else if (!rangeMatch.Success ||
            !int.TryParse(rangeMatch.Groups[1].Value, CultureInfo.InvariantCulture, out start) ||
            !int.TryParse(rangeMatch.Groups[2].Value, CultureInfo.InvariantCulture, out end))
        {
            return new ExcelRequestPreparation(
                true,
                false,
                "範囲を「開始番号-終了番号」の形で確認してください。",
                profile);
        }

        var inputStartNumber = start;
        var inputEndNumber = end;
        string? chapterLabel = addressLabel ?? namedLabel;
        try
        {
            if (VerifiedInputUnitRange.Resolve(profile, start, end) is { } unit)
            {
                (start, end, chapterLabel) = (unit.Start, unit.End, unit.Label);
                profile = profile with
                {
                    MinimumQuestionNumber = unit.SourceMinimum, MaximumQuestionNumber = unit.SourceMaximum,
                    VerifiedInputUnitRanges = new Dictionary<int, int[]>(),
                    HeaderTitle = (profile.HeaderTitle ?? profile.DisplayName) + " / " + unit.Label
                };
            }
            if (ChapterUnitRange.Resolve(profile, request.MaterialNotes, start, end) is { } chapter)
            {
                (start, end, chapterLabel) = chapter;
                profile = profile with { HeaderTitle = (profile.HeaderTitle ?? profile.DisplayName) + " / " + chapterLabel };
            }
        }
        catch (InvalidOperationException exception)
        {
            return new ExcelRequestPreparation(true, false, exception.Message, profile);
        }

        if (start < profile.MinimumQuestionNumber || end < start || end > profile.MaximumQuestionNumber)
        {
            return new ExcelRequestPreparation(
                true,
                false,
                $"範囲は{profile.MinimumQuestionNumber}-{profile.MaximumQuestionNumber}内で指定してください。",
                profile,
                StartNumber: start,
                EndNumber: end);
        }

        var availableCount = UnitQuestionRange.CandidateCount(profile,start,end);
        if (availableCount <= 0)
            return new ExcelRequestPreparation(true, false, "指定範囲には有効な問題がありません。開始・終了番号を確認してください。", profile,
                StartNumber: start, EndNumber: end);
        if (request.QuestionCount < 1 ||
            request.QuestionCount > profile.EffectiveMaximumQuestionCount ||
            request.QuestionCount > availableCount)
        {
            var countMessage=$"問題数は1-{Math.Min(profile.EffectiveMaximumQuestionCount, availableCount)}問で指定してください。";
            if(knownWorkbookCandidates is not null && profile.WorkbookFileName.Length>0 &&
                !knownWorkbookCandidates.Any(path=>string.Equals(Path.GetFileName(path),profile.WorkbookFileName,StringComparison.OrdinalIgnoreCase)))
            {
                try
                {
                    WorkbookChoiceStore.Load(workbookChoicesPath).TryGetValue(profile.Id,out var saved);
                    var missing=WorkbookResolutionService.Resolve(materialFolders,profile,saved,knownWorkbookCandidates);
                    if(missing.Path is null)countMessage=$"登録Excel「{profile.WorkbookFileName}」の原本を確認できないため作成できません。教材フォルダーに原本を追加し、作成設定も確認してください。\n{countMessage}";
                }
                catch(Exception exception) when(exception is IOException or UnauthorizedAccessException or System.Text.Json.JsonException)
                {countMessage+="\n使用Excelの確認にも失敗しました："+exception.Message;}
            }
            return new ExcelRequestPreparation(
                true,
                false,
                countMessage,
                profile,
                StartNumber: start,
                EndNumber: end);
        }

        WorkbookResolution resolution;
        try
        {
            WorkbookChoiceStore.Load(workbookChoicesPath).TryGetValue(profile.Id, out var choice);
            resolution = addressResolution ?? WorkbookResolutionService.Resolve(materialFolders, profile, choice, knownWorkbookCandidates);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or System.Text.Json.JsonException)
        {
            return new ExcelRequestPreparation(true, false, exception.Message, profile, StartNumber: start, EndNumber: end);
        }
        var workbookPath = resolution.Path;
        if (workbookPath is null && resolution.Message.Length > 0)
            return new ExcelRequestPreparation(true, false, (variant.Handled ? variant.Message + "\n" : "") + resolution.Message, profile, StartNumber: start,
                EndNumber: end, WorkbookCandidates: resolution.Candidates);
        if (workbookPath is null)
        {
            return new ExcelRequestPreparation(
                true,
                false,
                $"登録したExcel「{(string.IsNullOrEmpty(profile.WorkbookFileName) ? profile.WorkbookNameKeyword + ".xlsm" : profile.WorkbookFileName)}」が見つかりません。まず教材フォルダーの指定と同期を確認してください。改名や差し替えの場合は「登録Excelを変更」で使うファイルを選び直してください。処理を続けるには、この依頼のチェックを外せます。",
                profile,
                StartNumber: start,
                EndNumber: end);
        }

        return new ExcelRequestPreparation(
            true,
            true,
            (variant.Handled ? variant.Message + "\n" : "") + $"Excel連携準備OK：範囲 {start}-{end}／{request.QuestionCount}問／" +
            $"使用Excel：{workbookPath}" +
            (chapterLabel is null ? "" : $"\n入力した{chapterLabel}を、確認済みのExcel連番{start}-{end}へ変換しました。") +
            (PolarisSubquestionExpander.Supports(profile)
                ? $"\n元の連番 {start}-{end} を小問へ分割して抽選します（候補 {availableCount}問）。" : "") +
            (profile.GroupDuplicateQuestionNumbers ? $"\n元の単語番号で範囲を指定し、派生語の候補 {availableCount}問から抽選します。" : "") +
            (profile.SectionMappingUsesRowPairs ? "\nこの教材は単元番号で範囲を指定します。対応表から単語番号へ変換します。" : "") +
            (profile.SourceRangeColumn.Length>0 ? "\nこの教材はテーマ番号で範囲を指定します。各テーマに含まれる問題から抽選します。" : "") +
            (resolution.Message.Length > 0 ? $"\n{resolution.Message}" : ""),
            profile,
            workbookPath,
            start,
            end,
            resolution.Candidates,
            variant.MaterialName, InputStartNumber: inputStartNumber, InputEndNumber: inputEndNumber);
    }

    private static string NormalizeName(string value)
    {
        var normalized = value.Normalize(NormalizationForm.FormKC);
        return string.Concat(normalized
            .Where(char.IsLetterOrDigit)
            .Select(char.ToLowerInvariant));
    }

    [GeneratedRegex(@"^\s*(\d+)\s*[-ー〜～~–—]\s*(\d+)\s*$")]
    private static partial Regex RangeRegex();
}
