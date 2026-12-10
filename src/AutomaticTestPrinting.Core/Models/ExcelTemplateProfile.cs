namespace AutomaticTestPrinting.Core.Models;

public sealed record ExcelTemplateProfile
{
    public string Id { get; init; } = string.Empty;
    public string DisplayName { get; init; } = string.Empty;
    public string WorkbookNameKeyword { get; init; } = string.Empty;
    public string WorkbookFileName { get; init; } = string.Empty;
    public string VerifiedWorkbookSha256 { get; init; } = string.Empty;
    public IReadOnlyDictionary<string, string> VerifiedAlternativeWorkbooks { get; init; } = new Dictionary<string, string>();
    public IReadOnlyList<string> WorkbookNameExcludedKeywords { get; init; } = [];
    public IReadOnlyList<string> MaterialNameKeywords { get; init; } = [];
    public bool ExactMaterialNameOnly { get; init; }
    public int MaximumQuestionNumber { get; init; }
    public int MinimumQuestionNumber { get; init; } = 1;
    public int MaximumQuestionCount { get; init; }
    public string WorkingSheetName { get; init; } = string.Empty;
    public string RangeStartCell { get; init; } = string.Empty;
    public string RangeEndCell { get; init; } = string.Empty;
    public string QuestionListSheetName { get; init; } = string.Empty;
    public string TeacherSheetName { get; init; } = string.Empty;
    public string StudentSheetName { get; init; } = string.Empty;
    public bool UseWideAnswerLayout { get; init; }
    public bool UseStackedQuestionAnswerLayout { get; init; }
    public bool RangeUsesSectionMapping { get; init; }
    public string? SectionMappingSheetName { get; init; }
    public bool SectionMappingUsesGridPairs { get; init; }
    public bool SectionMappingUsesRowPairs { get; init; }
    public bool SourceHasSeparateDisplayNumber { get; init; }
    public bool QuestionListUsesSectionNumbers { get; init; }
    public bool UseOriginalGrammarLayout { get; init; }
    public bool UseLandscapeReadingLayout { get; init; }
    public bool UsePortraitReadingLayout { get; init; }
    public bool UseStandardQuestionTable { get; init; }
    public bool UseConfiguredQuestionTable { get; init; }
    public string SourceNumberColumn { get; init; } = "B";
    public string SourceDisplayNumberColumn { get; init; } = "";
    public string SourceQuestionColumn { get; init; } = "C";
    public string SourceAnswerColumn { get; init; } = "D";
    public string SourceRangeColumn { get; init; } = "";
    public bool SourceRangeUsesPrefix { get; init; }
    public IReadOnlyDictionary<int, int> RangeQuestionCounts { get; init; } = new Dictionary<int, int>();
    public IReadOnlyDictionary<string, int[]> ChapterUnitQuestionRanges { get; init; } = new Dictionary<string, int[]>();
    public IReadOnlyDictionary<int, int[]> VerifiedInputUnitRanges { get; init; } = new Dictionary<int, int[]>();
    public IReadOnlyDictionary<string, int[]> NamedQuestionRanges { get; init; } = new Dictionary<string, int[]>();
    public IReadOnlyList<int> IncludedQuestionNumbers { get; init; } = [];
    public bool RightAlignTableText { get; init; }
    public double StandardTableTopMargin { get; init; } = 54;
    public IReadOnlyList<int> UnavailableQuestionNumbers { get; init; } = [];
    public string QuestionExpansionProfileId { get; init; } = "";
    public bool GroupDuplicateQuestionNumbers { get; init; }
    public IReadOnlyDictionary<int, int> AdditionalQuestionCounts { get; init; } = new Dictionary<int, int>();
    public bool UseOriginalWordPairLayout { get; init; }
    public bool NormalizeWordPairColumns { get; init; }
    public int OriginalWordPairQuestionsPerPage { get; init; } = 50;
    public int OriginalWordPairFormatRows { get; init; } = 50;
    public double OriginalWordPairRowHeight { get; init; } = 31.2;
    public bool UseKanjiWritingLayout { get; init; }
    public bool UseKanjiReadingLayout { get; init; }
    public int VerticalJapaneseQuestionsPerPage { get; init; } = 25;
    public bool ReadNumberedVocabularyDirectly { get; init; }
    public int OriginalGrammarQuestionsPerPage { get; init; } = 25;
    public bool UseAdaptiveGrammarPagination { get; init; }
    public double OriginalGrammarRowHeight { get; init; } = 61.5;
    public double QuestionColumnWidth { get; init; } = 18;
    public double AnswerColumnWidth { get; init; } = 72;
    public double OutputRowHeight { get; init; } = 30;
    public bool AutoFitOutputRows { get; init; }
    public string TeacherHeaderText { get; init; } = "解答";
    public string StudentHeaderText { get; init; } = "問題";
    public string? HeaderTitle { get; init; }
    public bool FitToSinglePageTall { get; init; }
    public string FinishedLayoutId { get; init; } = string.Empty;
    public string FinishedLayoutName { get; init; } = string.Empty;

    [System.Text.Json.Serialization.JsonIgnore]
    public bool UsesDirectGrammarQuestions => FinishedLayoutId == "grammar-choice" &&
        !RangeUsesSectionMapping && !QuestionListUsesSectionNumbers &&
        (!SourceHasSeparateDisplayNumber || UseOriginalGrammarLayout);

    [System.Text.Json.Serialization.JsonIgnore]
    public bool UsesDirectReadingQuestions => (UseLandscapeReadingLayout || UsePortraitReadingLayout) &&
        !RangeUsesSectionMapping && !QuestionListUsesSectionNumbers;

    [System.Text.Json.Serialization.JsonIgnore]
    public int EffectiveMaximumQuestionCount => UsesDirectGrammarQuestions && !UseOriginalGrammarLayout
        ? 100 : Math.Min(MaximumQuestionCount, 200);
}

public sealed record ExcelRequestPreparation(
    bool IsSupported,
    bool IsValid,
    string Message,
    ExcelTemplateProfile? Profile = null,
    string? WorkbookPath = null,
    int? StartNumber = null,
    int? EndNumber = null,
    IReadOnlyList<string>? WorkbookCandidates = null,
    string? ResolvedMaterialName = null, int? InputStartNumber = null, int? InputEndNumber = null);
