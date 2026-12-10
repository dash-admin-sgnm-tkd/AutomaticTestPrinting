using System.IO.Compression;
using System.Xml.Linq;
using AutomaticTestPrinting.Core.Models;
using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class WorkbookQuestionTableAnalyzerTests : IDisposable
{
    private readonly string _folder = Path.Combine(Path.GetTempPath(), "ATP-Table-" + Guid.NewGuid().ToString("N"));
    private static readonly XNamespace Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    [Fact]
    public void Analyze_UsesContentInsteadOfEmptyNumberRows()
    {
        var data = WorkbookQuestionTableAnalyzer.Analyze(Create());
        Assert.True(data.IsSupported, data.Message);
        Assert.Equal(2, data.MaximumNumber);
        Assert.Equal(2, data.QuestionCount);
        Assert.Equal("B", data.NumberColumn);
    }

    [Fact]
    public void Analyze_RecognizesLegacyAColumn()
    {
        var data = WorkbookQuestionTableAnalyzer.Analyze(Create(legacy: true));
        Assert.True(data.IsSupported, data.Message);
        Assert.Equal("A", data.NumberColumn);
        Assert.Equal("B", data.QuestionColumn);
        Assert.Equal("C", data.AnswerColumn);
        Assert.Equal("テスト用", data.StudentSheetName);
    }

    [Fact]
    public void Analyze_RecognizesReverseFromWorkingReferences()
    {
        var data = WorkbookQuestionTableAnalyzer.Analyze(Create(reverse: true));
        Assert.True(data.IsSupported, data.Message);
        Assert.True(data.IsReversed);
        Assert.Equal("D", data.QuestionColumn);
        Assert.Equal("C", data.AnswerColumn);
        var profile = WorkbookQuestionTableAnalyzer.Apply(Layout(), data);
        var questions = ConfiguredQuestionTableReader.Read(new object[,] {
            { "乱数", "番号", "単語", "訳" }, { "", 1, "word", "語句" } }, profile, 1, 2);
        var q = Assert.Single(questions);
        Assert.Equal("語句", q.Question);
        Assert.Equal("word", q.Answer);
    }

    [Theory]
    [InlineData("duplicate")]
    [InlineData("image")]
    [InlineData("mapping")]
    [InlineData("formula")]
    [InlineData("unknown-direction")]
    public void Analyze_LeavesAmbiguousOrUnsupportedDataForReview(string issue)
    {
        var data = WorkbookQuestionTableAnalyzer.Analyze(Create(issue: issue));
        Assert.False(data.IsSupported);
        Assert.NotEmpty(data.Message);
    }

    [Fact]
    public void Apply_PreservesFinishedLayoutAndRejectsAnOversizedRange()
    {
        var data = WorkbookQuestionTableAnalyzer.Analyze(Create(legacy: true));
        var profile = WorkbookQuestionTableAnalyzer.Apply(Layout(), data);
        Assert.True(profile.UseOriginalWordPairLayout);
        Assert.Equal("word-pair-list", profile.FinishedLayoutId);
        Assert.Equal(50, profile.OriginalWordPairQuestionsPerPage);
        Assert.Equal("単語リスト", profile.QuestionListSheetName);
        Assert.True(profile.UseConfiguredQuestionTable);
        Assert.Throws<InvalidOperationException>(() => WorkbookQuestionTableAnalyzer.Apply(Layout() with { MaximumQuestionNumber = 999 }, data));
        Assert.Throws<InvalidOperationException>(() => WorkbookQuestionTableAnalyzer.Apply(Layout() with { RangeUsesSectionMapping = true }, data));
    }

    [Fact]
    public void Validate_RejectsChangedDirection()
    {
        var forward = WorkbookQuestionTableAnalyzer.Analyze(Create());
        var reverse = WorkbookQuestionTableAnalyzer.Analyze(Create(reverse: true));
        var profile = WorkbookQuestionTableAnalyzer.Apply(Layout(), forward);
        WorkbookQuestionTableAnalyzer.Validate(profile, forward);
        Assert.Throws<InvalidOperationException>(() => WorkbookQuestionTableAnalyzer.Validate(profile, reverse));
    }

    [Fact]
    public void ProfileRoundTrip_PreservesTheSourceDirection()
    {
        var data = WorkbookQuestionTableAnalyzer.Analyze(Create(reverse: true));
        var profile = WorkbookQuestionTableAnalyzer.Apply(Layout() with { MaterialNameKeywords = ["検証教材"] }, data);
        var path = Path.Combine(_folder, "profiles.json");
        File.WriteAllText(path, System.Text.Json.JsonSerializer.Serialize(new { schemaVersion = 1, materials = new[] { profile } },
            System.Text.Json.JsonSerializerOptions.Web));
        var loaded = ExcelTemplateProfileStore.LoadFromFile(path);
        Assert.True(loaded.IsValid, loaded.Message);
        var saved = Assert.Single(loaded.Profiles);
        Assert.True(saved.UseConfiguredQuestionTable);
        Assert.Equal("D", saved.SourceQuestionColumn);
        Assert.Equal("C", saved.SourceAnswerColumn);
        WorkbookQuestionTableAnalyzer.Validate(saved, data);
    }

    [Fact]
    public void Discover_CombinesLegacySourceWithExistingWordLayout()
    {
        Create(legacy: true);
        var candidate = Assert.Single(WorkbookDiscoveryService.Discover(_folder, [Layout()]).Candidates);
        Assert.True(candidate.CanRegister);
        Assert.Equal(2, candidate.SuggestedMaximumQuestionNumber);
        Assert.NotNull(candidate.QuestionTable);
        Assert.Equal("word-pair-list", candidate.SuggestedFormatId);
    }

    [Fact]
    public void Discover_DoesNotTreatAnotherFileWithTheSameKeywordAsRegistered()
    {
        var path = Create();
        var result = WorkbookDiscoveryService.Discover(_folder, [Layout() with
        {
            WorkbookNameKeyword = "新しい英単語", WorkbookFileName = "新しい英単語_通常版.xlsm"
        }]);
        Assert.Single(result.Candidates);
        Assert.Equal(0, result.RegisteredWorkbookCount);
    }

    [Fact]
    public void Discover_AddsDatesWhenEditionsHaveTheSameSuggestedName()
    {
        File.Move(Create(), Path.Combine(_folder, "新しい英単語_20260101本部.xlsm"));
        File.Move(Create(), Path.Combine(_folder, "新しい英単語_20260201本部.xlsm"));
        var candidates = WorkbookDiscoveryService.Discover(_folder, [Layout()]).Candidates;
        Assert.Equal(2, candidates.Count);
        Assert.Equal(2, candidates.Select(c => c.SuggestedDisplayName).Distinct().Count());
        Assert.All(candidates, c => Assert.Contains("2026", c.SuggestedDisplayName));
    }

    [Fact]
    public void Analyze_IgnoresPhoneticRunsInHeaders()
    {
        var data = WorkbookQuestionTableAnalyzer.Analyze(Create(issue: "phonetic"));
        Assert.True(data.IsSupported, data.Message);
    }

    private static ExcelTemplateProfile Layout() => new()
    {
        Id = "layout", DisplayName = "単語形式", WorkbookNameKeyword = "登録済みの教材",
        WorkingSheetName = "作業シート", QuestionListSheetName = "問題解答リスト",
        TeacherSheetName = "講師用", StudentSheetName = "生徒用",
        UseOriginalWordPairLayout = true, FinishedLayoutId = "word-pair-list",
        MaximumQuestionNumber = 2, MaximumQuestionCount = 100
    };

    private string Create(bool legacy = false, bool reverse = false, string issue = "")
    {
        Directory.CreateDirectory(_folder);
        var path = Path.Combine(_folder, "新しい英単語-" + Guid.NewGuid().ToString("N") + ".xlsm");
        var source = legacy ? "単語リスト" : "問題解答リスト";
        string[] names = [source, legacy ? "作業シート１" : "作業シート", "講師用", legacy ? "テスト用" : "生徒用"];
        if (issue == "mapping") names = [.. names, "対応リスト"];
        using var zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Write(string name, XDocument doc) { using var stream = zip.CreateEntry(name).Open(); doc.Save(stream); }
        XNamespace rel = "http://schemas.openxmlformats.org/package/2006/relationships";
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        Write("xl/workbook.xml", new(new XElement(Ns + "workbook", new XElement(Ns + "sheets",
            names.Select((name, n) => new XElement(Ns + "sheet", new XAttribute("name", name), new XAttribute(r + "id", "s" + n)))))));
        Write("xl/_rels/workbook.xml.rels", new(new XElement(rel + "Relationships", names.Select((_, n) =>
            new XElement(rel + "Relationship", new XAttribute("Id", "s" + n), new XAttribute("Target", "worksheets/s" + n + ".xml"))))));
        XElement Cell(string address, object value, bool formula = false) => new(Ns + "c", new XAttribute("r", address),
            value is string && !formula ? new XAttribute("t", "inlineStr") : null,
            formula ? new XElement(Ns + "f", value) : value is string ? new XElement(Ns + "is", new XElement(Ns + "t", value)) : new XElement(Ns + "v", value));
        var ncol = legacy ? "A" : "B"; var qcol = legacy ? "B" : "C"; var acol = legacy ? "C" : "D";
        var table = new XElement(Ns + "sheetData",
            new XElement(Ns + "row", new XAttribute("r", 1), Cell(ncol + "1", "番号"), Cell(qcol + "1", "単語"), Cell(acol + "1", "訳")),
            new XElement(Ns + "row", new XAttribute("r", 2), Cell(ncol + "2", 1), Cell(qcol + "2", issue == "formula" ? "CONCAT(1,2)" : "first", issue == "formula"), Cell(acol + "2", "最初")),
            new XElement(Ns + "row", new XAttribute("r", 3), Cell(ncol + "3", issue == "duplicate" ? 1 : 2), Cell(qcol + "3", "second"), Cell(acol + "3", "次")),
            new XElement(Ns + "row", new XAttribute("r", 4), Cell(ncol + "4", 9999)));
        if (issue == "phonetic")
            table.Descendants(Ns + "c").First().Element(Ns + "is")!.Add(
                new XElement(Ns + "rPh", new XElement(Ns + "t", "バンゴウ")));
        Write("xl/worksheets/s0.xml", new(new XElement(Ns + "worksheet", table, issue == "image" ? new XElement(Ns + "drawing") : null)));
        var working = new XElement(Ns + "sheetData");
        if (issue != "unknown-direction")
        {
            if (legacy) working.Add(new XElement(Ns + "row", Cell("B1", "単語"), Cell("C1", "訳")));
            else working.Add(new XElement(Ns + "row", Cell("B2", $"VLOOKUP(A2,{source}!A:D,{(reverse ? 4 : 3)},FALSE)", true), Cell("C2", $"VLOOKUP(A2,{source}!A:D,{(reverse ? 3 : 4)},FALSE)", true)));
        }
        Write("xl/worksheets/s1.xml", new(new XElement(Ns + "worksheet", working)));
        for (var n = 2; n < names.Length; n++) Write($"xl/worksheets/s{n}.xml", new(new XElement(Ns + "worksheet")));
        return path;
    }

    public void Dispose() => Directory.Delete(_folder, true);
}
