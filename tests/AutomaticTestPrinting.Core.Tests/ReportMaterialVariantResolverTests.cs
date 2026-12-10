using AutomaticTestPrinting.Core.Models;
using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class ReportMaterialVariantResolverTests : IDisposable
{
    private readonly string _directory = Path.Combine(Path.GetTempPath(), "ATP-Variant-" + Guid.NewGuid().ToString("N"));
    private static readonly IReadOnlyList<ExcelTemplateProfile> Profiles = ExcelTemplateProfileStore.LoadFromFile(Path.Combine(AppContext.BaseDirectory, "materials.json")).Profiles;

    [Theory]
    [InlineData("英単語ターゲット1900", "派生語", "batch-095ddd60f70c477e")]
    [InlineData("システム英単語", "派生語", "batch-034ecc01430e83f7")]
    [InlineData("システム英単語", "派生語のみでお願いします", "batch-034ecc01430e83f7")]
    [InlineData("英単語ターゲット1900", " 派 生 語 ", "batch-095ddd60f70c477e")]
    [InlineData("英熟語ターゲット1000", "穴埋め", "batch-920f5058756fae48")]
    [InlineData("速読英熟語", "穴埋め問題", "batch-0c70593b3159476e")]
    public void Prepare_SelectsTheRegisteredVariantFromNotes(string name, string notes, string id)
    {
        var profile = Profiles.Single(p => p.Id == id);
        Directory.CreateDirectory(_directory);
        File.WriteAllBytes(Path.Combine(_directory, profile.WorkbookFileName), []);
        var result = Prepare(name, notes);
        Assert.True(result.IsValid, result.Message);
        Assert.Equal(id, result.Profile!.Id);
        Assert.Contains(notes.Replace(" ", "", StringComparison.Ordinal).Contains("派生語", StringComparison.Ordinal) ? "派生語" : "穴埋め", result.ResolvedMaterialName!);
        Assert.Contains("備考", result.Message);
    }

    [Theory]
    [InlineData("派生語なし")]
    [InlineData("派生語不要")]
    [InlineData("通常と派生語")]
    [InlineData("派生語25問、通常25問")]
    [InlineData("派生語 / 穴埋め")]
    [InlineData("穴埋め")]
    public void Prepare_DoesNotGuessMixedNegativeOrWrongKinds(string notes)
    {
        var result = Prepare("ターゲット1900", notes);
        Assert.False(result.IsValid);
        Assert.Null(result.Profile);
        Assert.Contains("確認", result.Message);
    }

    [Theory]
    [InlineData("[5訂版]ターゲット1900", "派生語")]
    [InlineData("[五]英単語ターゲット1900", "派生語")]
    [InlineData("旧版速読英熟語", "穴埋め")]
    public void Prepare_DoesNotUseADifferentEdition(string name, string notes)
    {
        var result = Prepare(name, notes);
        Assert.False(result.IsValid);
        Assert.Null(result.Profile);
        Assert.Contains("版", result.Message);
    }

    [Theory]
    [InlineData("システム英単語Basic")]
    [InlineData("システム英単語Ｂａｓｉｃ")]
    [InlineData("中学版システム英単語")]
    public void Prepare_DoesNotSubstituteTheMainSystemBook(string name)
    {
        var result = Prepare(name, "派生語");
        Assert.False(result.IsValid);
        Assert.Null(result.Profile);
    }

    [Fact]
    public void Resolve_RequiresReviewForUnassociatedMultipleCandidates()
    {
        var normal = Profiles.Single(p => p.Id == "target-1900-sixth-edition");
        var one = Profiles.Single(p => p.Id == "batch-095ddd60f70c477e") with { MaterialNameKeywords = [] };
        var two = one with { Id = "other", DisplayName = "別の【6訂版】ターゲット1900派生語", WorkbookFileName = "別の6訂版ターゲット1900派生語.xlsm" };
        var result = ReportMaterialVariantResolver.Resolve(new("ターゲット1900", "1-100", 20, 1, true, MaterialNotes: "派生語"), [normal,one,two], [normal]);
        Assert.True(result.Handled);
        Assert.Null(result.Profile);
        Assert.Contains("複数", result.Message);
    }

    [Fact]
    public void Prepare_DoesNotFallBackWhenOnlyTheNormalWorkbookExists()
    {
        Directory.CreateDirectory(_directory);
        File.WriteAllBytes(Path.Combine(_directory, Profiles.Single(p => p.Id == "target-1900-sixth-edition").WorkbookFileName), []);
        var result = Prepare("ターゲット1900", "派生語");
        Assert.False(result.IsValid);
        Assert.Equal("batch-095ddd60f70c477e", result.Profile!.Id);
        Assert.Null(result.WorkbookPath);
    }

    [Fact]
    public void Resolve_LeavesUnrelatedNotesAndNoNotesUnchanged()
    {
        var profile = Profiles.Single(p => p.Id == "target-1900-sixth-edition");
        foreach (var note in new[] { "", "Chapter3", "前回の続き" })
            Assert.False(ReportMaterialVariantResolver.Resolve(new("ターゲット1900", "1-100", 20, 1, true, MaterialNotes: note), Profiles, [profile]).Handled);
    }

    [Fact]
    public void PdfPreparation_DoesNotHideAVariantInstruction()
    {
        var request = new NormalTestRequestCandidate("ターゲット1900", "1-100", 20, 1, true, MaterialNotes: "派生語");
        var pdf = PdfMaterialCatalog.Prepare(request, [], [new("normal", "ターゲット1900", ["ターゲット1900"], [])]);
        Assert.False(pdf.IsSupported);
    }

    [Theory]
    [InlineData("ターゲット1900", "派生語", "batch-095ddd60f70c477e")]
    [InlineData("システム英単語", "派生語", "batch-034ecc01430e83f7")]
    [InlineData("英熟語ターゲット1000", "穴埋め", "batch-920f5058756fae48")]
    [InlineData("速読英熟語", "穴埋め", "batch-0c70593b3159476e")]
    public void NativeReportNotes_SelectVariantWithoutChangingMaterialName(string name, string note, string expectedId)
    {
        RecognizedWord[] words = [new("次回までの宿題",10,10,140,20,0),
            new("高校英語",380,50,80,20,1),new(name,380,90,80,20,2),new(note,380,125,80,20,3),
            new("月日",10,160,40,20,4),new("1-10",380,160,80,20,4),
            new("テスト作成依頼",10,310,140,20,5),new("5",400,310,40,20,5)];
        var rules = new List<RecognizedTableLine>();
        foreach (var y in new double[] { 40,80,120,150,185,300,340 }) rules.Add(new(300,y,500,y));
        foreach (var x in new double[] { 300,500 }) rules.Add(new(x,40,x,340));
        var request = Assert.Single(ReportTableExtractor.ExtractNormalTestRequests([new(1,0,"",1000,500,words,TableLines:rules)]));
        Assert.Equal(name, request.MaterialName);
        Assert.Equal(note, request.MaterialNotes);
        var resolution = ReportMaterialVariantResolver.Resolve(request, Profiles, ExcelMaterialNameMatcher.FindBestMatches(Profiles, name));
        Assert.Equal(expectedId, resolution.Profile!.Id);
    }

    [Fact]
    public void Prepare_RapidClozeUsesUnitNumbers()
    {
        var profile = Profiles.Single(p => p.Id == "batch-0c70593b3159476e");
        Directory.CreateDirectory(_directory);
        File.WriteAllBytes(Path.Combine(_directory, profile.WorkbookFileName), []);
        var result = Prepare("速読英熟語", "穴埋め");
        Assert.True(result.IsValid, result.Message);
        Assert.Equal(1, result.StartNumber);
        Assert.Equal(profile.VerifiedInputUnitRanges[10][1], result.EndNumber);
        Assert.Equal(875, result.Profile!.MaximumQuestionNumber);
        Assert.Empty(result.Profile.VerifiedInputUnitRanges);
        Assert.Contains("単元1-10", result.Profile.HeaderTitle!);
        Assert.Contains("変換", result.Message);
    }

    [Fact]
    public void Prepare_RapidClozeRejectsWordNumbersOutsideTheUnitRange()
    {
        var request = new NormalTestRequestCandidate("速読英熟語", "75-100", 5, 1, true, MaterialNotes:"穴埋め");
        var result = ExcelTemplateCatalog.Prepare(request, [_directory], profiles: Profiles);
        Assert.False(result.IsValid);
        Assert.Contains("単元番号1-74", result.Message);
    }

    [Fact]
    public void InputUnitRange_HandlesLastUnitAndRejectsGaps()
    {
        var profile = Profiles.Single(p => p.Id == "batch-0c70593b3159476e");
        var result = VerifiedInputUnitRange.Resolve(profile,74,74)!.Value;
        Assert.Equal(863,result.Start);
        Assert.Equal(875,result.End);
        var broken = profile with { VerifiedInputUnitRanges = new Dictionary<int,int[]> { [1] = [1,5], [2] = [7,10] } };
        Assert.Throws<InvalidOperationException>(()=>VerifiedInputUnitRange.Resolve(broken,1,2));
        Assert.Throws<InvalidOperationException>(()=>VerifiedInputUnitRange.Resolve(profile,0,1));
    }

    private ExcelRequestPreparation Prepare(string name, string notes) => ExcelTemplateCatalog.Prepare(
        new(name, name.Contains("速読英熟語", StringComparison.Ordinal) ? "1-10" : "1-100", 20, 1, true, MaterialNotes: notes), [_directory],
        workbookChoicesPath: Path.Combine(_directory, "no-choices.json"),
        // Empty test files exercise routing only; real workbook hashes are checked in integration tests.
        profiles: Profiles.Select(p => p with { VerifiedWorkbookSha256 = "" }).ToArray());

    public void Dispose() { if (Directory.Exists(_directory)) Directory.Delete(_directory, true); }
}
