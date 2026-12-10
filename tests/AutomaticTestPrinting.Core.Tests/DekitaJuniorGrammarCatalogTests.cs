using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class DekitaJuniorGrammarCatalogTests
{
    [Fact]
    public void ChapterRangesIncludeDrillsAndTheFinalExercises()
    {
        var profile = SharedMaterialCatalog.CreatePdfProfiles().Single(p => p.Id == "dekita-junior2-grammar-chapters");
        Assert.Equal(14, profile.Questions.Count);
        Assert.Equal("26-33", profile.Questions.Single(q => q.Number == 7).Pages);
        Assert.Equal("57-60", profile.Questions.Single(q => q.Number == 14).Pages);
        Assert.All(profile.Questions, q => { Assert.Equal(62, q.ExpectedPageCount); Assert.Empty(q.AnswerFileName); });
    }

    [Fact]
    public void SectionAddressesFollowPrintedSectionNumbers()
    {
        var profile = SharedMaterialCatalog.CreatePdfProfiles().Single(p => p.Id == "dekita-junior2-grammar-sections");
        Assert.Equal(33, profile.QuestionAddresses!.Count);
        var number = profile.QuestionAddresses["7_3"];
        Assert.Equal("29-30", profile.Questions.Single(q => q.Number == number).Pages);
        Assert.False(profile.QuestionAddresses.ContainsKey("2_3"));
        var request = PdfMaterialCatalog.Prepare(new("できた！中2英語文法", "2_3", 1, 1, true), []);
        Assert.False(request.IsValid);
        Assert.Contains("章_問番号を対応表で確認できません", request.Message);
        Assert.DoesNotContain("対応表が登録されていません", request.Message);
    }

    [Fact]
    public void ReviewSummaryAndComprehensiveTestsHaveSeparateNumbering()
    {
        var profiles = SharedMaterialCatalog.CreatePdfProfiles();
        Assert.Equal(2, profiles.Single(p => p.Id == "dekita-junior2-grammar-review").Questions.Count);
        Assert.Equal(8, profiles.Single(p => p.Id == "dekita-junior2-grammar-summary").Questions.Count);
        var total = profiles.Single(p => p.Id == "dekita-junior2-grammar-comprehensive");
        Assert.Equal("62,1", total.Questions[0].Pages);
        Assert.Equal([62, 1], PdfMaterialGenerationService.ParsePages(total.Questions[0].Pages, 62));
        Assert.Equal("1-2", total.Questions[1].Pages);
    }

    [Fact]
    public void WholeBookUsesBookOrderAndContainsEveryPhysicalPageOnce()
    {
        var profile = SharedMaterialCatalog.CreatePdfProfiles().Single(p => p.Id == "dekita-junior2-grammar-whole");
        var pages = PdfMaterialGenerationService.ParsePages(Assert.Single(profile.Questions).Pages, 62);
        Assert.Equal(62, pages.Count);
        Assert.Equal(62, pages.Distinct().Count());
        Assert.Equal(3, pages[0]);
        Assert.Equal(2, pages[^1]);
    }

    [Fact]
    public void AmbiguousThreePartRangeIsNotFlattenedIntoAnotherQuestionNumber()
    {
        var result = PdfMaterialCatalog.Prepare(new("できた！中2英語文法", "8-10-1", 1, 1, true), []);
        Assert.False(result.IsValid);
        Assert.Contains("開始番号-終了番号", result.Message);
    }
}
