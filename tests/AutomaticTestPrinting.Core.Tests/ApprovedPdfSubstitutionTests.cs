using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class ApprovedPdfSubstitutionTests
{
    [Theory]
    [InlineData("［六］マーク式基礎問題集漢文")]
    [InlineData("マーク式基礎問題集漢文6訂版")]
    [InlineData("マーク式基礎問題集 漢文（六訂版）")]
    [InlineData("[五訂版]マーク式基礎問題集漢文")]
    public void ApprovedSixthEditionRequestsUseVerifiedFifthEdition(string name)
    {
        var p = Assert.Single(SharedMaterialCatalog.CreatePdfProfiles(), p => p.Aliases.Append(p.DisplayName)
            .Any(a => PdfMaterialProfileStore.NormalizeName(a) == PdfMaterialProfileStore.NormalizeName(name)));
        Assert.Contains("五訂版", p.DisplayName);
        Assert.Equal(17, p.Questions.Count);
        Assert.Equal("11-12", p.Questions[0].Pages);
        Assert.Equal("55-57", p.Questions[^1].Pages);
        Assert.All(p.Questions, q => {
            Assert.Contains("五訂版", q.FileName);
            Assert.Equal(58, q.ExpectedPageCount);
            Assert.Empty(q.AnswerFileName);
            Assert.True(p.VerifiedFileHashes!.ContainsKey(q.FileName));
        });
        var pages = p.Questions.SelectMany(q => PdfMaterialGenerationService.ParsePages(q.Pages, 58)).ToArray();
        Assert.Equal(Enumerable.Range(11, 47), pages);
        Assert.False(PdfMaterialCatalog.Prepare(new(name, "18-18", 1, 1, true), []).IsValid);
        Assert.False(PdfMaterialCatalog.Prepare(new("マーク式基礎問題集漢文七訂版", "1-1", 1, 1, true), []).IsSupported);
    }

    [Fact]
    public void FourthEditionStepUpPdfUsesCompleteUnitsAndDoesNotReplaceExcel()
    {
        var p = Assert.Single(SharedMaterialCatalog.CreatePdfProfiles(), p => p.Id == "step-up-30-fourth-pdf-units");
        Assert.Equal(Enumerable.Range(1, 30), p.Questions.Select(q => q.Number));
        Assert.Equal("2-3", p.Questions[0].Pages);
        Assert.Equal("10-11", p.Questions.Single(q => q.Number == 6).Pages);
        Assert.Equal("29-30", p.Questions.Single(q => q.Number == 24).Pages);
        Assert.Equal("36-37", p.Questions[^1].Pages);
        Assert.Equal(Enumerable.Range(2, 36), p.Questions.SelectMany(q => PdfMaterialGenerationService.ParsePages(q.Pages, 37)));
        Assert.False(PdfMaterialCatalog.Prepare(new("【四訂版】ステップアップノート30", "1-30", 15, 1, true), []).IsSupported);
        var excel = ExcelTemplateProfileStore.LoadDefault().Profiles.Single(p => p.Id == "step-up-30-fourth-basic-units");
        Assert.Equal((1, 221), (VerifiedInputUnitRange.Resolve(excel, 1, 30)!.Value.Start,
            VerifiedInputUnitRange.Resolve(excel, 1, 30)!.Value.End));
    }
}
