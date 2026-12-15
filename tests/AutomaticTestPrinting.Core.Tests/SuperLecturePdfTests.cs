using AutomaticTestPrinting.Core.Models;
using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class SuperLecturePdfTests
{
    private static PdfMaterialProfile Profile => SharedMaterialCatalog.CreatePdfProfiles()
        .Single(p => p.Id == "super-lecture-grammar-errors-revised-pdf");

    [Theory]
    [InlineData(1, "1-2")]
    [InlineData(19, "13-14")]
    [InlineData(23, "16-17")]
    [InlineData(31, "21-22")]
    [InlineData(34, "23-24")]
    [InlineData(39, "26-27")]
    [InlineData(40, "27-29")]
    [InlineData(46, "32-33")]
    [InlineData(51, "35")]
    public void ExerciseMapIncludesAllContinuationPages(int number, string pages)
        => Assert.Equal(pages, Profile.Questions.Single(q => q.Number == number).Pages);

    [Fact]
    public void MapCoversEveryExerciseAndPageAndKeepsSharedPages()
    {
        var p = Profile;
        Assert.Contains("大問指定", p.DisplayName);
        Assert.Equal(Enumerable.Range(1, 51), p.Questions.Select(q => q.Number));
        Assert.Equal(Enumerable.Range(1, 35), p.Questions.SelectMany(q =>
            PdfMaterialGenerationService.ParsePages(q.Pages, 35)).Distinct().Order());
        Assert.Equal(p.Questions.Single(q => q.Number == 4).Pages, p.Questions.Single(q => q.Number == 5).Pages);
        Assert.All(p.Questions, q => {
            Assert.Equal(35, q.ExpectedPageCount);
            Assert.Empty(q.AnswerFileName);
            Assert.Contains("改訂版", q.FileName);
            Assert.True(p.VerifiedFileHashes!.ContainsKey(q.FileName));
        });
    }

    [Theory]
    [InlineData("スーパー講義　正誤問題")]
    [InlineData("[改訂版]スーパー講義 英文法・語法 正誤問題")]
    public void ReportAliasesSelectOnlyThisPdf(string name)
    {
        var matches = SharedMaterialCatalog.CreatePdfProfiles().Where(p => p.Aliases.Append(p.DisplayName)
            .Any(a => PdfMaterialProfileStore.NormalizeName(a) == PdfMaterialProfileStore.NormalizeName(name)));
        Assert.Equal(Profile.Id, Assert.Single(matches).Id);
        Assert.True(PdfMaterialCatalog.Prepare(new(name, "1-51", 1, 1, true), []).IsSupported);
        Assert.False(PdfMaterialCatalog.Prepare(new(name, "52-52", 1, 1, true), []).IsValid);
        Assert.False(PdfMaterialCatalog.Prepare(new(name, "1-2", 3, 1, true), []).IsValid);
    }
}
