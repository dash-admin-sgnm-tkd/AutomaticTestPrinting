using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class LecturerPdfMapsTests
{
    [Theory]
    [InlineData("lecturer-kobun-level2", 26, "3", "33")]
    [InlineData("lecturer-kobun-level3", 10, "1-3", "34-36")]
    [InlineData("lecturer-kobun-level5", 15, "1-3", "37-39")]
    [InlineData("lecturer-modern-level3", 10, "2-6", "56-62")]
    [InlineData("lecturer-modern-level5", 10, "2-6", "52-56")]
    public void ReadingMapsRetainEveryPageThroughTheLastQuestion(string id, int count, string first, string last)
    {
        var profile = Assert.Single(SharedMaterialCatalog.CreatePdfProfiles(), p => p.Id == id);
        Assert.Equal(Enumerable.Range(1, count), profile.Questions.Select(q => q.Number));
        Assert.Equal(first, profile.Questions[0].Pages);
        Assert.Equal(last, profile.Questions[^1].Pages);
        Assert.All(profile.Questions, q => Assert.True(profile.VerifiedFileHashes!.ContainsKey(q.FileName)));
    }

    [Fact]
    public void WasedaRequiresSubjectAndUsesVerifiedGlobalNumbers()
    {
        var entry = Assert.Single(SharedMaterialCatalog.Load().Items, e => e.Id == "lecturer-waseda-course");
        Assert.Equal(4, entry.PdfVariants.Count);
        var result = PdfMaterialCatalog.Prepare(new(entry.DisplayName, "1-5", 1, 1, true), []);
        Assert.False(result.IsValid);
        Assert.Contains("区別して指定", result.Message);
        var kanbun = Assert.Single(entry.PdfVariants, p => p.Id.EndsWith("-kanbun", StringComparison.Ordinal));
        Assert.Equal(Enumerable.Range(11, 8), kanbun.Questions.Select(q => q.Number));
        Assert.Equal("32", kanbun.Questions[0].Pages);
        Assert.Equal("41-42", kanbun.Questions[^1].Pages);
        Assert.Equal("44-46", entry.PdfVariants[3].Questions[0].Pages);
    }

    [Fact]
    public void HistorySeparatesStepsAndDefaultsToBothWithoutSmallQuestionSampling()
    {
        var entry = Assert.Single(SharedMaterialCatalog.Load().Items, e => e.Id == "lecturer-history-basic");
        Assert.Equal(3, entry.PdfVariants.Count);
        Assert.All(entry.PdfVariants, p => Assert.Equal(Enumerable.Range(1, 40), p.Questions.Select(q => q.Number)));
        Assert.Equal("2-3", entry.PdfVariants[0].Questions[0].Pages);
        Assert.Equal("80-81", entry.PdfVariants[0].Questions[^1].Pages);
        Assert.Equal("80", entry.PdfVariants[1].Questions[^1].Pages);
        Assert.Equal("81", entry.PdfVariants[2].Questions[^1].Pages);
        Assert.Contains("日本史基礎問題精講", entry.PdfVariants[0].Aliases);
    }
}
