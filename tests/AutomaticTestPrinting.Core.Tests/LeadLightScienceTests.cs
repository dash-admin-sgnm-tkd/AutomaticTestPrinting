using AutomaticTestPrinting.Core.Models;
using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class LeadLightScienceTests
{
    [Theory]
    [InlineData("リードLightノート 化学", "高校化学")]
    [InlineData("リードライトノート化学基礎", "高校化学基礎")]
    [InlineData("リードLightノート 生物基礎・生物", "高校生物")]
    [InlineData("★[新課程](基本・総合・巻末)リードLightノート生物_20240207本部", "高校生物")]
    [InlineData("四訂版 リードLightノート 化学基礎 基礎CHECK", "高校化学")]
    public void OnlyLeadLightChemistryAndBiologyBypassSubjectExclusion(string name, string subject)
        => Assert.Null(TestAutomationPolicy.GetExclusionReason(name, subject, []));

    [Theory]
    [InlineData("セミナー化学", "高校化学")]
    [InlineData("リードLightノート物理", "高校物理")]
    [InlineData("リードLightノート化学の解説を使う別教材", "高校化学")]
    [InlineData("リードLightノート 化学", "高校数学")]
    [InlineData("リードLightノート 化学", "高校生物")]
    [InlineData("リードLightノート 生物", "高校化学")]
    [InlineData("リードLightノート 生物の類題", "高校生物")]
    public void OtherBooksAndConflictingSubjectsRemainExcluded(string name, string subject)
        => Assert.NotNull(TestAutomationPolicy.GetExclusionReason(name, subject, []));

    [Theory]
    [InlineData("リードライトノート化学基礎", "高校化学基礎", "", "リードLightノート 化学基礎", 187)]
    [InlineData("リードLightノート化学基礎・化学", "高校化学", "", "リードLightノート 化学", 339)]
    [InlineData("リードLightノート生物基礎・生物", "高校生物基礎", "用語CHECK", "リードLightノート 生物基礎 用語CHECK", 75)]
    [InlineData("リードLightノート生物", "高校生物", "用語CHECK", "リードLightノート 生物 用語CHECK", 173)]
    [InlineData("【四訂版】(Let's try)リードLightノート化学基礎_20220824本部", "高校化学基礎", "", "四訂版 リードLightノート 化学基礎", 177)]
    public void ResolvesGradeAndVariantWithoutUsingWrongWorkbook(string name, string subject, string notes, string expected, int maximum)
    {
        var request = new NormalTestRequestCandidate(name, "1-5", 5, 1, true, subject, MaterialNotes: notes);
        var resolution = LeadLightScience.Resolve(request);
        Assert.Null(resolution.Error);
        Assert.Equal(expected, resolution.MaterialName);
        var p = Assert.Single(ExcelMaterialNameMatcher.FindBestMatches(ExcelTemplateProfileStore.LoadDefault().Profiles, expected));
        Assert.Equal(maximum, p.MaximumQuestionNumber);
        Assert.Equal(5, p.OriginalGrammarQuestionsPerPage);
        var preparation = ExcelTemplateCatalog.Prepare(request, []);
        Assert.True(preparation.IsSupported);
        Assert.Equal(p.Id, preparation.Profile?.Id);
    }

    [Theory]
    [InlineData("リードLightノート生物基礎・生物", "", "")]
    [InlineData("リードLightノート化学基礎・化学", "高校化学基礎・化学", "")]
    [InlineData("リードLightノート生物", "高校生物", "通常と用語CHECK")]
    [InlineData("リードLightノート化学", "高校化学", "用語CHECK")]
    public void AmbiguousGradeAndMixedInstructionsRequireReview(string name, string subject, string notes)
    {
        var request = new NormalTestRequestCandidate(name, "1-5", 5, 1, true, subject, MaterialNotes: notes);
        Assert.NotNull(LeadLightScience.Resolve(request).Error);
        Assert.False(ExcelTemplateCatalog.Prepare(request, []).IsValid);
    }

    [Fact]
    public void LongBiologyUsesAdaptivePagesAndAllOriginalFilesAreRegistered()
    {
        var profiles = ExcelTemplateProfileStore.LoadDefault().Profiles.Where(p => p.WorkbookFileName
            .Contains("リードLightノート", StringComparison.Ordinal)).ToArray();
        Assert.Equal(12, profiles.Length);
        Assert.Equal(2, profiles.Count(p => p.UseAdaptiveGrammarPagination));
        Assert.All(profiles.Where(p => p.UseAdaptiveGrammarPagination), p => {
            Assert.Contains("生物", p.DisplayName);
            Assert.DoesNotContain("CHECK", p.DisplayName);
            Assert.Equal(5, p.OriginalGrammarQuestionsPerPage);
        });
        foreach (var profile in profiles)
        {
            Assert.NotEmpty(profile.VerifiedWorkbookSha256);
            Assert.Contains(SharedMaterialCatalog.Load().Items, e => e.Kind == "Excel" &&
                e.DisplayName == profile.DisplayName && e.FileNames.Contains(profile.WorkbookFileName));
        }
    }
}
