using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class WinningSummerCatalogTests
{
    [Theory]
    [InlineData("english1",6)]
    [InlineData("japanese1",6)]
    [InlineData("japanese2",7)]
    public void SourceUnitNumbersKeepCompletePagesAndBlankAnswerFile(string suffix,int count)
    {
        var p=SharedMaterialCatalog.CreatePdfProfiles().Single(p=>p.Id=="verified-pdf-20261210-winning-"+suffix);
        Assert.Equal(count,p.Questions.Count);
        Assert.Equal(Enumerable.Range(1,count),p.Questions.Select(q=>q.Number));
        Assert.All(p.Questions,q=>{
            Assert.Equal(q.Number.ToString(System.Globalization.CultureInfo.InvariantCulture),q.Pages);
            Assert.Equal(count,q.ExpectedPageCount);
            Assert.Empty(q.AnswerFileName);
        });
        Assert.Equal(64,Assert.Single(p.VerifiedFileHashes!).Value.Length);
    }
}
