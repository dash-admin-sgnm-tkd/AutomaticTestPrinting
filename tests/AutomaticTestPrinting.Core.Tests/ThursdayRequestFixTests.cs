using AutomaticTestPrinting.Core.Models;
using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class ThursdayRequestFixTests
{
    [Fact]
    public void ExplicitRangesWithEachCountSurviveWrappedDigits()
    {
        var request=new NormalTestRequestCandidate("世界史一問一答（東進★３～２）","3292-4251",0,1,true,RequestDetails:"3292-3771,3772-4 / 251各50問");
        var rows=ReportRequestExpansion.Expand(request);
        Assert.Equal(["3292-3771","3772-4251"],rows.Select(x=>x.Range));
        Assert.All(rows,x=>Assert.Equal(50,x.QuestionCount));
        Assert.Equal(request.RequestDetails,rows[0].RequestDetails);
    }
    [Theory]
    [InlineData("3292-3771,4251-3772各50問")]
    [InlineData("3292-3771,3772-4251各50問以外")]
    public void AmbiguousOrReversedRangesRemainForReview(string details)
    {
        var request=new NormalTestRequestCandidate("世界史","3292-4251",0,1,true,RequestDetails:details);
        Assert.Equal(request,Assert.Single(ReportRequestExpansion.Expand(request)));
    }
}
