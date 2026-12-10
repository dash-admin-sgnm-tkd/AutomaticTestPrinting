using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class ExplicitReportRequestTests
{
    [Theory]
    [InlineData("1-60の中から30", "1-60", 30)]
    [InlineData("８０１～１０００から５０題", "801-1000", 50)]
    public void ReadsOneExplicitRangeAndCount(string text, string expectedRange, int expectedCount)
    {
        Assert.True(ExplicitReportRequest.TryReadSingleSelection(text, out var range, out var count));
        Assert.Equal(expectedRange, range);
        Assert.Equal(expectedCount, count);
    }

    [Theory]
    [InlineData("通常25派生語25")]
    [InlineData("9-20から50問57-60から25問")]
    [InlineData("問題番号21-40でテスト作成お願いします")]
    [InlineData("60-1から30")]
    public void DoesNotGuessCompoundOrIncompleteInstructions(string text) =>
        Assert.False(ExplicitReportRequest.TryReadSingleSelection(text, out _, out _));
}
