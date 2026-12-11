using AutomaticTestPrinting.Core.Models;
using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class EnglishStageTestDefaultTests
{
 private static PdfMaterialProfile Stage(string id,string name)=>new(id,name,[],[new(1,id+".pdf","")],true);
 private static readonly PdfMaterialProfile[] Profiles=[
  Stage("reading","段階突破 英語(長文) 2021年度 日大 第2回"),
  Stage("grammar","段階突破 英語(文法) 2021年度 日大 第2回"),
  Stage("other-year","段階突破 英語(長文) 2020年度 日大 第2回"),
  Stage("other-round","段階突破 英語(長文) 2021年度 日大 第1回")];
 [Fact]
 public void GenericEnglishUsesOnlySameYearLevelAndRoundReading()
 {
  Assert.Equal("reading",Assert.Single(EnglishStageTestDefault.FindReading("段階突破 英語 日大 2021年度 第2回",Profiles)).Id);
 }
 [Theory]
 [InlineData("段階突破 英語(文法) 日大 2021年度 第2回")]
 [InlineData("段階突破 英語(長文) 日大 2021年度 第2回")]
 [InlineData("段階突破 英語 日大 2022年度 第2回")]
 [InlineData("段階突破 英語 MARCH 2021年度 第2回")]
 [InlineData("段階突破 英語 日大 第2回")]
 public void DoesNotSubstituteAnExplicitTypeOrDifferentIdentity(string name)=>Assert.Empty(EnglishStageTestDefault.FindReading(name,Profiles));
 [Fact]
 public void BiologyAbbreviationIsExcludedButStageTestsRemainEligible()
 {
  Assert.Contains("生物",TestAutomationPolicy.GetExclusionReason("合格177問",catalog:[])!);
  Assert.Null(TestAutomationPolicy.GetExclusionReason("段階突破 生物 日大 2021年度 第2回",catalog:[]));
 }
}
