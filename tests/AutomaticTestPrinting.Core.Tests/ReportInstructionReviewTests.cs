using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class ReportInstructionReviewTests
{
    [Theory]
    [InlineData("0-0","25","25","登録Excelが見つかりません。")]
    [InlineData("1-2027","25","25","範囲は1-2024内で指定してください。")]
    [InlineData("17","25","25","範囲を「開始番号-終了番号」の形で確認してください。")]
    [InlineData("4,9,10章","25","25","範囲を「開始番号-終了番号」の形で確認してください。")]
    [InlineData("1-5","","1章","問題数を確定できません。")]
    public void FlagsConcreteInstructionsToVerify(string range,string count,string details,string validation)=>
        Assert.NotEmpty(ReportInstructionReview.GetReason(range,count,details,false,false,validation));

    [Theory]
    [InlineData("1-10","25","25","登録Excelが見つかりません。")]
    [InlineData("1-10","25","25","教材名が登録と一致しません。")]
    [InlineData("8,11,まとめ9","","PDF2枚","依頼欄を確認してください。")]
    [InlineData("I~II","100","100","範囲を「開始番号-終了番号」の形で確認してください。")]
    [InlineData("1-1700","","100 日本語→英語でお願いします","依頼欄を確認してください。")]
    [InlineData("0-0","","①1-7から５０問","依頼欄を確認してください。")]
    [InlineData("0-0","","1~3章から25問","依頼欄を確認してください。")]
    public void UnsupportedFeaturesAndMissingMaterialsDoNotBecomeStaffErrors(string range,string count,string details,string validation)=>
        Assert.Empty(ReportInstructionReview.GetReason(range,count,details,false,false,validation));

    [Fact]
    public void ValidAndPolicyExcludedRequestsAreNotFlagged()
    {
        Assert.Empty(ReportInstructionReview.GetReason("0-0","25","25",true,false,""));
        Assert.Empty(ReportInstructionReview.GetReason("0-0","25","25",false,true,"数学は対象外"));
    }
    [Fact]
    public void CsvGroupsByTeacherAndCountsReportsSeparatelyFromRequests()
    {
        var first=new InstructionReviewRow("講師 A","report1.json","生徒\"X","教材","0-0","25","25\n依頼","","範囲を確認","修正済み");
        var second=first with{TeacherName="講師A",MaterialName="別の教材",CurrentState="要確認"};
        var normal=first with{SourcePath="report2.json",Reason=""};
        var csv=ReportInstructionReview.CreateCsv([first,second,normal]);
        Assert.Contains("\"講師 A\",\"1\",\"2\",\"2\",\"3\",\"1\"",csv.Summary);
        Assert.Contains("\"生徒\"\"X\"",csv.Details);Assert.Contains("25\n依頼",csv.Details);
        Assert.DoesNotContain("report2.json",csv.Details);
    }
    [Fact]
    public void UnknownTeachersAreExplicitAndExcelFormulasRemainText()
    {
        var row=new InstructionReviewRow("","report.json","=1+1","教材","0-0","25","+cmd","","確認","要確認");
        var csv=ReportInstructionReview.CreateCsv([row]);
        Assert.Contains("講師名未取得",csv.Summary);Assert.Contains("\"'=1+1\"",csv.Details);Assert.Contains("\"'+cmd\"",csv.Details);
    }
}
