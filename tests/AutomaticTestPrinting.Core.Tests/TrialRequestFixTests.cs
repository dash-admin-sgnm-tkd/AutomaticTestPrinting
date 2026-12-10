using AutomaticTestPrinting.Core.Models;
using AutomaticTestPrinting.Core.Services;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class TrialRequestFixTests : IDisposable
{
    private readonly string _folder=Path.Combine(Path.GetTempPath(),"TrialRequestFix-"+Guid.NewGuid().ToString("N"));
    private ExcelRequestPreparation Prepare(ExcelTemplateProfile profile,NormalTestRequestCandidate request)
    {
        Directory.CreateDirectory(_folder);
        var file=Path.Combine(_folder,profile.WorkbookFileName);File.WriteAllBytes(file,[]);
        return ExcelTemplateCatalog.Prepare(request,[_folder],[file],Path.Combine(_folder,"choices.json"),[profile]);
    }
    [Fact]
    public void TwoHundredWordRequestUsesFourFiftyQuestionPages()
    {
        var p=ExcelTemplateProfileStore.LoadDefault().Profiles.Single(p=>p.Id=="target-1900-sixth-edition");
        var r=Prepare(p,new("英単語ターゲット1900","1-800",200,1,true));
        Assert.True(r.IsValid,r.Message);Assert.True(r.Profile!.UseStandardQuestionTable);
        Assert.Equal(50,r.Profile.OriginalGrammarQuestionsPerPage);Assert.Equal(200,r.Profile.EffectiveMaximumQuestionCount);
    }
    [Theory]
    [InlineData("kanji-master-1800-fourth-writing-a",432)]
    [InlineData("kanji-master-1800-fourth-writing-b",480)]
    public void WholeRangeUsesOnlyTheMatchedBooksBounds(string id,int last)
    {
        var p=ExcelTemplateProfileStore.LoadDefault().Profiles.Single(p=>p.Id==id);
        var r=Prepare(p,new(p.DisplayName,"全範囲",15,1,true));
        Assert.True(r.IsValid,r.Message);Assert.Equal(1,r.StartNumber);Assert.Equal(last,r.EndNumber);
    }
    [Fact]
    public void UnitNumberProfileKeepsTheOriginalWordNumberProfileSeparate()
    {
        var ps=ExcelTemplateProfileStore.LoadDefault().Profiles;
        var mapped=ReportExcelAliases.Resolve(ps,"速読英単語上級編改訂第５版").Profile;
        Assert.NotNull(mapped);Assert.Equal("rapid-reading-vocabulary-advanced-fifth-units",mapped.Id);
        var span=VerifiedInputUnitRange.Resolve(mapped,25,36)!.Value;
        Assert.Equal((629,960),(span.Start,span.End));
        var old=ps.Single(p=>p.Id=="rapid-reading-vocabulary-advanced-fifth");
        Assert.Empty(old.VerifiedInputUnitRanges);Assert.Equal(1255,old.MaximumQuestionNumber);
    }
    [Fact]
    public void WholeChapterPreparationAndGenerationSelectEveryChapter()
    {
        Directory.CreateDirectory(_folder);var source=Path.Combine(_folder,"chapters.pdf");
        using(var pdf=new PdfDocument()){for(var i=0;i<4;i++)pdf.AddPage();pdf.Save(source);}
        var p=new PdfMaterialProfile("chapters","章教材",[],Enumerable.Range(1,4).Select(n=>new PdfQuestionMapping(n,"chapters.pdf",n.ToString(System.Globalization.CultureInfo.InvariantCulture))).ToArray(),PrintWholeRange:true);
        var r=PdfMaterialCatalog.Prepare(new("章教材","1-4",15,1,true),[_folder],[p],[source]);
        Assert.True(r.IsValid,r.Message);Assert.Equal(4,r.EffectiveQuestionCount);Assert.Contains("全4章",r.Message);
        var output=PdfMaterialCatalog.Generate(new("検証","章教材","1-4",r.EffectiveQuestionCount!.Value,"report.pdf",1,PdfQuestions:r.Questions),_folder);
        using var result=PdfReader.Open(output.ProblemPdfPath,PdfDocumentOpenMode.Import);Assert.Equal(4,result.PageCount);
        Assert.False(PdfMaterialCatalog.Prepare(new("章教材","1-4",15,1,true),[_folder],[p with{PrintWholeRange=false}],[source]).IsValid);
    }
    public void Dispose(){if(Directory.Exists(_folder))Directory.Delete(_folder,true);}
}
