using AutomaticTestPrinting.Core.Models;
using AutomaticTestPrinting.Core.Services;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class WednesdayRequestFixTests : IDisposable
{
    [Fact]
    public void WholeRangeKeepsInputUnitNumbersSeparateFromInternalQuestionNumbers()
    {
        var p=ExcelTemplateProfileStore.LoadDefault().Profiles.Single(p=>p.Id=="step-up-30-fourth-basic-units");
        Directory.CreateDirectory(_folder);var path=Path.Combine(_folder,p.WorkbookFileName);File.WriteAllBytes(path,[]);
        p=p with{VerifiedWorkbookSha256=WorkbookResolutionService.GetHash(path)};
        var ready=ExcelTemplateCatalog.Prepare(new(p.DisplayName,"全範囲",25,1,true),[_folder],[path],profiles:[p]);
        Assert.True(ready.IsValid,ready.Message);Assert.Equal(30,ready.InputEndNumber);Assert.Equal(221,ready.EndNumber);
    }
    private readonly string _folder=Path.Combine(Path.GetTempPath(),"WednesdayFix-"+Guid.NewGuid().ToString("N"));
    [Fact]
    public void ConfirmationAppliesOnlyToTheExactUnchangedReportAndRequest()
    {
        Directory.CreateDirectory(_folder);var path=Path.Combine(_folder,"report.pdf");File.WriteAllText(path,"confirmed contents");
        var request=new NormalTestRequestCandidate("Vintage4thEdition","14-16",25,1,true);
        var rule=new ConfirmedReportInstruction(WorkbookResolutionService.GetHash(path),request.MaterialName,request.Range,25,"Vintage章指定","第14章-第16章");
        Assert.Equal(rule.ResolvedRange,Assert.Single(ConfirmedReportInstructions.Apply(path,[request],[rule])).Range);
        Assert.Equal(request,Assert.Single(ConfirmedReportInstructions.Apply(path,[request],[rule with{QuestionCount=20}])));
        File.WriteAllText(path,"different report contents");
        Assert.Equal(request,Assert.Single(ConfirmedReportInstructions.Apply(path,[request],[rule])));
    }
    [Fact]
    public void PhysicalPageCountsSelectTwoPagesRatherThanTwoMultiPageQuestions()
    {
        Directory.CreateDirectory(_folder);var source=Path.Combine(_folder,"source.pdf");
        using(var pdf=new PdfDocument()){for(var i=0;i<4;i++)pdf.AddPage();pdf.Save(source);}
        var profile=new PdfMaterialProfile("test","PDF教材",[],[new(1,"source.pdf","1-2"),new(2,"source.pdf","3-4")]);
        var request=new NormalTestRequestCandidate("PDF教材","1-2",2,1,true,UsePdfPageCount:true);
        var ready=PdfMaterialCatalog.Prepare(request,[_folder],[profile],[source]);
        Assert.True(ready.IsValid,ready.Message);Assert.Equal(4,ready.Questions!.Count);
        Assert.All(ready.Questions,q=>Assert.DoesNotContain('-',q.Pages));
        var generated=PdfMaterialCatalog.Generate(new("検証","PDF教材","1-2",2,"report.pdf",1,PdfQuestions:ready.Questions),_folder);
        using var output=PdfReader.Open(generated.ProblemPdfPath,PdfDocumentOpenMode.Import);Assert.Equal(2,output.PageCount);
    }
    [Fact]
    public void DrillAddressesKeepSectionBoundariesAndExcludeEntranceExercises()
    {
        var p=Assert.Single(SharedMaterialCatalog.CreatePdfProfiles(),p=>p.Id=="verified-pdf-20261210-intro-reading-drill-main");
        Assert.Equal(33,p.Questions.Count);Assert.Equal("23-24",p.Questions.Single(q=>q.Number==p.QuestionAddresses!["2_6"]).Pages);
        Assert.Equal("65-66",p.Questions[^1].Pages);Assert.All(p.Questions,q=>Assert.Equal(69,q.ExpectedPageCount));
    }
    public void Dispose(){if(Directory.Exists(_folder))Directory.Delete(_folder,true);}
}
