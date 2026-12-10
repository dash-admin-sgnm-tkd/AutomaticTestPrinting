using AutomaticTestPrinting.Core.Models;
using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class TuesdayRequestFixTests : IDisposable
{
    [Fact]
    public void ChapterNameUsesExcelWhileNumberedTestsKeepUsingPdf()
    {
        const string name="【改訂版】現代文キーワード読解 テスト";
        Assert.False(PdfMaterialCatalog.Prepare(new(name,"第1部第4章",10,1,true),[]).IsSupported);
        Assert.True(PdfMaterialCatalog.Prepare(new(name,"1-4",1,1,true),[]).IsSupported);
    }
    private readonly string _folder=Path.Combine(Path.GetTempPath(),"TuesdayFix-"+Guid.NewGuid().ToString("N"));
    [Theory]
    [InlineData("第1部第4章",true,73,87)]
    [InlineData("第2部第4章",false,0,0)]
    public void NamedChapterDoesNotGuessAnotherPart(string range,bool valid,int start,int end)
    {
        var p=ExcelTemplateProfileStore.LoadDefault().Profiles.Single(p=>p.Id=="modern-japanese-keyword-meanings");
        Directory.CreateDirectory(_folder);var path=Path.Combine(_folder,p.WorkbookFileName);File.WriteAllBytes(path,[]);
        p=p with{VerifiedWorkbookSha256=WorkbookResolutionService.GetHash(path)};
        var r=ExcelTemplateCatalog.Prepare(new(p.DisplayName,range,10,1,true),[_folder],[path],Path.Combine(_folder,"choices.json"),[p]);
        if(valid)Assert.True(r.IsValid,r.Message);else Assert.False(r.IsValid);
        if(valid){Assert.Equal(start,r.StartNumber);Assert.Equal(end,r.EndNumber);}
    }
    [Fact]
    public void AuxiliaryMeaningProfileFiltersOutUnrelatedGrammarAndTemplateRows()
    {
        var p=ExcelTemplateProfileStore.LoadDefault().Profiles.Single(p=>p.Id=="step-up-30-fourth-auxiliary-meanings");
        var source=new object[222,4];source[0,1]="番号";source[0,2]="問題";source[0,3]="解答";
        for(var n=1;n<=221;n++){source[n,1]=n;source[n,2]="問題";source[n,3]="解答";}
        var rows=ConfiguredQuestionTableReader.Read(source,p,1,221);
        Assert.Equal([91,92,93,94,98,99,100,101,107,108,109,119,120,121,122],rows.Select(q=>q.SourceNumber));
        Assert.Equal(15,UnitQuestionRange.CandidateCount(p,1,221));
        Assert.Equal(8,UnitQuestionRange.CandidateCount(p,90,101));
    }
    [Fact]
    public void StepUpUnitMappingStopsBeforeLeftoverEnglishData()
    {
        var p=ExcelTemplateProfileStore.LoadDefault().Profiles.Single(p=>p.Id=="step-up-30-fourth-basic-units");
        Assert.Equal(30,p.VerifiedInputUnitRanges.Count);
        var r=VerifiedInputUnitRange.Resolve(p,1,30)!.Value;Assert.Equal((1,221),(r.Start,r.End));
    }
    [Fact]
    public void CombiningStepsIsEnabledOnlyForTheConfirmedBook()
    {
        var combined=Assert.Single(SharedMaterialCatalog.Load().Items,p=>p.CombinePdfVariantRanges);
        Assert.Equal("船口のゼロから読み解く最強の現代文",combined.DisplayName);
        Assert.Equal(15,combined.PdfVariants.Sum(p=>p.Questions.Count));
        var specific=PdfMaterialCatalog.Prepare(new(combined.DisplayName,"1-10",1,1,true,MaterialNotes:"STEP2"),[]);
        Assert.False(specific.IsValid);Assert.Contains("備考にSTEP",specific.Message);
    }
    public void Dispose(){if(Directory.Exists(_folder))Directory.Delete(_folder,true);}
}
