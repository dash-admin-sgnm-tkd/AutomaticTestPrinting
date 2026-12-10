using System.IO.Compression;
using System.Xml.Linq;
using AutomaticTestPrinting.Core.Models;
using AutomaticTestPrinting.Core.Services;
using PdfSharp.Pdf;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class ChapterQuestionAddressTests : IDisposable
{
    private readonly string _folder=Path.Combine(Path.GetTempPath(),"ATP-Address-"+Guid.NewGuid().ToString("N"));
    private static readonly XNamespace Ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    [Theory]
    [InlineData("2_3","2_3","2_3")]
    [InlineData("2_3-2_5","2_3","2_5")]
    [InlineData("２＿３〜３＿２","2_3","3_2")]
    public void ParseAndEditorKeepChapterAndQuestionSeparate(string input,string first,string last)
    {
        Assert.True(ChapterQuestionAddress.TryParseRange(input,out var start,out var end));
        Assert.Equal(first,start);Assert.Equal(last,end);
        Assert.Equal((first,last),ChapterQuestionAddress.SplitForEditing(input));
    }

    [Theory]
    [InlineData("2_3-25")]
    [InlineData("2__3")]
    [InlineData("1_2_3")]
    public void InvalidAddressesAreNotFlattenedIntoNumbers(string range)
    {
        Assert.True(ChapterQuestionAddress.IsStructured(range));
        Assert.False(ChapterQuestionAddress.TryParseRange(range,out _,out _));
    }

    [Fact]
    public void NativeReportPreservesUnderscores()
    {
        RecognizedWord[] words=[new("次回までの宿題",10,10,140,20,0),new("高校英語",380,50,80,20,1),
            new("章教材",380,90,80,20,2),new("月日",10,160,40,20,3),new("2_3〜2_4",380,160,80,20,3),
            new("テスト作成依頼",10,310,140,20,4),new("1",400,310,40,20,4)];
        var rules=new List<RecognizedTableLine>();
        foreach(var y in new double[]{40,80,120,150,185,300,340})rules.Add(new(300,y,500,y));
        foreach(var x in new double[]{300,500})rules.Add(new(x,40,x,340));
        var request=Assert.Single(ReportTableExtractor.ExtractNormalTestRequests([new(1,0,"",1000,500,words,TableLines:rules)]));
        Assert.Equal("2_3-2_4",request.Range);
    }

    [Fact]
    public void ExcelUsesDisplayNumberInsteadOfConcatenatingDigits()
    {
        var profile=CreateWorkbook(false);
        var result=ExcelTemplateCatalog.Prepare(new("章教材","2_3-2_4",1,1,true),[_folder],
            workbookChoicesPath:Path.Combine(_folder,"no-choices.json"),profiles:[profile]);
        Assert.True(result.IsValid,result.Message);
        Assert.Equal(5,result.StartNumber);Assert.Equal(6,result.EndNumber);
        Assert.Contains("2_3",result.Message);
    }

    [Fact]
    public void ExcelReadsAnExplicitChapterQuestionCorrespondenceTable()
    {
        var profile=CreateWorkbook(true);
        var result=ExcelTemplateCatalog.Prepare(new("章教材","2_3",1,1,true),[_folder],profiles:[profile]);
        Assert.True(result.IsValid,result.Message);
        Assert.Equal(5,result.StartNumber);Assert.Equal(6,result.EndNumber);
    }

    [Fact]
    public void ExcelRejectsAnUnmappedAddress()
    {
        var profile=CreateWorkbook(false);
        var result=ExcelTemplateCatalog.Prepare(new("章教材","2_9-2_10",1,1,true),[_folder],profiles:[profile]);
        Assert.False(result.IsValid);Assert.Contains("対応表",result.Message);
    }

    [Fact]
    public void WorkbookAddressCacheRefreshesWhenTheFileChanges()
    {
        var profile=CreateWorkbook(false);var path=Path.Combine(_folder,"chapter.xlsm");
        Assert.Equal(5,WorkbookQuestionAddressReader.Resolve(path,profile,"2_3","2_3").Start);
        using(var zip=ZipFile.Open(path,ZipArchiveMode.Update))
        {
            var entry=zip.GetEntry("xl/worksheets/s0.xml")!;
            XDocument xml;using(var stream=entry.Open())xml=XDocument.Load(stream);
            xml.Descendants(Ns+"c").Single(c=>(string?)c.Attribute("r")=="C4").Element(Ns+"is")!.Element(Ns+"t")!.Value="2-3";
            xml.Descendants(Ns+"c").Single(c=>(string?)c.Attribute("r")=="C6").Element(Ns+"is")!.Element(Ns+"t")!.Value="3-1";
            entry.Delete();using var output=zip.CreateEntry("xl/worksheets/s0.xml").Open();xml.Save(output);
        }
        File.SetLastWriteTimeUtc(path,DateTime.UtcNow.AddSeconds(2));
        Assert.Equal(3,WorkbookQuestionAddressReader.Resolve(path,profile,"2_3","2_3").Start);
    }

    [Fact]
    public void PdfUsesTheRegisteredAddress()
    {
        Directory.CreateDirectory(_folder);
        using(var doc=new PdfDocument()){doc.AddPage();doc.Save(Path.Combine(_folder,"source.pdf"));}
        var profile=new PdfMaterialProfile("chapter","章PDF",[],[new(5,"source.pdf","1",ExpectedPageCount:1)],
            QuestionAddresses:new Dictionary<string,int>{{"2_3",5}});
        var result=PdfMaterialCatalog.Prepare(new("章PDF","2_3",1,1,true),[_folder],[profile]);
        Assert.True(result.IsValid,result.Message);
        Assert.Equal(5,Assert.Single(result.Questions!).Number);
        var noMapping=PdfMaterialCatalog.Prepare(new("章PDF","2_3",1,1,true),[_folder],[profile with{QuestionAddresses=null}]);
        Assert.False(noMapping.IsValid);Assert.Contains("連結",noMapping.Message);
    }

    [Fact]
    public void RangesRejectMissingQuestionsAndReversedOrder()
    {
        var map=new Dictionary<string,int[]>{{"1_1",[1,1]},{"1_3",[2,2]}};
        Assert.Throws<InvalidOperationException>(()=>ChapterQuestionAddress.Resolve(map,"1_1","1_3"));
        Assert.Throws<InvalidOperationException>(()=>ChapterQuestionAddress.Resolve(map,"1_3","1_1"));
    }

    [Fact]
    public void AccessBasicCountsExamplesBeforeRegularQuestions()
    {
        var entry=SharedMaterialCatalog.Load().Items.Single(i=>i.Id=="shared-pdf-357");
        Assert.Equal(16,entry.Questions.Count);
        Assert.Equal("1-2",entry.Questions.Single(q=>q.Number==1).Pages);
        Assert.Equal("9-11",entry.Questions.Single(q=>q.Number==4).Pages);
        Assert.Equal("12-14",entry.Questions.Single(q=>q.Number==5).Pages);
        Assert.Equal("47-51",entry.Questions.Single(q=>q.Number==16).Pages);
    }

    [Fact]
    public void FunaguchiStepAddressesIncludeTheMissingFifthQuestionAndSharedPages()
    {
        var entry=SharedMaterialCatalog.Load().Items.Single(i=>i.Id=="shared-pdf-346");
        var step1=entry.PdfVariants.Single(v=>v.Id.EndsWith("step1",StringComparison.Ordinal));
        var step2=entry.PdfVariants.Single(v=>v.Id.EndsWith("step2",StringComparison.Ordinal));
        Assert.Equal(5,step1.Questions.Count);
        Assert.Equal(5,step1.QuestionAddresses!["1_5"]);
        Assert.Equal("1-2",step1.Questions.Single(q=>q.Number==2).Pages);
        Assert.Equal("3-4",step1.Questions.Single(q=>q.Number==4).Pages);
        Assert.Equal("12-14",step2.Questions.Single(q=>q.Number==7).Pages);
        Assert.Equal("14-16",step2.Questions.Single(q=>q.Number==8).Pages);
        Assert.Equal(3,step2.QuestionAddresses!["2_3"]);
    }

    private ExcelTemplateProfile CreateWorkbook(bool table)
    {
        Directory.CreateDirectory(_folder);
        var path=Path.Combine(_folder,"chapter.xlsm");
        XNamespace r="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        XNamespace rel="http://schemas.openxmlformats.org/package/2006/relationships";
        using(var zip=ZipFile.Open(path,ZipArchiveMode.Create))
        {
            void Write(string name,XElement root){using var stream=zip.CreateEntry(name).Open();new XDocument(root).Save(stream);}
            Write("xl/workbook.xml",new(Ns+"workbook",new XElement(Ns+"sheets",new XElement(Ns+"sheet",new XAttribute("name","問題解答リスト"),new XAttribute(r+"id","s0")),
                new XElement(Ns+"sheet",new XAttribute("name","対応表"),new XAttribute(r+"id","s1")))));
            Write("xl/_rels/workbook.xml.rels",new(rel+"Relationships",Enumerable.Range(0,2).Select(i=>new XElement(rel+"Relationship",new XAttribute("Id","s"+i),new XAttribute("Target",$"worksheets/s{i}.xml")))));
            XElement Cell(string name,object value)=>value is string?new(Ns+"c",new XAttribute("r",name),new XAttribute("t","inlineStr"),new XElement(Ns+"is",new XElement(Ns+"t",value))):
                new(Ns+"c",new XAttribute("r",name),new XElement(Ns+"v",value));
            string[] labels=["1-1","1-2","2-1","2-2","2-3","2-4"];
            Write("xl/worksheets/s0.xml",new(Ns+"worksheet",new XElement(Ns+"sheetData",labels.Select((label,i)=>new XElement(Ns+"row",new XAttribute("r",i+2),
                Cell("B"+(i+2),i+1),Cell("C"+(i+2),table?"問題"+i:label),Cell("D"+(i+2),table?"解答"+i:"問題"+i),table?null:Cell("E"+(i+2),"解答"+i))))));
            Write("xl/worksheets/s1.xml",new(Ns+"worksheet",table?new XElement(Ns+"sheetData",
                new XElement(Ns+"row",Cell("A1","章"),Cell("B1","問"),Cell("C1","開始番号"),Cell("D1","終了番号")),
                new XElement(Ns+"row",Cell("A2",2),Cell("B2",3),Cell("C2",5),Cell("D2",6))):null));
        }
        return new(){Id="chapter",DisplayName="章教材",MaterialNameKeywords=["章教材"],WorkbookFileName="chapter.xlsm",WorkbookNameKeyword="chapter",
            MinimumQuestionNumber=1,MaximumQuestionNumber=6,MaximumQuestionCount=25,WorkingSheetName="問題解答リスト",QuestionListSheetName="問題解答リスト",
            TeacherSheetName="問題解答リスト",StudentSheetName="問題解答リスト",RangeStartCell="G1",RangeEndCell="G2",UseStandardQuestionTable=true,
            SourceNumberColumn="B",SourceDisplayNumberColumn=table?"":"C",SourceQuestionColumn=table?"C":"D",SourceAnswerColumn=table?"D":"E",SectionMappingSheetName=table?"対応表":null};
    }

    public void Dispose(){if(Directory.Exists(_folder))Directory.Delete(_folder,true);}
}
