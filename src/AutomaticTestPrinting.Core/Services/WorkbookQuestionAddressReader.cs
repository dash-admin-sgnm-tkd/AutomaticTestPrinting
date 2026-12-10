using System.Globalization;
using System.Collections.Concurrent;
using System.IO.Compression;
using System.Xml.Linq;
using AutomaticTestPrinting.Core.Models;

namespace AutomaticTestPrinting.Core.Services;

public sealed record WorkbookQuestionAddressRange(int Start, int End, int Minimum, int Maximum, string Label);

public static class WorkbookQuestionAddressReader
{
    private static readonly XNamespace Ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace Rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly string[] AddressHeaders=["章_問","章_問番号","表示番号"];
    private static readonly string[] ChapterHeaders=["章","章番号"];
    private static readonly string[] QuestionHeaders=["問","問番号","問題番号"];
    private static readonly string[] StartHeaders=["連番","内部番号","開始番号","開始連番","開始問題番号"];
    private static readonly string[] EndHeaders=["終了番号","終了連番","終了問題番号"];
    private sealed record AddressData(IReadOnlyDictionary<string,int[]> Mapping,int Minimum,int Maximum);
    private static readonly ConcurrentDictionary<string,AddressData> Cache=new(StringComparer.Ordinal);

    public static WorkbookQuestionAddressRange Resolve(string path, ExcelTemplateProfile profile, string first, string last)
    {
        var file=new FileInfo(path);
        var key=string.Join('|',file.FullName,file.Length,file.LastWriteTimeUtc.Ticks,profile.QuestionListSheetName,
            profile.UseStandardQuestionTable,profile.UseConfiguredQuestionTable,profile.SourceHasSeparateDisplayNumber,profile.SourceNumberColumn,
            profile.SourceDisplayNumberColumn,profile.SourceQuestionColumn,profile.SourceAnswerColumn,profile.SourceRangeColumn,profile.SectionMappingSheetName);
        if(Cache.Count>128)Cache.Clear();
        var data=Cache.GetOrAdd(key,_=>Read(path,profile));
        var bounds=ChapterQuestionAddress.Resolve(data.Mapping,first,last);
        return new(bounds.Start,bounds.End,data.Minimum,data.Maximum,$"{first}〜{last}");
    }

    private static AddressData Read(string path,ExcelTemplateProfile profile)
    {
        using var zip=ZipFile.OpenRead(path);
        XDocument Read(string name)
        {
            using var stream=(zip.GetEntry(name)??throw new InvalidDataException($"{name}がありません。")).Open();
            return XDocument.Load(stream);
        }
        var rels=Read("xl/_rels/workbook.xml.rels").Root!.Elements().ToDictionary(e=>(string)e.Attribute("Id")!,e=>(string)e.Attribute("Target")!);
        var sheets=Read("xl/workbook.xml").Descendants(Ns+"sheet").ToDictionary(e=>(string)e.Attribute("name")!,e=>rels[(string)e.Attribute(Rel+"id")!]);
        string RichText(XElement e)=>string.Concat(e.Elements(Ns+"t").Concat(e.Elements(Ns+"r").Elements(Ns+"t")).Select(e=>e.Value));
        var shared=zip.GetEntry("xl/sharedStrings.xml") is null?[]:Read("xl/sharedStrings.xml").Descendants(Ns+"si").Select(RichText).ToArray();
        Dictionary<string,string>[] Rows(string name)
        {
            if(!sheets.TryGetValue(name,out var target))return [];
            target=target.Replace('\\','/');
            var sheet=Read(target.StartsWith('/')?target.TrimStart('/'):(target.StartsWith("xl/",StringComparison.Ordinal)?target:"xl/"+target));
            return sheet.Descendants(Ns+"sheetData").Elements(Ns+"row").Select(row=>row.Elements(Ns+"c").ToDictionary(
                c=>string.Concat(((string)c.Attribute("r")!).Where(char.IsLetter)),c=>
                {
                    var text=(string?)c.Element(Ns+"v")??"";
                    if((string?)c.Attribute("t")=="s")return int.TryParse(text,out var index)&&index>=0&&index<shared.Length?shared[index]:"";
                    return c.Element(Ns+"is") is {} inline?RichText(inline):text;
                })).ToArray();
        }
        var data=Rows(profile.QuestionListSheetName);
        var configured=profile.UseStandardQuestionTable||profile.UseConfiguredQuestionTable;
        var numberColumn=configured?profile.SourceNumberColumn:"B";
        var questionColumn=configured?profile.SourceQuestionColumn:profile.SourceHasSeparateDisplayNumber?"D":"C";
        var answerColumn=configured?profile.SourceAnswerColumn:profile.SourceHasSeparateDisplayNumber?"E":"D";
        var numbers=data.Where(r=>int.TryParse(r.GetValueOrDefault(numberColumn),out var n)&&n>0&&
            !string.IsNullOrWhiteSpace(r.GetValueOrDefault(questionColumn))&&!string.IsNullOrWhiteSpace(r.GetValueOrDefault(answerColumn)))
            .Select(r=>int.Parse(r[numberColumn],CultureInfo.InvariantCulture)).ToHashSet();
        if(numbers.Count==0)throw new InvalidOperationException("章_問番号の変換に使える問題データがありません。元Excelの列設定を確認してください。");
        var mapping=new Dictionary<string,int[]>();
        var labelColumn=profile.SourceDisplayNumberColumn.Length>0?profile.SourceDisplayNumberColumn:
            profile.SourceHasSeparateDisplayNumber?"C":profile.SourceRangeColumn;
        if(labelColumn.Length>0)
        {
            var groups=new Dictionary<string,List<int>>();
            foreach(var row in data)
            {
                var label=ChapterQuestionAddress.Canonical(row.GetValueOrDefault(labelColumn,""));
                if(label is null||!int.TryParse(row.GetValueOrDefault(numberColumn),out var n)||!numbers.Contains(n))continue;
                if(!groups.TryGetValue(label,out var list))groups[label]=list=[];
                list.Add(n);
            }
            foreach(var (label,list) in groups)
            {
                var min=list.Min(); var max=list.Max();
                if(list.Distinct().Count()!=max-min+1)throw new InvalidOperationException($"{label}の内部番号が連続していません。対応表を確認してください。");
                mapping[label]=[min,max];
            }
        }
        if(mapping.Count==0)
        {
            var tables=profile.SectionMappingSheetName is {Length:>0} registered?[registered]:sheets.Keys.Where(n=>n.Contains("対応",StringComparison.Ordinal)).ToArray();
            foreach(var name in tables)
            {
                var rows=Rows(name);
                if(rows.Length==0)continue;
                string? Col(string[] names)=>rows[0].FirstOrDefault(p=>names.Contains(p.Value.Trim(),StringComparer.Ordinal)).Key;
                var address=Col(AddressHeaders); var chapter=Col(ChapterHeaders); var question=Col(QuestionHeaders);
                var start=Col(StartHeaders); var end=Col(EndHeaders);
                if(start is null||(address is null&&(chapter is null||question is null)))continue;
                foreach(var row in rows.Skip(1))
                {
                    var label=address is not null?ChapterQuestionAddress.Canonical(row.GetValueOrDefault(address,"")):
                        ChapterQuestionAddress.Canonical(row.GetValueOrDefault(chapter!,"")+"_"+row.GetValueOrDefault(question!,""));
                    if(label is null)continue;
                    if(!int.TryParse(row.GetValueOrDefault(start),out var a)||!int.TryParse(row.GetValueOrDefault(end??start),out var b)||a<1||b<a||
                        (long)b-a+1>numbers.Count||Enumerable.Range(a,b-a+1).Any(n=>!numbers.Contains(n)))
                        throw new InvalidOperationException($"対応表の{label}と問題データの内部番号が一致しません。");
                    if(mapping.TryGetValue(label,out var existing)&&!existing.SequenceEqual(new[]{a,b}))
                        throw new InvalidOperationException($"{label}に複数の対応があります。元Excelの対応表を確認してください。");
                    mapping[label]=[a,b];
                }
            }
        }
        if(mapping.Count==0)throw new InvalidOperationException("このExcelでは章_問番号の対応を確認できません。問題リストの表示番号、または章・問・開始番号・終了番号を明示した対応表が必要です。数字を連結して代用することはありません。");
        return new(mapping,numbers.Min(),numbers.Max());
    }
}
