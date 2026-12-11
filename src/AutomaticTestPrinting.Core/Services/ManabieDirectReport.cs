using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Security.Cryptography;
using AutomaticTestPrinting.Core.Models;

namespace AutomaticTestPrinting.Core.Services;

public sealed record ManabieHomework(string MaterialName,string Range,string Request,string Notes,string Subject="");
public sealed record ManabieStageRequest(string Subject,string Level,string Year,string Round);
public sealed record ManabieDirectSnapshot(string LessonId,string LessonName,bool HomeworkVerified,bool StageVerified,
    IReadOnlyList<ManabieHomework> Homework,IReadOnlyList<ManabieStageRequest> Stages,IReadOnlyList<string> Warnings,string TeacherName="");
public sealed record ManabieDirectDocument(int SchemaVersion,ManabieReportReference Reference,DateTimeOffset RetrievedAt,ManabieDirectSnapshot Snapshot);

public static class ManabieDirectReport
{
    private sealed record Receipt(ManabieReportReference Reference,string FileName,string Sha256);
    private static readonly JsonSerializerOptions Options=new(){WriteIndented=true,PropertyNameCaseInsensitive=true};
    public static bool IsFile(string path)=>path.EndsWith(".manabie.json",StringComparison.OrdinalIgnoreCase);
    public static RecognizedReport Parse(ManabieDirectDocument document,string sourcePath)
    {
        var source=document.Snapshot;
        if(document.SchemaVersion!=1 || source is null || document.Reference is null || source.Homework is null || source.Stages is null || source.Warnings is null || source.LessonId!=document.Reference.LessonId || !source.HomeworkVerified || !source.StageVerified)
            throw new InvalidDataException("Manabieの次回宿題欄・段階突破欄を完全に確認できませんでした。元画面を確認し、PDF取得を利用してください。");
        if(!Regex.IsMatch(document.Reference.ReportId,@"^ALR-\d+$") || !Regex.IsMatch(source.LessonId,@"^[A-Za-z0-9]{15}(?:[A-Za-z0-9]{3})?$"))
            throw new InvalidDataException("Manabieの指導簿識別情報が不正です。");
        var requests=new List<NormalTestRequestCandidate>();
        foreach(var row in source.Homework)
        {
            var instruction=Compact(row.Request);
            if(instruction.Length==0 || instruction.All(c=>c=='-') || instruction is "なし" or "不要" or "作成不要")continue;
            var range=Compact(row.Range);
            if(Regex.IsMatch(range,@"^\d+[~〜～ー−–-]\d+$"))range=Regex.Replace(range,@"[~〜～ー−–]","-");
            if((range.Length==0 || range.All(c=>c=='-')) && ReportRequestExpansion.IsWholeRange(row.Notes))range="全範囲";
            var countMatch=Regex.Match(instruction,@"^([1-9]\d{0,2})(?:問|題)?$");
            var count=countMatch.Success?int.Parse(countMatch.Groups[1].Value,CultureInfo.InvariantCulture):0;
            if(count>200)count=0;
            if(count==0 && ExplicitReportRequest.TryReadSingleSelection(instruction,out var explicitRange,out var explicitCount))
            {range=explicitRange;count=explicitCount;}
            var material=string.Concat(row.MaterialName.Where(c=>c is not '\uFE0E' and not '\uFE0F')).Trim();
            var candidate=new NormalTestRequestCandidate(string.IsNullOrWhiteSpace(material)?"教材名を確認":material,
                range.Length==0?"範囲を確認":range,count,1,true,Subject:row.Subject,RequestDetails:row.Request,MaterialNotes:row.Notes.Trim());
            requests.AddRange(ReportRequestExpansion.Expand(candidate));
        }
        var stages=source.Stages.Select(row=>
        {
            var year=Regex.Match(Compact(row.Year),@"^(\d{4})(?:年度|年)?$");
            var round=Regex.Match(Compact(row.Round),@"^(?:第)?([1-9]\d*)(?:回)?$");
            if(string.IsNullOrWhiteSpace(row.Subject)||string.IsNullOrWhiteSpace(row.Level)||!year.Success||!round.Success)
                return new NormalTestRequestCandidate("段階突破（科目・段階・年度・回を確認）","1-1",1,1,true,RequestDetails:string.Join(' ',row.Subject,row.Level,row.Year,row.Round));
            var subject=row.Subject.Replace("高校","",StringComparison.Ordinal).Replace("中学","",StringComparison.Ordinal);
            return new NormalTestRequestCandidate($"段階突破 {subject} {row.Level} {year.Groups[1].Value}年度 第{round.Groups[1].Value}回","1-1",1,1,true);
        }).ToArray();
        var title=source.LessonName.Trim();var separator=title.IndexOfAny(['|','｜']);
        var student=separator>0?title[..separator].Trim():"氏名を確認してください";
        var warnings=source.Warnings.ToList();
        if(separator<=0)warnings.Add("特訓名から生徒名を区別できません。氏名を入力してください。");
        if(stages.Any(r=>r.MaterialName.Contains("を確認",StringComparison.Ordinal)))warnings.Add("段階突破の指定に不足があります。元の指導簿を確認してください。");
        return new(sourcePath,student,$"Manabieの通常テスト依頼：{requests.Count}件（内容確認）",
            stages.Length==0?"段階突破テストの依頼なし":$"段階突破テスト：{stages.Length}件",[],requests,
            NormalTestReadWarning:string.Join("\n",warnings),StageTestRequests:stages,SourceUrl:document.Reference.DetailUrl,
            TeacherName:string.IsNullOrWhiteSpace(source.TeacherName)?ManabieTeacherStore.Resolve(document.Reference):source.TeacherName.Trim(),LessonDate:document.Reference.Date);
    }
    public static RecognizedReport Load(string path)=>Parse(JsonSerializer.Deserialize<ManabieDirectDocument>(File.ReadAllText(path),Options)
        ??throw new InvalidDataException("Manabieの取得データを読み込めません。"),path);
    public static async Task<string> SaveAsync(string folder,ManabieReportReference reference,ManabieDirectSnapshot snapshot,CancellationToken token)
    {
        var document=new ManabieDirectDocument(1,reference,DateTimeOffset.UtcNow,snapshot);
        var name=Path.GetFileNameWithoutExtension(reference.FileName)+".manabie.json";
        var path=Path.Combine(folder,name);Parse(document,path);Directory.CreateDirectory(folder);
        for(var suffix=2;File.Exists(path);suffix++)path=Path.Combine(folder,Path.GetFileNameWithoutExtension(reference.FileName)+$"_{suffix}.manabie.json");
        var temporary=Path.Combine(folder,".manabie-direct-"+Guid.NewGuid().ToString("N")+".tmp");
        try{await File.WriteAllTextAsync(temporary,JsonSerializer.Serialize(document,Options),token);token.ThrowIfCancellationRequested();File.Move(temporary,path,false);}
        finally{if(File.Exists(temporary))File.Delete(temporary);}
        var receipts=ReadReceipts(folder);receipts.RemoveAll(r=>r.Reference==reference);
        receipts.Add(new(reference,Path.GetFileName(path),Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)))));
        var history=Path.Combine(folder,".manabie-direct-history.json");var historyTemp=history+"."+Guid.NewGuid().ToString("N")+".tmp";
        try{await File.WriteAllTextAsync(historyTemp,JsonSerializer.Serialize(receipts,Options),CancellationToken.None);File.Move(historyTemp,history,true);}
        finally{if(File.Exists(historyTemp))File.Delete(historyTemp);}
        return path;
    }
    public static bool WasImported(string folder,ManabieReportReference reference)
    {
        if(!Directory.Exists(folder))return false;
        var receipt=ReadReceipts(folder).LastOrDefault(r=>r.Reference==reference);
        if(receipt is not null)
        {
            if(Path.GetFileName(receipt.FileName)!=receipt.FileName)throw new InvalidDataException("Manabie直接取得の履歴に不正なファイル名があります。");
            var saved=Path.Combine(folder,receipt.FileName);
            return !File.Exists(saved)||Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(saved)))==receipt.Sha256;
        }
        return Directory.EnumerateFiles(folder,"*.manabie.json").Any(path=>
        {
            try{var document=JsonSerializer.Deserialize<ManabieDirectDocument>(File.ReadAllText(path),Options);return document?.Reference==reference && document.Snapshot.LessonId==reference.LessonId && document.Snapshot.HomeworkVerified && document.Snapshot.StageVerified;}
            catch(Exception e) when(e is IOException or JsonException){return false;}
        });
    }
    private static List<Receipt> ReadReceipts(string folder)
    {
        var path=Path.Combine(folder,".manabie-direct-history.json");
        if(!File.Exists(path))return [];
        try{return JsonSerializer.Deserialize<List<Receipt>>(File.ReadAllText(path),Options)??throw new JsonException();}
        catch(JsonException e){throw new InvalidDataException("Manabie直接取得の履歴を読み込めません。履歴を退避して再実行してください。",e);}
    }
    private static string Compact(string value)=>string.Concat(value.Normalize(NormalizationForm.FormKC).Where(c=>!char.IsWhiteSpace(c)));
}
