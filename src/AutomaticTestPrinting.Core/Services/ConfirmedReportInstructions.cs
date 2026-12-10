using System.Text.Json;
using AutomaticTestPrinting.Core.Models;

namespace AutomaticTestPrinting.Core.Services;

public sealed record ConfirmedReportInstruction(string SourceSha256,string MaterialName,string Range,int QuestionCount,string ResolvedMaterialName,string ResolvedRange);

/// <summary>A human confirmation applies only to the unchanged source and exact request.</summary>
public static class ConfirmedReportInstructions
{
    private static readonly Lazy<ConfirmedReportInstruction[]> Rules=new(()=>
    {
        using var stream=typeof(ConfirmedReportInstructions).Assembly.GetManifestResourceStream("AutomaticTestPrinting.Core.Configuration.confirmed-report-instructions.json")
            ?? throw new InvalidDataException("確認済みレポート指示を読み込めません。");
        return JsonSerializer.Deserialize<ConfirmedReportInstruction[]>(stream)??[];
    });
    public static IReadOnlyList<NormalTestRequestCandidate> Apply(string sourcePath,IReadOnlyList<NormalTestRequestCandidate> requests,IReadOnlyList<ConfirmedReportInstruction>? rules=null)
    {
        rules??=Rules.Value;
        bool Matches(NormalTestRequestCandidate request,ConfirmedReportInstruction rule)=>
            PdfMaterialProfileStore.NormalizeName(request.MaterialName)==PdfMaterialProfileStore.NormalizeName(rule.MaterialName) &&
            request.Range==rule.Range && request.QuestionCount==rule.QuestionCount && string.IsNullOrWhiteSpace(request.MaterialNotes);
        if(!requests.Any(r=>rules.Any(rule=>Matches(r,rule))) || !File.Exists(sourcePath))return requests;
        string hash;
        try{hash=WorkbookResolutionService.GetHash(sourcePath);}
        catch(Exception e) when(e is IOException or UnauthorizedAccessException){return requests;}
        return requests.Select(r=>
        {
            var candidates=rules.Where(rule=>string.Equals(rule.SourceSha256,hash,StringComparison.OrdinalIgnoreCase)&&Matches(r,rule)).ToArray();
            return candidates.Length==1?r with{MaterialName=candidates[0].ResolvedMaterialName,Range=candidates[0].ResolvedRange}:r;
        }).ToArray();
    }
}
