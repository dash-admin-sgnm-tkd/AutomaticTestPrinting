using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.RegularExpressions;
using PdfSharp.Pdf.IO;

namespace AutomaticTestPrinting.Core.Services;

public sealed record ManabieReportRow(string Url, string ReportId, string[] Cells,string TeacherName="");
public sealed record ManabieReportReference(string LessonId, string ReportId, DateOnly Date)
{
    public string DetailUrl => $"https://administration.manabie.net/lesson/lesson_reports/{LessonId}/show";
    public string FileName => $"Manabie_{Date:yyyy-MM-dd}_{ReportId}_{LessonId}.pdf";
}
public sealed record ManabieImportReceipt(string LessonId, string ReportId, DateOnly Date, string FileName, string Sha256, DateTimeOffset SavedAt);

public static class ManabieReportImport
{
    public const string ListUrl = "https://administration.manabie.net/lesson/lesson_reports";

    public static IReadOnlyList<ManabieReportReference> Select(IEnumerable<ManabieReportRow> rows, DateOnly from, DateOnly to)
    {
        if(to < from) throw new ArgumentException("終了日は開始日以降にしてください。");
        var result=new Dictionary<string,ManabieReportReference>(StringComparer.Ordinal);
        foreach(var row in rows)
        {
            if(!Uri.TryCreate(row.Url,UriKind.Absolute,out var uri) || uri.Scheme!="https" ||
               !uri.Host.Equals("administration.manabie.net",StringComparison.OrdinalIgnoreCase)) continue;
            var id=Regex.Match(uri.AbsolutePath,@"^/lesson/lesson_reports/([A-Za-z0-9]{15}(?:[A-Za-z0-9]{3})?)/show$");
            if(!id.Success || !row.Cells.Contains("提出済",StringComparer.Ordinal))continue;
            var reportId=string.Concat(row.ReportId.Where(c=>!char.IsWhiteSpace(c)));
            if(!Regex.IsMatch(reportId,@"^ALR-\d+$"))
                throw new InvalidDataException("指導簿IDを確認できません。一覧の表示を確認して再取得してください。");
            var dateCells=row.Cells.Select(c=>Regex.Match(c,@"^(\d{4}/\d{2}/\d{2}),\s*\d{2}:\d{2}$")).Where(m=>m.Success).ToArray();
            if(dateCells.Length!=1 || !DateOnly.TryParseExact(dateCells[0].Groups[1].Value,"yyyy/MM/dd",CultureInfo.InvariantCulture,DateTimeStyles.None,out var date))
                throw new InvalidDataException($"{row.ReportId} の特訓日を確認できません。一覧の列構成を元に戻して再取得してください。");
            if(date<from || date>to)continue;
            var candidate=new ManabieReportReference(id.Groups[1].Value,reportId,date);
            if(result.TryGetValue(candidate.LessonId,out var previous) && previous!=candidate)
                throw new InvalidDataException("同じ指導簿の識別情報が一致しません。一覧を更新してください。");
            result[candidate.LessonId]=candidate;
        }
        return result.Values.OrderBy(r=>r.Date).ThenBy(r=>r.ReportId,StringComparer.Ordinal).ToArray();
    }

    // Only capture the teacher PDF actually opened by the source button for this lesson.
    public static bool IsTeacherPdfUrl(string value, string lessonId)
    {
        if(!Uri.TryCreate(value,UriKind.Absolute,out var uri) || uri.Scheme!="https" ||
           !uri.Host.Equals("aver.my.site.com",StringComparison.OrdinalIgnoreCase) ||
           uri.AbsolutePath!="/lessonreportvforcesite/AverLessonReportPdf") return false;
        var values=uri.Query.TrimStart('?').Split('&').Select(p=>p.Split('=',2)).Where(p=>p.Length==2 && p[0]=="lessonId").ToArray();
        if(values.Length!=1)return false;
        try { return System.Text.Encoding.UTF8.GetString(Convert.FromBase64String(Uri.UnescapeDataString(values[0][1])))==lessonId; }
        catch(FormatException){return false;}
    }
}

public sealed class ManabieImportStore(string folder)
{
    private static readonly JsonSerializerOptions HistoryOptions=new(){WriteIndented=true};
    private string HistoryPath => Path.Combine(folder,".manabie-import-history.json");
    private List<ManabieImportReceipt> Read()
    {
        if(!File.Exists(HistoryPath))return [];
        try { return JsonSerializer.Deserialize<List<ManabieImportReceipt>>(File.ReadAllText(HistoryPath)) ?? throw new JsonException(); }
        catch(JsonException e){throw new InvalidDataException("Manabieの取得履歴が壊れています。履歴を退避してから再取得してください。既存PDFは変更しません。",e);}
    }
    public bool WasImported(ManabieReportReference report)
    {
        var receipt=Read().LastOrDefault(r=>r.LessonId==report.LessonId&&r.ReportId==report.ReportId&&r.Date==report.Date);
        if(receipt is null)return false;
        if(Path.GetFileName(receipt.FileName)!=receipt.FileName)throw new InvalidDataException("取得履歴のファイル名が不正です。");
        var path=Path.Combine(folder,receipt.FileName);
        // Moving an imported report to the processed folder must not download it again.
        return !File.Exists(path) || Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)))==receipt.Sha256;
    }
    public async Task<string> SaveAsync(ManabieReportReference report,byte[] bytes,CancellationToken token)
    {
        if(!Regex.IsMatch(report.LessonId,@"^[A-Za-z0-9]{15}(?:[A-Za-z0-9]{3})?$") || !Regex.IsMatch(report.ReportId,@"^ALR-\d+$"))
            throw new InvalidDataException("指導簿の識別情報が不正です。一覧を取得し直してください。");
        if(bytes.Length<8 || bytes.Length>100*1024*1024 || !bytes.AsSpan(0,5).SequenceEqual("%PDF-"u8))
            throw new InvalidDataException("PDFを取得できませんでした。ログイン状態と講師用PDFの表示を確認してください。");
        using(var source=new MemoryStream(bytes))
        using(var pdf=PdfReader.Open(source,PdfDocumentOpenMode.Import))
            if(pdf.PageCount==0)throw new InvalidDataException("取得したPDFにページがありません。");
        using(var textPdf=UglyToad.PdfPig.PdfDocument.Open(bytes))
        {
            var compact=string.Concat(textPdf.GetPages().SelectMany(p=>p.Text).Where(c=>!char.IsWhiteSpace(c)));
            if(compact.Length<300 && (compact.Contains("CannotdownloadReport",StringComparison.OrdinalIgnoreCase) ||
               compact.Contains("AuthorizationRequired",StringComparison.OrdinalIgnoreCase)))
                throw new InvalidDataException("Manabieがレポートではなく取得エラーのPDFを返しました。ログインし直し、講師用PDFが開けるか確認してください。");
        }
        Directory.CreateDirectory(folder);
        var history=Read();
        var path=Path.Combine(folder,report.FileName);
        for(var suffix=2;File.Exists(path);suffix++)path=Path.Combine(folder,Path.GetFileNameWithoutExtension(report.FileName)+$"_{suffix}.pdf");
        var temporary=Path.Combine(folder,".manabie-"+Guid.NewGuid().ToString("N")+".tmp");
        try
        {
            await File.WriteAllBytesAsync(temporary,bytes,token);
            token.ThrowIfCancellationRequested();
            File.Move(temporary,path,false);
        }
        finally { if(File.Exists(temporary))File.Delete(temporary); }
        history.RemoveAll(r=>r.LessonId==report.LessonId&&r.ReportId==report.ReportId&&r.Date==report.Date);
        history.Add(new(report.LessonId,report.ReportId,report.Date,Path.GetFileName(path),Convert.ToHexString(SHA256.HashData(bytes)),DateTimeOffset.UtcNow));
        // Once the PDF is installed, finish recording its receipt even if cancellation was requested.
        var historyTemp=HistoryPath+"."+Guid.NewGuid().ToString("N")+".tmp";
        try
        {
            await File.WriteAllTextAsync(historyTemp,JsonSerializer.Serialize(history,HistoryOptions),CancellationToken.None);
            File.Move(historyTemp,HistoryPath,true);
        }
        finally { if(File.Exists(historyTemp))File.Delete(historyTemp); }
        return path;
    }
}
