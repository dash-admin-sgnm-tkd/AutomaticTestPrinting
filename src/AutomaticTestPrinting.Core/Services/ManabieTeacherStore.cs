using System.Text.Json;

namespace AutomaticTestPrinting.Core.Services;

public sealed record ManabieTeacherRecord(ManabieReportReference Reference,string TeacherName);

/// <summary>Teacher metadata is separate from receipts: an existing report needs no redownload.</summary>
public static class ManabieTeacherStore
{
    public static string DefaultPath=>Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"AutomaticTestPrinting","manabie-teachers.json");
    private static readonly object Gate=new();
    private static readonly JsonSerializerOptions Options=new(){WriteIndented=true};
    private static string? cachedPath;
    private static DateTime cachedTime;
    private static IReadOnlyList<ManabieTeacherRecord> cached=[];
    private static IReadOnlyList<ManabieTeacherRecord> Read(string path)
    {
        if(!File.Exists(path))return [];
        var time=File.GetLastWriteTimeUtc(path);
        if(cachedPath==path&&cachedTime==time)return cached;
        var data=JsonSerializer.Deserialize<List<ManabieTeacherRecord>>(File.ReadAllText(path))??[];
        cachedPath=path;cachedTime=time;cached=data;return data;
    }
    public static string Resolve(ManabieReportReference reference,string? path=null)
    {
        lock(Gate)
        {
            try{return Read(path??DefaultPath).LastOrDefault(row=>row.Reference==reference)?.TeacherName??"";}
            catch(Exception error) when(error is IOException or UnauthorizedAccessException or JsonException){return "";}
        }
    }
    public static void Save(IEnumerable<ManabieTeacherRecord> records,string? path=null)
    {
        var incoming=records.Where(r=>!string.IsNullOrWhiteSpace(r.TeacherName)&&r.TeacherName.Trim()!="--").ToArray();
        if(incoming.Length==0)return;
        path??=DefaultPath;
        lock(Gate)
        {
            var merged=Read(path).Concat(incoming.Select(r=>r with{TeacherName=r.TeacherName.Trim()}))
                .GroupBy(r=>r.Reference).Select(g=>g.Last()).ToArray();
            Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(path))!);
            var temporary=path+"."+Guid.NewGuid().ToString("N")+".tmp";
            try{File.WriteAllText(temporary,JsonSerializer.Serialize(merged,Options));File.Move(temporary,path,true);cachedPath=null;}
            finally{if(File.Exists(temporary))File.Delete(temporary);}
        }
    }
}
