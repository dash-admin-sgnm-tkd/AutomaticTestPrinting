using System.Text.RegularExpressions;
using AutomaticTestPrinting.Core.Models;

namespace AutomaticTestPrinting.Core.Services;

/// <summary>Generic English stage requests use reading; explicit grammar remains explicit.</summary>
public static class EnglishStageTestDefault
{
    public static IReadOnlyList<PdfMaterialProfile> FindReading(string name,IReadOnlyList<PdfMaterialProfile> profiles)
    {
        var key=Key(name,false);
        if(key is null)return [];
        return profiles.Where(p=>p.IsStageTest&&p.Aliases.Append(p.DisplayName).Any(alias=>Key(alias,true)==key)).ToArray();
    }
    private static string? Key(string name,bool reading)
    {
        var text=PdfMaterialProfileStore.NormalizeName(name);
        var prefix=reading?"段階突破英語長文":"段階突破英語";
        if(!text.StartsWith(prefix,StringComparison.Ordinal))return null;
        text=text[prefix.Length..];
        if(text.Contains("文法",StringComparison.Ordinal)||text.Contains("長文",StringComparison.Ordinal))return null;
        var year=Regex.Match(text,@"(?<!\d)\d{4}(?!\d)");
        var round=Regex.Match(text,@"第([1-9]\d*)回$");
        if(!year.Success||!round.Success)return null;
        var level=text.Remove(round.Index,round.Length).Replace(year.Value,"",StringComparison.Ordinal)
            .Replace("年度","",StringComparison.Ordinal).Replace("年","",StringComparison.Ordinal).Replace("レベル","",StringComparison.Ordinal);
        return level.Length==0?null:$"{level}|{year.Value}|{round.Groups[1].Value}";
    }
}
