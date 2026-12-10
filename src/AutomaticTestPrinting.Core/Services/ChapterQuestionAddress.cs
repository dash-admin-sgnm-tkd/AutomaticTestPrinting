using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace AutomaticTestPrinting.Core.Services;

public static class ChapterQuestionAddress
{
    public static bool IsStructured(string text) => text.Normalize(NormalizationForm.FormKC).Contains('_');

    public static string? Canonical(string text)
    {
        var m = Regex.Match(text.Normalize(NormalizationForm.FormKC).Trim(), @"^([1-9]\d*)\s*[_-]\s*([1-9]\d*)$");
        return m.Success && int.TryParse(m.Groups[1].Value, out var c) && int.TryParse(m.Groups[2].Value, out var q)
            ? $"{c}_{q}" : null;
    }

    public static bool TryParseRange(string text, out string start, out string end)
    {
        start = end = "";
        var m = Regex.Match(text.Normalize(NormalizationForm.FormKC).Trim(), @"^([1-9]\d*\s*_\s*[1-9]\d*)(?:\s*[-ー〜～~–—]\s*([1-9]\d*\s*_\s*[1-9]\d*))?$");
        if (!m.Success) return false;
        start = Canonical(m.Groups[1].Value) ?? "";
        end = m.Groups[2].Success ? Canonical(m.Groups[2].Value) ?? "" : start;
        return start.Length > 0 && end.Length > 0;
    }

    public static (string Start, string End) SplitForEditing(string range)
    {
        if (TryParseRange(range, out var first, out var last)) return (first,last);
        var m = Regex.Match(range.Normalize(NormalizationForm.FormKC).Trim(), @"^(\d+(?:_\d+)?)\s*[-ー〜～~–—]\s*(\d+(?:_\d+)?)$");
        return m.Success ? (m.Groups[1].Value,m.Groups[2].Value) : (range.Trim(),"");
    }

    public static (int Start, int End) Resolve(IReadOnlyDictionary<string,int[]> mapping, string start, string end)
    {
        var first = Parts(start); var last = Parts(end);
        if (first.CompareTo(last) > 0 || !mapping.ContainsKey(start) || !mapping.ContainsKey(end))
            throw new InvalidOperationException("指定した章_問番号を対応表で確認できません。開始・終了番号を原本と照合してください。");
        var ordered = mapping.Select(p => (Address:Parts(p.Key),Span:p.Value)).OrderBy(p=>p.Address).ToArray();
        var selected = ordered.Where(p=>p.Address.CompareTo(first)>=0 && p.Address.CompareTo(last)<=0).ToArray();
        if (selected.Length==0 || selected.Any(p=>p.Span.Length!=2 || p.Span[0]<1 || p.Span[1]<p.Span[0]))
            throw new InvalidOperationException("章_問番号の対応表が不正です。");
        for(var i=1;i<selected.Length;i++)
        {
            var a=selected[i-1]; var b=selected[i];
            if (b.Span[0]!=a.Span[1]+1 ||
                (b.Address.Chapter==a.Address.Chapter ? b.Address.Question!=a.Address.Question+1 :
                    b.Address.Chapter!=a.Address.Chapter+1 || b.Address.Question!=1))
                throw new InvalidOperationException("指定範囲の章_問番号または内部番号に未確認の境界・欠番があります。対応表を確認してください。");
        }
        return (selected[0].Span[0],selected[^1].Span[1]);
    }

    private static (int Chapter,int Question) Parts(string address)
    {
        if (Canonical(address) != address) throw new InvalidOperationException("章_問番号は「2_3」のように入力してください。");
        var parts=address.Split('_');
        return (int.Parse(parts[0],CultureInfo.InvariantCulture),int.Parse(parts[1],CultureInfo.InvariantCulture));
    }
}
