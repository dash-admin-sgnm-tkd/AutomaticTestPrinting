using System.Text.RegularExpressions;
using AutomaticTestPrinting.Core.Models;

namespace AutomaticTestPrinting.Core.Services;

/// <summary>Explicit exceptions for the Lead Light science series, without enabling other science books.</summary>
public static partial class LeadLightScience
{
    public static bool IsMaterial(string materialName, string science)
    {
        var match = Match(materialName);
        return match.Success && match.Groups["science"].Value == science &&
            (!match.Groups["combined"].Success || match.Groups["combined"].Value == science);
    }

    public static (bool Handled, string? MaterialName, string? Error) Resolve(NormalTestRequestCandidate request)
    {
        var match = Match(request.MaterialName);
        if (!match.Success) return (false, null, null);
        var science = match.Groups["science"].Value;
        if (match.Groups["combined"].Success && match.Groups["combined"].Value != science)
            return (true, null, "リードLightノートの科目を確認してください。化学と生物は別教材です。");
        var basic = match.Groups["basic"].Success;
        if (match.Groups["combined"].Success)
        {
            var subject = PdfMaterialProfileStore.NormalizeName(request.Subject);
            if (!subject.Contains(science, StringComparison.Ordinal) ||
                subject.Contains(science + "基礎" + science, StringComparison.Ordinal))
                return (true, null, $"リードLightノートは「{science}基礎」と「{science}」を区別してください。科目欄または教材名で指定してください。");
            basic = subject.Contains(science + "基礎", StringComparison.Ordinal);
        }
        var before = match.Groups["before"].Value;
        var after = match.Groups["after"].Value;
        var variant = before.Length > 0 ? before : after;
        if (before.Length > 0 && after.Length > 0 && before != after)
            return (true, null, "リードLightノートの出題形式が複数あります。通常問題・CHECK・例題は別列に分けてください。");
        var notes = PdfMaterialProfileStore.NormalizeName(request.MaterialNotes);
        if (notes.Contains("check", StringComparison.Ordinal))
        {
            if (notes is not ("基礎check" or "用語check"))
                return (true, null, "CHECKの指定を確認してください。備考は「基礎CHECK」または「用語CHECK」だけにし、通常問題と別列に分けてください。");
            if (variant.Length > 0 && variant != notes)
                return (true, null, "教材名と備考の出題形式が異なります。通常問題・CHECK・例題を確認してください。");
            variant = notes;
        }
        if ((variant == "基礎check" && science != "化学") || (variant == "用語check" && science != "生物"))
            return (true, null, "化学は「基礎CHECK」、生物は「用語CHECK」です。出題形式を確認してください。");
        var suffix = variant switch { "基礎check" => " 基礎CHECK", "用語check" => " 用語CHECK", "例題" => " 例題", _ => "" };
        var edition = match.Groups["edition"].Value == "四訂版" ? "四訂版 " : "";
        return (true, edition + "リードLightノート " + science + (basic ? "基礎" : "") + suffix, null);
    }

    private static Match Match(string name) => NamePattern().Match(PdfMaterialProfileStore.NormalizeName(name)
        .Replace("リードライトノート", "リードlightノート", StringComparison.Ordinal));

    [GeneratedRegex("^(?<edition>新課程|四訂版|改訂版)?(?<before>基礎check|用語check|基本総合巻末|letstryclear編末|letstry|例題)?リードlightノート(?<science>化学|生物)(?<basic>基礎)?(?<combined>化学|生物)?(?<after>基礎check|用語check|基本総合巻末|letstryclear編末|letstry|例題|通常問題|通常)?(?:20[0-9]{6}本部)?(?:xlsm)?$")]
    private static partial Regex NamePattern();
}
