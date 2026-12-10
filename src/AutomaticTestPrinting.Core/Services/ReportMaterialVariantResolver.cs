using System.Text;
using System.Text.RegularExpressions;
using AutomaticTestPrinting.Core.Models;

namespace AutomaticTestPrinting.Core.Services;

public sealed record ReportMaterialVariantResolution(bool Handled, ExcelTemplateProfile? Profile = null,
    string Message = "", string? MaterialName = null);

public static class ReportMaterialVariantResolver
{
    private static readonly string[] Families = ["ターゲット1900", "システム英単語", "ターゲット1000", "速読英熟語"];

    public static bool AppliesTo(NormalTestRequestCandidate request)
    {
        var notes = Regex.Replace(request.MaterialNotes.Normalize(NormalizationForm.FormKC), @"\s+", "");
        return Family(request.MaterialName) is not null &&
            (notes.Contains("派生語", StringComparison.Ordinal) || notes.Contains("穴埋め", StringComparison.Ordinal));
    }

    public static ReportMaterialVariantResolution Resolve(NormalTestRequestCandidate request,
        IReadOnlyList<ExcelTemplateProfile> profiles, IReadOnlyList<ExcelTemplateProfile> baseMatches)
    {
        if (!AppliesTo(request)) return new(false);
        var family = Family(request.MaterialName)!;
        var wanted = family is "ターゲット1900" or "システム英単語" ? "派生語" : "穴埋め";
        var notes = Regex.Replace(request.MaterialNotes.Normalize(NormalizationForm.FormKC), @"\s+", "");
        ReportMaterialVariantResolution Review(string message) => new(true, Message: message);
        if (IsOtherBook(request.MaterialName))
            return Review("備考の出題形式は、この教材では自動切り替えできません。Basic・中学版などを通常版で代用せず、教材名と種類を確認してください。");
        if (!Regex.IsMatch(notes, "^" + Regex.Escape(wanted) + @"(?:問題)?(?:のみ)?(?:形式|テスト)?(?:で(?:お願いします)?|を出題(?:してください)?|をお願いします)?[。!！]?$"))
            return Review($"備考「{request.MaterialNotes}」の出題形式を確認してください。この教材の自動切り替えは「{wanted}」の単独指定に対応します。通常版との混在・否定・問題数の指定は依頼を分けてください。");
        var other = wanted == "派生語" ? "穴埋め" : "派生語";
        if (request.MaterialName.Contains(other, StringComparison.Ordinal))
            return Review("教材名と備考の出題形式が食い違っています。種類を確認してください。");

        var edition = Edition(request.MaterialName, family);
        if (edition is null)
        {
            var editions = baseMatches.Select(p => Edition(p.DisplayName + " " + p.WorkbookFileName, family)).Distinct().ToArray();
            if (editions.Length != 1 || editions[0] is null)
                return Review("備考による切り替え先の版を確定できません。教材名の版と登録設定を確認してください。");
            edition = editions[0];
        }
        var candidates = profiles.Where(p =>
        {
            var text = p.DisplayName + " " + p.WorkbookFileName;
            return Family(text) == family && !IsOtherBook(text) && text.Contains(wanted, StringComparison.Ordinal) &&
                !text.Contains(other, StringComparison.Ordinal) && Edition(text, family) == edition;
        }).ToArray();
        // An explicitly registered short name can identify the intended file among same-edition revisions.
        // Never use newest-date guessing when no such association exists.
        var preferred = ExcelMaterialNameMatcher.FindBestMatches(candidates, family + wanted);
        var selected = preferred.Count == 1 ? preferred[0] : preferred.Count == 0 && candidates.Length == 1 ? candidates[0] : null;
        if (selected is null)
            return Review(candidates.Length == 0
                ? $"同じ版の「{family}／{wanted}」の作成設定が見つかりません。「教材カタログ」で該当する版・種類を登録してください。通常版・別の版では代用しません。"
                : $"同じ版の「{family}／{wanted}」が複数登録されています。カタログの教材名・略称を区別してください：" + string.Join(" ／ ", candidates.Select(p => p.DisplayName)));
        if (family == "速読英熟語" && selected.VerifiedInputUnitRanges.Count == 0)
            return Review("速読英熟語の穴埋めは単元番号で指定します。この登録には検証済みの単元対応表がないため、熟語番号としては代用しません。登録設定を確認してください。");
        var materialName = request.MaterialName.Contains(wanted, StringComparison.Ordinal) ? request.MaterialName : request.MaterialName + $"（{wanted}）";
        return new(true, selected, $"備考「{wanted}」により「{selected.DisplayName}」を使用します。", materialName);
    }

    private static string? Family(string text)
    {
        var normalized = PdfMaterialProfileStore.NormalizeName(text);
        return Families.FirstOrDefault(f => normalized.Contains(PdfMaterialProfileStore.NormalizeName(f), StringComparison.Ordinal));
    }

    private static bool IsOtherBook(string text)
    {
        text = PdfMaterialProfileStore.NormalizeName(text);
        return text.Contains("basic", StringComparison.Ordinal) || text.Contains("ベーシック", StringComparison.Ordinal) || text.Contains("中学", StringComparison.Ordinal);
    }

    private static string? Edition(string text, string family)
    {
        text = text.Normalize(NormalizationForm.FormKC);
        var m = Regex.Match(text, @"(?<number>[0-9一二三四五六七八九十]+)訂版|第(?<number>[0-9一二三四五六七八九十]+)版|\[(?<number>[0-9一二三四五六七八九十]+)\]");
        if (m.Success)
        {
            var number = m.Groups["number"].Value;
            if (number.Length == 1 && "一二三四五六七八九十".IndexOf(number[0]) is var n && n >= 0) number = (n + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
            return "edition:" + number;
        }
        if (text.Contains("旧版", StringComparison.Ordinal)) return "old";
        if (family == "速読英熟語" && text.Contains("改訂版", StringComparison.Ordinal)) return "revised";
        if (text.Contains("改訂新版", StringComparison.Ordinal)) return "revised-new";
        if (text.Contains("改訂版", StringComparison.Ordinal)) return "revised";
        if (text.Contains("新版", StringComparison.Ordinal)) return "new";
        return null;
    }
}
