using AutomaticTestPrinting.Core.Models;

namespace AutomaticTestPrinting.Core.Services;

public static class TestAutomationPolicy
{
    private static readonly string[] ExcludedSubjects = ["数学", "物理", "化学", "生物"];

    public static string? GetExclusionReason(string materialName, string subject = "", IEnumerable<SharedMaterialEntry>? catalog = null)
    {
        var name = PdfMaterialProfileStore.NormalizeName(materialName);
        if (name.StartsWith("段階突破", StringComparison.Ordinal)) return null;
        catalog ??= SharedMaterialCatalog.Load().Items;
        var matches = catalog.Where(item => item.Aliases.Append(item.DisplayName)
            .Any(alias => PdfMaterialProfileStore.NormalizeName(alias) == name)).ToArray();
        if (matches.Length > 0 && matches.All(item => item.Kind == "段階突破")) return null;
        var excluded = ExcludedSubjects.FirstOrDefault(value => subject.Contains(value, StringComparison.Ordinal))
            // The report abbreviation identifies the biology PDF already present in the material folder.
            ?? (name == "合格177問" ? "生物" : null)
            ?? ExcludedSubjects.FirstOrDefault(value => matches.Length > 0 && matches.All(item => item.Subject.Contains(value, StringComparison.Ordinal)))
            ?? (string.IsNullOrWhiteSpace(subject) && matches.Length == 0
                ? ExcludedSubjects.FirstOrDefault(value => name.Contains(value, StringComparison.Ordinal)) : null);
        if (excluded is "化学" or "生物" && (LeadLightScience.IsMaterial(materialName, excluded) ||
            matches.Length > 0 && matches.All(item => LeadLightScience.IsMaterial(item.DisplayName, excluded))))
            return null;
        return excluded is null ? null : $"自動作成対象外：{excluded}の通常テストは作成しません（段階突破テスト、および化学・生物のリードLightノートを除きます）。";
    }
}
