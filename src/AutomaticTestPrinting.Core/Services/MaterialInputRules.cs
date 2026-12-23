using System.Reflection;
using System.Text.Json;

namespace AutomaticTestPrinting.Core.Services;

public sealed record MaterialInputRule(string Subject, string MaterialName, string Instructions,
    int SourceRow, IReadOnlyList<string> Aliases, string ApplicationNote = "")
{
    public string Heading => $"{Subject} / {MaterialName}";
    public string SourceLocation => $"参考書説明シート「{Subject}」 E{SourceRow}";
    public string DisplayInstructions => string.IsNullOrWhiteSpace(ApplicationNote) ? Instructions :
        "【アプリでの確認結果】\n" + ApplicationNote + "\n\n【講師の記入内容（原文）】\n" + Instructions;
}

/// <summary>Lecturer-authored guidance. This never changes generation bounds or page mappings.</summary>
public static class MaterialInputRules
{
    private static readonly JsonSerializerOptions Options = new() { PropertyNameCaseInsensitive = true };
    public const string SourceUrl = "https://docs.google.com/spreadsheets/d/1kcbbm73GE-VLPm5byu3GdUKv-cEpdITcyDXdxJb9K-A/edit";
    private static readonly Lazy<IReadOnlyList<MaterialInputRule>> Rules = new(Load);
    public static IReadOnlyList<MaterialInputRule> All => Rules.Value;

    public static IReadOnlyList<MaterialInputRule> Find(string name)
    {
        var key = PdfMaterialProfileStore.NormalizeName(name);
        if (key.Length == 0) return [];
        return All.Where(rule => rule.Aliases.Append(rule.MaterialName)
            .Any(alias => PdfMaterialProfileStore.NormalizeName(alias) == key)).ToArray();
    }

    public static IReadOnlyList<MaterialInputRule> Search(string query)
    {
        var terms = query.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)
            .Select(PdfMaterialProfileStore.NormalizeName).Where(term => term.Length > 0).ToArray();
        return All.Where(rule => terms.All(term => PdfMaterialProfileStore.NormalizeName(
            rule.Subject + rule.MaterialName + rule.Instructions + string.Join(" ", rule.Aliases))
            .Contains(term, StringComparison.Ordinal))).ToArray();
    }

    private static List<MaterialInputRule> Load()
    {
        using var stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(
            "AutomaticTestPrinting.Core.Configuration.material-input-rules.json")
            ?? throw new InvalidDataException("教材の入力ルールがありません。");
        var rules = JsonSerializer.Deserialize<List<MaterialInputRule>>(stream, Options)
            ?? throw new InvalidDataException("教材の入力ルールが空です。");
        if (rules.Count == 0 || rules.Any(rule => string.IsNullOrWhiteSpace(rule.Subject) ||
            string.IsNullOrWhiteSpace(rule.MaterialName) || string.IsNullOrWhiteSpace(rule.Instructions) ||
            rule.SourceRow < 3 || rule.Aliases is null))
            throw new InvalidDataException("教材の入力ルールの科目・教材名・説明を確認してください。");
        return rules;
    }
}
