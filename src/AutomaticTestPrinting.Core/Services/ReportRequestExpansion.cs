using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using AutomaticTestPrinting.Core.Models;

namespace AutomaticTestPrinting.Core.Services;

/// <summary>Expand only complete, explicit instructions; leave ambiguous prose for review.</summary>
public static class ReportRequestExpansion
{
    public static IReadOnlyList<NormalTestRequestCandidate> Expand(NormalTestRequestCandidate request)
    {
        if (request.QuestionCount > 0 || string.IsNullOrWhiteSpace(request.RequestDetails)) return [request];
        var text = Compact(request.RequestDetails);
        var unwrapped = text.Replace("/", "", StringComparison.Ordinal);
        var perRange = Regex.Match(unwrapped, @"^([1-9]\d*-[1-9]\d*(?:[,、][1-9]\d*-[1-9]\d*)+)各([1-9]\d{0,2})(?:問|題)$");
        if (perRange.Success && Count(perRange.Groups[2].Value) is { } perRangeCount)
        {
            var selections = new List<NormalTestRequestCandidate>();
            foreach (var span in perRange.Groups[1].Value.Split([',', '、']))
            {
                if (!ExplicitReportRequest.TryReadSingleSelection($"{span}から{perRangeCount}問", out var selectedRange, out _)) return [request];
                selections.Add(request with { Range = selectedRange, QuestionCount = perRangeCount });
            }
            return selections;
        }
        if (Regex.IsMatch(unwrapped, @"^[1-9]\d*[-ー〜～~–—][1-9]\d*から[1-9]\d{0,2}(?:問|題)(?:[、,]?[1-9]\d*[-ー〜～~–—][1-9]\d*から[1-9]\d{0,2}(?:問|題))+$"))
        {
            var selections = new List<NormalTestRequestCandidate>();
            foreach (Match part in Regex.Matches(unwrapped, @"[1-9]\d*[-ー〜～~–—][1-9]\d*から[1-9]\d{0,2}(?:問|題)"))
            {
                if (!ExplicitReportRequest.TryReadSingleSelection(part.Value,out var selectedRange,out var selectedCount)) return [request];
                selections.Add(request with { Range = selectedRange, QuestionCount = selectedCount });
            }
            return selections;
        }
        var wholeExcel = Regex.Match(unwrapped, @"^全範囲からExcelで([1-9]\d{0,2})(?:問|題)?$", RegexOptions.IgnoreCase);
        if (wholeExcel.Success && Count(wholeExcel.Groups[1].Value) is { } wholeCount)
            return [request with { Range = "全範囲", QuestionCount = wholeCount }];
        var each = Regex.Match(text, @"^([1-9]\d{0,2})(?:問|題)?ずつ$");
        if (each.Success && Count(each.Groups[1].Value) is { } count)
        {
            var range = Compact(request.Range);
            if (!Regex.IsMatch(range, @"^[1-9]\d*-[1-9]\d*(,[1-9]\d*-[1-9]\d*)+$")) return [request];
            var spans = range.Split(',');
            if (spans.Any(s => { var a = s.Split('-'); return !int.TryParse(a[0], out var first) || !int.TryParse(a[1], out var last) || last < first; })) return [request];
            return spans.Select(s => request with { Range = s, QuestionCount = count }).ToArray();
        }

        var family = Compact(request.MaterialName);
        if (family == "大学入試はじめの英文読解ドリル")
        {
            var pages = Regex.Match(text, @"^pdf([1-9]\d{0,2})枚$", RegexOptions.IgnoreCase);
            var address = Regex.Match(Compact(request.Range), @"^chapter([1-9]\d*)-([1-9]\d*)[~〜～]chapter([1-9]\d*)-([1-9]\d*)$", RegexOptions.IgnoreCase);
            if (pages.Success && address.Success && Count(pages.Groups[1].Value) is { } pageCount)
                return [request with { Range = $"{address.Groups[1].Value}_{address.Groups[2].Value}-{address.Groups[3].Value}_{address.Groups[4].Value}",
                    QuestionCount = pageCount, UsePdfPageCount = true }];
        }
        if (text == "全範囲PDF印刷" && family.Contains("できた!中2英語文法", StringComparison.Ordinal))
        {
            var bounds = Regex.Match(Compact(request.Range), @"^([1-9]\d*)[~〜～]([1-9]\d*)[-ー]([1-9]\d*)$");
            if (bounds.Success)
                return [request with { MaterialName = "中学基礎かため100% できた！ 中2英語 文法（セクション指定）",
                    Range = $"{bounds.Groups[1].Value}_1-{bounds.Groups[2].Value}_{bounds.Groups[3].Value}",
                    QuestionCount = 1, PrintEntirePdfRange = true }];
        }
        var explicitNumbers = Regex.Match(text.Replace("/", "", StringComparison.Ordinal), @"^問題番号([1-9]\d*)[-ー〜～~–—]([1-9]\d*)でテスト作成お願いします[!。]?$");
        if (explicitNumbers.Success && int.TryParse(explicitNumbers.Groups[1].Value, out var firstNumber) &&
            int.TryParse(explicitNumbers.Groups[2].Value, out var lastNumber) && lastNumber >= firstNumber && (long)lastNumber-firstNumber < 200)
            return [request with { Range = $"{firstNumber}-{lastNumber}", QuestionCount = lastNumber-firstNumber+1 }];

        if (Regex.IsMatch(family, @"[\[【]四(?:訂版)?[\]】]ステップアップノート30$") &&
            Regex.IsMatch(text.Replace("/", "", StringComparison.Ordinal), @"^(?:全範囲から)?Excelで([1-9]\d{0,2})(?:問|題)?[、,]助動詞の意味$", RegexOptions.IgnoreCase) &&
            (text.StartsWith("全範囲から",StringComparison.Ordinal)||IsWholeRange(request.Range)||Compact(request.Range)=="1-30"))
        {
            var meaningCount = Regex.Match(text.Replace("/", "", StringComparison.Ordinal), @"で([1-9]\d{0,2})");
            if (Count(meaningCount.Groups[1].Value) is { } meaning)
                return [request with { MaterialName = "ステップアップノート30（四訂版・助動詞の意味）", Range = "全範囲", QuestionCount = meaning }];
        }
        if (family.Contains("漢字マスター1800", StringComparison.Ordinal))
        {
            var kanji = Regex.Match(text, @"^書き([1-9]\d{0,2})(?:問|題)?[/、,]意味([1-9]\d{0,2})(?:問|題)?$");
            var edition = Regex.IsMatch(family, @"[\[【]四(?:訂版)?[\]】]");
            var part = Regex.Match(family, @"\(書き([ABC])\)");
            if (kanji.Success && edition && part.Success && Count(kanji.Groups[1].Value) is { } writing && Count(kanji.Groups[2].Value) is { } meaning)
                return [request with { QuestionCount = writing }, request with {
                    MaterialName = $"入試漢字マスター1800（四訂版） 書き{part.Groups[1].Value}（意味解答）", QuestionCount = meaning }];
        }

        // The existing variant resolver checks the book family and edition before switching files.
        var variant = Regex.Match(text, @"^(派生語|穴埋め|通常)([1-9]\d{0,2})(?:問|題)?$");
        if (variant.Success && Count(variant.Groups[2].Value) is { } n && Supports(family, variant.Groups[1].Value) && string.IsNullOrWhiteSpace(request.MaterialNotes) &&
            (variant.Groups[1].Value != "通常" || !family.Contains("派生語", StringComparison.Ordinal) && !family.Contains("穴埋め", StringComparison.Ordinal)))
            return [request with { QuestionCount = n, MaterialNotes = variant.Groups[1].Value == "通常" ? "" : variant.Groups[1].Value }];

        var mixed = Regex.Match(text, @"^(派生語|穴埋め|通常)([1-9]\d{0,2})(?:問|題)?[、,/]?(派生語|穴埋め|通常)([1-9]\d{0,2})(?:問|題)?$");
        var firstKind=mixed.Groups[1].Value;
        var secondKind=mixed.Groups[3].Value;
        var mixedVariant=firstKind=="通常"?secondKind:secondKind=="通常"?firstKind:null;
        if (mixed.Success && mixed.Groups[1].Value != mixed.Groups[3].Value && mixedVariant is not null && Supports(family, mixedVariant) &&
            !family.Contains("派生語", StringComparison.Ordinal) && !family.Contains("穴埋め", StringComparison.Ordinal) &&
            (string.IsNullOrWhiteSpace(request.MaterialNotes) || Compact(request.MaterialNotes) == mixedVariant) && Count(mixed.Groups[2].Value) is { } a && Count(mixed.Groups[4].Value) is { } b)
            return [request with { QuestionCount = a, MaterialNotes = mixed.Groups[1].Value == "通常" ? "" : mixedVariant },
                request with { QuestionCount = b, MaterialNotes = mixed.Groups[3].Value == "通常" ? "" : mixedVariant }];
        return [request];
    }

    public static bool IsWholeRange(string range) => Compact(range) == "全範囲";
    private static string Compact(string text) => string.Concat(text.Normalize(NormalizationForm.FormKC).Where(c => !char.IsWhiteSpace(c)));
    private static int? Count(string text) => int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var count) && count is >= 1 and <= 200 ? count : null;
    private static bool Supports(string name, string variant) => variant == "穴埋め"
        ? name.Contains("ターゲット1000", StringComparison.Ordinal) || name.Contains("速読英熟語", StringComparison.Ordinal)
        : name.Contains("ターゲット1900", StringComparison.Ordinal) || name.Contains("システム英単語", StringComparison.Ordinal);
}
