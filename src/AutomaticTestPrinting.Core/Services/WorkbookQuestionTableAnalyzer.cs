using System.Globalization;
using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using AutomaticTestPrinting.Core.Models;

namespace AutomaticTestPrinting.Core.Services;

public sealed record WorkbookQuestionTableAnalysis(bool IsSupported, string Message)
{
    public string SheetName { get; init; } = "";
    public string NumberColumn { get; init; } = "";
    public string QuestionColumn { get; init; } = "";
    public string AnswerColumn { get; init; } = "";
    public string TeacherSheetName { get; init; } = "";
    public string StudentSheetName { get; init; } = "";
    public int MinimumNumber { get; init; }
    public int MaximumNumber { get; init; }
    public int QuestionCount { get; init; }
    public bool IsReversed { get; init; }
    public IReadOnlyList<int> MissingNumbers { get; init; } = [];
}

/// <summary>Reads data structure separately from the selected finished page layout. Never runs Excel or VBA.</summary>
public static class WorkbookQuestionTableAnalyzer
{
    private static readonly XNamespace Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly string[] SourceNames = ["問題解答リスト", "単語リスト"];
    private static readonly string[] NumberColumns = ["A", "B"];
    private static readonly string[] TeacherNames = ["講師用", "講師用解答", "解答"];
    private static readonly string[] StudentNames = ["生徒用", "テスト用", "問題"];

    public static WorkbookQuestionTableAnalysis Analyze(string path)
    {
        using var zip = ZipFile.OpenRead(path);
        XDocument Read(string name)
        {
            using var stream = (zip.GetEntry(name) ?? throw new InvalidDataException($"{name}がありません。")).Open();
            return XDocument.Load(stream);
        }
        var rels = Read("xl/_rels/workbook.xml.rels").Root!.Elements().ToDictionary(
            e => (string)e.Attribute("Id")!, e => ((string)e.Attribute("Target")!).Replace('\\', '/'));
        var sheets = Read("xl/workbook.xml").Descendants(Ns + "sheet").ToDictionary(
            e => (string)e.Attribute("name")!, e => rels[(string)e.Attribute(R + "id")!], StringComparer.OrdinalIgnoreCase);
        XDocument Sheet(string name)
        {
            var target = sheets[name];
            return Read(target.StartsWith('/') ? target.TrimStart('/') : "xl/" + target);
        }
        string RichText(XElement e) => string.Concat(e.Elements(Ns + "t")
            .Concat(e.Elements(Ns + "r").Elements(Ns + "t")).Select(t => t.Value));
        var shared = zip.GetEntry("xl/sharedStrings.xml") is null ? [] : Read("xl/sharedStrings.xml")
            .Descendants(Ns + "si").Select(RichText).ToArray();
        string Text(XElement? c)
        {
            if (c is null) return "";
            var value = (string?)c.Element(Ns + "v") ?? "";
            if ((string?)c.Attribute("t") == "s")
                return int.TryParse(value, out var index) && index >= 0 && index < shared.Length ? shared[index] : "";
            return (string?)c.Attribute("t") == "inlineStr" && c.Element(Ns + "is") is { } inline
                ? RichText(inline) : value;
        }
        WorkbookQuestionTableAnalysis No(string message) => new(false, message);
        var sources = SourceNames.Where(sheets.ContainsKey).ToArray();
        if (sources.Length != 1) return No("問題・解答の元リストを一意に判定できません。従来の形式設定を確認してください。");
        if (sheets.Keys.Any(n => n.Contains("対応", StringComparison.Ordinal)))
            return No("章・単元の対応表があるため、番号単位を従来の設定で確認してください。");
        var source = Sheet(sources[0]);
        if (source.Descendants(Ns + "drawing").Any() || source.Descendants(Ns + "oleObjects").Any() ||
            source.Descendants(Ns + "mergeCell").Any())
            return No("問題リストに画像・結合セルがあるため、共通の表形式では自動確定しません。");
        var rows = source.Descendants(Ns + "sheetData").Elements(Ns + "row").ToArray();
        if (rows.Length == 0) return No("問題リストが空です。");
        var headers = rows[0].Elements(Ns + "c").ToDictionary(c => (string)c.Attribute("r")!, Text);
        string Header(string col) => headers.GetValueOrDefault(col + "1", "").Trim();
        var numberCols = NumberColumns.Where(c => Header(c) is "番号" or "問題番号" or "連番").ToArray();
        if (numberCols.Length != 1) return No("通し番号の列を判定できません。番号の種類を確認してください。");
        var numberCol = numberCols[0];
        var qcol = ((char)(numberCol[0] + 1)).ToString();
        var acol = ((char)(numberCol[0] + 2)).ToString();
        if (Header(qcol) is not ("単語" or "英単語" or "問題" or "語句") ||
            Header(acol) is not ("訳" or "意味" or "解答" or "和訳" or "日本語"))
            return No("問題・解答の列見出しが標準と異なります。表示番号や章番号を取り違えないよう個別設定を確認してください。");
        var workings = sheets.Keys.Where(s => s.Contains("作業", StringComparison.Ordinal)).Select(Sheet).ToArray();
        var directions = new HashSet<bool>();
        foreach (var working in workings)
        {
            var cells = working.Descendants(Ns + "c").ToDictionary(c => (string)c.Attribute("r")!);
            var b = (string?)cells.GetValueOrDefault("B2")?.Element(Ns + "f") ?? "";
            var c = (string?)cells.GetValueOrDefault("C2")?.Element(Ns + "f") ?? "";
            int LookupColumn(string f)
            {
                if (!f.Contains(sources[0], StringComparison.OrdinalIgnoreCase) || !f.Contains("VLOOKUP", StringComparison.OrdinalIgnoreCase)) return 0;
                var m = Regex.Match(f, @",\s*(\d+)\s*,\s*(?:FALSE|0)\s*\)", RegexOptions.IgnoreCase);
                return m.Success ? int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture) : 0;
            }
            var qb = LookupColumn(b); var ac = LookupColumn(c);
            if (numberCol == "B" && qb == 3 && ac == 4) directions.Add(false);
            else if (numberCol == "B" && qb == 4 && ac == 3) directions.Add(true);
            else if (Text(cells.GetValueOrDefault("B1")).Trim() == Header(qcol) &&
                Text(cells.GetValueOrDefault("C1")).Trim() == Header(acol) && b.Length == 0 && c.Length == 0)
                directions.Add(false);
        }
        if (directions.Count != 1) return No("出題方向を一意に確認できません。問題・解答の向きを個別設定で確認してください。");
        var reversed = directions.Single();
        if (reversed) (qcol, acol) = (acol, qcol);
        var questions = new Dictionary<int, (string Q, string A)>();
        foreach (var row in rows.Skip(1))
        {
            var cells = row.Elements(Ns + "c").ToDictionary(c => Regex.Replace((string)c.Attribute("r")!, "[0-9]", ""));
            if (!int.TryParse(Text(cells.GetValueOrDefault(numberCol)), NumberStyles.Integer, CultureInfo.InvariantCulture, out var number) || number < 1) continue;
            var q = Text(cells.GetValueOrDefault(qcol)); var a = Text(cells.GetValueOrDefault(acol));
            if (new[] { numberCol, qcol, acol }.Any(col => cells.GetValueOrDefault(col)?.Element(Ns + "f") is not null) ||
                cells.GetValueOrDefault(qcol)?.Attribute("t")?.Value == "e" || cells.GetValueOrDefault(acol)?.Attribute("t")?.Value == "e")
                return No("問題データに数式または計算エラーがあります。共通処理では自動確定しません。");
            if (string.IsNullOrWhiteSpace(q) || string.IsNullOrWhiteSpace(a)) continue;
            if (questions.TryGetValue(number, out var existing) && existing != (q, a))
                return No($"番号 {number} に異なる問題が重複しています。章・小問単位を確認してください。");
            questions[number] = (q, a);
        }
        if (questions.Count == 0) return No("問題と解答がそろった有効な行がありません。");
        var minimum = questions.Keys.Min(); var maximum = questions.Keys.Max();
        if (maximum > 100000) return No("番号範囲が大きいため、番号列を確認してください。");
        return new(true, $"共通リスト：{questions.Count}問、番号{minimum}〜{maximum}、問題{qcol}列・解答{acol}列" + (reversed ? "（逆方向の出題）" : ""))
        {
            SheetName = sources[0], NumberColumn = numberCol, QuestionColumn = qcol, AnswerColumn = acol,
            MinimumNumber = minimum, MaximumNumber = maximum, QuestionCount = questions.Count, IsReversed = reversed,
            MissingNumbers = Enumerable.Range(minimum, maximum - minimum + 1).Where(n => !questions.ContainsKey(n)).ToArray(),
            TeacherSheetName = TeacherNames.FirstOrDefault(sheets.ContainsKey) ?? "",
            StudentSheetName = StudentNames.FirstOrDefault(sheets.ContainsKey) ?? ""
        };
    }

    public static bool CanCombine(ExcelTemplateProfile layout) =>
        (layout.UseOriginalWordPairLayout || layout.UseStandardQuestionTable) &&
        !layout.RangeUsesSectionMapping && !layout.QuestionListUsesSectionNumbers && layout.SourceRangeColumn.Length == 0 &&
        !layout.SourceHasSeparateDisplayNumber && layout.QuestionExpansionProfileId.Length == 0 && layout.VerifiedInputUnitRanges.Count == 0;

    public static void Validate(ExcelTemplateProfile profile, WorkbookQuestionTableAnalysis data)
    {
        if (!data.IsSupported || profile.QuestionListSheetName != data.SheetName ||
            profile.SourceNumberColumn != data.NumberColumn || profile.SourceQuestionColumn != data.QuestionColumn ||
            profile.SourceAnswerColumn != data.AnswerColumn || profile.MaximumQuestionNumber > data.MaximumNumber)
            throw new InvalidOperationException("登録時と問題リストの列・出題方向・上限が異なります。「教材カタログ」でこのExcelの登録設定を更新してください。" +
                Environment.NewLine + data.Message);
    }

    public static ExcelTemplateProfile Apply(ExcelTemplateProfile layout, WorkbookQuestionTableAnalysis data)
    {
        if (!data.IsSupported || !CanCombine(layout))
            throw new InvalidOperationException("この教材は共通の通し番号リストとして登録できません。章・小問の設定を確認してください。");
        if (layout.MaximumQuestionNumber > data.MaximumNumber)
            throw new InvalidOperationException($"最大番号は有効な問題の上限 {data.MaximumNumber} 以下にしてください。");
        if (!layout.UseStandardQuestionTable && (data.TeacherSheetName.Length == 0 || data.StudentSheetName.Length == 0))
            throw new InvalidOperationException("問題・解答の出力シートを確認できません。共通表の印刷形式を選んでください。");
        return layout with
        {
            UseConfiguredQuestionTable = true,
            WorkingSheetName = data.SheetName, QuestionListSheetName = data.SheetName,
            TeacherSheetName = data.TeacherSheetName.Length > 0 ? data.TeacherSheetName : data.SheetName,
            StudentSheetName = data.StudentSheetName.Length > 0 ? data.StudentSheetName : data.SheetName,
            SourceNumberColumn = data.NumberColumn, SourceQuestionColumn = data.QuestionColumn, SourceAnswerColumn = data.AnswerColumn,
            SourceDisplayNumberColumn = "", MinimumQuestionNumber = data.MinimumNumber,
            UnavailableQuestionNumbers = data.MissingNumbers.Where(n => n <= layout.MaximumQuestionNumber).ToArray(),
            NormalizeWordPairColumns = layout.UseOriginalWordPairLayout || layout.NormalizeWordPairColumns,
            RangeStartCell = "A1", RangeEndCell = "A2", VerifiedWorkbookSha256 = "",
            VerifiedAlternativeWorkbooks = new Dictionary<string, string>(), ChapterUnitQuestionRanges = new Dictionary<string, int[]>(),
            AdditionalQuestionCounts = new Dictionary<int, int>(), RangeQuestionCounts = new Dictionary<int, int>(),
            GroupDuplicateQuestionNumbers = false
        };
    }
}
