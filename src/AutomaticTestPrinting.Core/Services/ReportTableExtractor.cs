using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using AutomaticTestPrinting.Core.Models;

namespace AutomaticTestPrinting.Core.Services;

public static partial class ReportTableExtractor
{
    public static IReadOnlyList<NormalTestRequestCandidate> ExtractNormalTestRequests(
        IReadOnlyList<RecognizedReportPage> pages)
    {
        var results = new List<NormalTestRequestCandidate>();
        foreach (var page in HomeworkBlocks(pages))
            results.AddRange(ExtractLastTable([page]).SelectMany(ReportRequestExpansion.Expand));
        return results;
    }

    private static IEnumerable<RecognizedReportPage> HomeworkBlocks(IReadOnlyList<RecognizedReportPage> pages)
    {
        foreach (var page in pages)
        {
            var markers = BuildLines(page).Where(l => l.Text.Contains("次回までの宿題", StringComparison.Ordinal)).OrderBy(l => l.Top).ToArray();
            for (var i = 0; i < markers.Length; i++)
            {
                var top = markers[i].Top - 1;
                var bottom = i + 1 < markers.Length ? markers[i + 1].Top - 1 : double.PositiveInfinity;
                var words = page.RecognizedWords.Where(w => w.Top >= top && w.Top < bottom).ToArray();
                yield return page with { Words = words, Text = string.Join(" ", words.Select(w => w.Text)) };
            }
        }
    }

    public static bool HasUnparsedRequestCells(IReadOnlyList<RecognizedReportPage> pages)
    {
        foreach (var page in HomeworkBlocks(pages))
        foreach (var row in BuildLines(page).Where(l => l.Text.Contains("テスト作成依頼", StringComparison.Ordinal)))
        {
            var columns = ReadNativeRequestColumns(page, TrimRequestLabel(page, row));
            // Without reliable cell borders, keep the warning: OCR may have missed a count.
            if (columns is null || columns.Count > 0) return true;
        }
        return false;
    }

    private static List<NormalTestRequestCandidate> ExtractLastTable(
        IReadOnlyList<RecognizedReportPage> pages)
    {
        foreach (var page in pages.Reverse())
        {
            var lines = BuildLines(page);
            var marker = lines.LastOrDefault(line => line.Text.Contains("次回までの宿題", StringComparison.Ordinal));
            if (marker is null)
            {
                continue;
            }

            var requestLine = lines.LastOrDefault(line =>
                line.Top > marker.Top && line.Text.Contains("テスト作成依頼", StringComparison.Ordinal));
            if (requestLine is null)
            {
                continue;
            }
            requestLine = TrimRequestLabel(page, requestLine);

            var rangeAnchor = lines.FirstOrDefault(line =>
                line.Top > marker.Top &&
                line.Top < requestLine.Top &&
                line.Left < page.PixelWidth * 0.15 &&
                (line.Text.Contains("月日", StringComparison.Ordinal) ||
                 line.Text.Contains("曜日", StringComparison.Ordinal)));
            if (rangeAnchor is null)
            {
                continue;
            }

            var verticalTolerance = page.PixelHeight * 0.04;
            var countLines = lines
                .Where(line =>
                    line.Left > requestLine.Right + 20 &&
                    Math.Abs(line.CenterY - requestLine.CenterY) <= verticalTolerance)
                .Select(line => new { Line = line, Match = CountRegex().Match(line.Text.Normalize(NormalizationForm.FormKC)) })
                .Where(item => item.Match.Success)
                .Select(item => new
                {
                    item.Line,
                    Count = int.Parse(item.Match.Groups[1].Value, CultureInfo.InvariantCulture)
                })
                .Where(item => item.Count is > 0 and <= 200)
                .OrderBy(item => item.Line.CenterX)
                .ToArray();

            var halfColumnWidth = page.PixelWidth * 0.055;
            var columns = ReadNativeRequestColumns(page, requestLine)
                ?? countLines.Select(item => (CenterX: item.Line.CenterX, item.Count, RequestText: "")).ToList();
            // Homework alone is not a test request. Only positive counts in the request row
            // create candidates; blank/unreadable cells must not invent additional tests.
            var results = new List<NormalTestRequestCandidate>(columns.Count);
            foreach (var item in columns.OrderBy(column => column.CenterX))
            {
                var cell = FindRangeCell(page, item.CenterX, rangeAnchor.CenterY);
                var headerRows = HeaderBoundaries(page, item.CenterX, marker.Bottom, cell?.Top ?? rangeAnchor.Top);
                var subject = headerRows.Count >= 3
                    ? ReadHeaderCell(page, item.CenterX, halfColumnWidth, headerRows[0], headerRows[1]) : "";
                var notes = headerRows.Count >= 4
                    ? ReadHeaderCell(page, item.CenterX, halfColumnWidth, headerRows[2], headerRows[3], " / ") : "";
                var material = ExtractMaterial(
                    page,
                    item.CenterX,
                    halfColumnWidth,
                    marker.Bottom,
                    cell?.Top ?? rangeAnchor.Top,
                    headerRows);
                var range = cell is null ? ExtractRange(
                    page,
                    item.CenterX,
                    halfColumnWidth,
                    rangeAnchor.CenterY) : string.Concat(page.RecognizedWords
                        .Where(word => word.CenterX > cell.Left && word.CenterX < cell.Right &&
                            word.CenterY > cell.Top && word.CenterY < cell.Bottom)
                        .GroupBy(word => word.LineIndex).Select(ToLine).OrderBy(line => line.Top).Select(line => line.Text));

                if (material.Contains("段階突破", StringComparison.Ordinal))
                {
                    continue;
                }
                if (item.Count == 0 && string.IsNullOrWhiteSpace(material) && string.IsNullOrWhiteSpace(item.RequestText)) continue;

                var normalizedRange = string.IsNullOrWhiteSpace(range)
                    ? "範囲を確認"
                    : NormalizeRange(range);
                if ((string.IsNullOrWhiteSpace(normalizedRange) || normalizedRange == "範囲を確認" || normalizedRange.All(c => c == '-')) &&
                    ReportRequestExpansion.IsWholeRange(notes)) normalizedRange = "全範囲";

                var questionCount = item.Count;
                if (questionCount == 0 && ExplicitReportRequest.TryReadSingleSelection(item.RequestText, out var selectedRange, out var selectedCount))
                {
                    normalizedRange = selectedRange;
                    questionCount = selectedCount;
                }
                results.Add(new NormalTestRequestCandidate(
                    string.IsNullOrWhiteSpace(material) ? "教材名を確認" : material,
                    normalizedRange,
                    questionCount,
                    page.PageNumber,
                    true,
                    subject,
                    item.RequestText,
                    notes));
            }

            return results;
        }

        return [];
    }

    private static OcrLine TrimRequestLabel(RecognizedReportPage page, OcrLine line)
    {
        const string label="テスト作成依頼";
        var prefix="";
        foreach(var word in page.RecognizedWords.Where(word=>word.CenterX>=line.Left && word.CenterX<=line.Right &&
            word.CenterY>=line.Top && word.CenterY<=line.Bottom).OrderBy(word=>word.Left))
        {
            var part=string.Concat(word.Text.Where(c=>!char.IsWhiteSpace(c)));
            var start=prefix.Length;
            prefix+=part;
            var index=prefix.IndexOf(label,StringComparison.Ordinal);
            if(index<0)continue;
            var fraction=Math.Clamp((double)(index+label.Length-start)/Math.Max(1,part.Length),0,1);
            return new(label,line.Left,line.Top,word.Left+word.Width*fraction,line.Bottom);
        }
        return line;
    }

    private static List<(double CenterX, int Count, string RequestText)>? ReadNativeRequestColumns(RecognizedReportPage page, OcrLine requestLine)
    {
        var boundaries = MergeRuleCoordinates((page.TableLines ?? []).Where(line => Math.Abs(line.X1-line.X2)<2 &&
            Math.Min(line.Y1,line.Y2)<requestLine.CenterY && Math.Max(line.Y1,line.Y2)>requestLine.CenterY)
            .Select(line=>line.X1));
        if (boundaries.Count < 3) return null;
        var labelCell = FindRangeCell(page, requestLine.CenterX, requestLine.CenterY);
        var columns=new List<(double CenterX, int Count, string RequestText)>();
        for(var i=0;i<boundaries.Count-1;i++)
        {
            if(boundaries[i]<requestLine.Right)continue;
            var x=(boundaries[i]+boundaries[i+1])/2;
            var cell=FindRangeCell(page,x,requestLine.CenterY);
            if(cell is null)return null;
            // Page borders can also cross this row. They do not define request
            // cells: their top/bottom enclose the entire homework table.
            if (labelCell is not null && (Math.Abs(cell.Top - labelCell.Top) > 3 ||
                Math.Abs(cell.Bottom - labelCell.Bottom) > 3)) continue;
            var raw=ReadHeaderCell(page,x,(cell.Right-cell.Left)/2,cell.Top,cell.Bottom," / ").Trim();
            if(raw.Length==0)continue;
            var match=CountRegex().Match(raw.Normalize(NormalizationForm.FormKC));
            var count=match.Success?int.Parse(match.Groups[1].Value,CultureInfo.InvariantCulture):0;
            if(match.Success && count==0)continue;
            columns.Add((x,count,match.Success?"":raw));
        }
        return columns;
    }

    private static string ExtractMaterial(
        RecognizedReportPage page,
        double centerX,
        double halfColumnWidth,
        double tableTop,
        double rangeTop,
        List<double> headerRows)
    {
        // Native PDFs have separate subject, material and notes cells. Never append
        // wrapped subject parentheses or notes to the material's name.
        if (headerRows.Count >= 3)
            return NormalizeMaterialName(ReadHeaderCell(page, centerX, halfColumnWidth, headerRows[1], headerRows[2]));
        var lines = page.RecognizedWords
            .Where(word =>
                word.CenterX >= centerX - halfColumnWidth &&
                word.CenterX <= centerX + halfColumnWidth &&
                word.CenterY > tableTop + 20 &&
                word.CenterY < rangeTop - 8)
            .GroupBy(word => word.LineIndex)
            .Select(ToLine)
            .Where(line =>
                !string.IsNullOrWhiteSpace(line.Text) &&
                !IsSubjectHeading(line.Text))
            .OrderBy(line => line.Top)
            .Select(line => line.Text)
            .ToArray();

        return NormalizeMaterialName(string.Concat(lines));
    }

    private static string ReadHeaderCell(RecognizedReportPage page, double x, double halfWidth, double top, double bottom, string separator = "")
    {
        // A material/notes cell can span several range columns. Its text is centred
        // in the merged cell, not necessarily above each request count.
        var cell = FindRangeCell(page, x, (top + bottom) / 2);
        var left = cell?.Left ?? x - halfWidth;
        var right = cell?.Right ?? x + halfWidth;
        return string.Join(separator, page.RecognizedWords.Where(word => word.CenterX > left && word.CenterX < right &&
            word.CenterY > top && word.CenterY < bottom).GroupBy(word => word.LineIndex).Select(ToLine)
            .OrderBy(line => line.Top).Select(line => line.Text));
    }

    private static List<double> HeaderBoundaries(RecognizedReportPage page, double x, double top, double bottom)
    {
        return MergeRuleCoordinates((page.TableLines ?? []).Where(line => Math.Abs(line.Y1-line.Y2) < 2 &&
            Math.Min(line.X1,line.X2) < x && Math.Max(line.X1,line.X2) > x &&
            line.Y1 > top && line.Y1 <= bottom + 2).Select(line=>line.Y1));
    }

    private static List<double> MergeRuleCoordinates(IEnumerable<double> coordinates)
    {
        var rows = new List<double>();
        var previous = double.NegativeInfinity;
        foreach (var y in coordinates.Order())
        {
            // Filled PDF rules expose both edges as well as the centre stroke.
            // Merge the whole connected cluster rather than splitting a thick rule.
            if (rows.Count == 0 || y - previous > 3) rows.Add(y);
            else rows[^1] = (rows[^1] + y) / 2;
            previous = y;
        }
        return rows;
    }

    private static string ExtractRange(
        RecognizedReportPage page,
        double centerX,
        double halfColumnWidth,
        double rangeCenterY)
    {
        var tolerance = page.PixelHeight * 0.018;
        return page.RecognizedWords
            .Where(word =>
                word.CenterX >= centerX - halfColumnWidth &&
                word.CenterX <= centerX + halfColumnWidth &&
                Math.Abs(word.CenterY - rangeCenterY) <= tolerance)
            .GroupBy(word => word.LineIndex)
            .Select(ToLine)
            .Where(line => RangeCandidateRegex().IsMatch(line.Text))
            .OrderBy(line => Math.Abs(line.CenterY - rangeCenterY))
            .Select(line => line.Text)
            .FirstOrDefault() ?? string.Empty;
    }

    private static OcrLine[] BuildLines(RecognizedReportPage page) =>
        page.RecognizedWords
            .GroupBy(word => word.LineIndex)
            .SelectMany(words => SplitHorizontal(words, page.PixelWidth * 0.03))
            .Select(ToLine)
            .OrderBy(line => line.Top)
            .ToArray();

    private static IEnumerable<RecognizedWord[]> SplitHorizontal(IEnumerable<RecognizedWord> words, double gap)
    {
        var cell = new List<RecognizedWord>();
        var right = double.MinValue;
        foreach (var word in words.OrderBy(word => word.Left))
        {
            if (cell.Count > 0 && word.Left - right > gap)
            {
                yield return cell.ToArray();
                cell.Clear();
            }
            cell.Add(word);
            right = word.Left + word.Width;
        }
        if (cell.Count > 0) yield return cell.ToArray();
    }

    private static OcrLine ToLine(IEnumerable<RecognizedWord> words)
    {
        var ordered = words.OrderBy(word => word.Left).ToArray();
        var left = ordered.Min(word => word.Left);
        var top = ordered.Min(word => word.Top);
        var right = ordered.Max(word => word.Left + word.Width);
        var bottom = ordered.Max(word => word.Top + word.Height);
        return new OcrLine(
            string.Concat(ordered.Select(word => word.Text)).Replace(" ", string.Empty, StringComparison.Ordinal),
            left,
            top,
            right,
            bottom);
    }

    private static string NormalizeRange(string value)
    {
        var normalized = value.Normalize(NormalizationForm.FormKC);
        if (string.Concat(normalized.Where(c => !char.IsWhiteSpace(c))) == "全範囲") return "全範囲";
        var compound = string.Concat(normalized.Where(c => !char.IsWhiteSpace(c)));
        if (Regex.IsMatch(compound, @"^[1-9]\d*[~〜～][1-9]\d*[-ー][1-9]\d*$")) return compound;
        if (ChapterQuestionAddress.IsStructured(normalized))
            return string.Concat(normalized.Where(c=>!char.IsWhiteSpace(c)))
                .Replace('〜','-').Replace('～','-').Replace('~','-').Replace('ー','-');
        // Chapter lists and named exercise ranges have meaning beyond bare numbers.
        // Keep them for review instead of turning e.g. "1,2章" into question numbers 1-2.
        if (normalized.Contains('章') || normalized.Contains('講') || normalized.Contains("単元", StringComparison.Ordinal) ||
            normalized.Contains("演習", StringComparison.Ordinal) || NamedRangeRegex().IsMatch(normalized))
            return normalized;
        normalized = normalized
            .Replace('一', '-')
            .Replace('ー', '-')
            .Replace('〜', '-')
            .Replace('～', '-')
            .Replace('~', '-');
        var compact = string.Concat(normalized.Where(c => !char.IsWhiteSpace(c)));
        if (Regex.IsMatch(compact, @"^\d+-\d+(,\d+-\d+)+$")) return compact;
        normalized = normalized.Replace(',', '-');
        normalized = DigitSeparatedShinRegex().Replace(normalized, "-");

        // OCRが範囲の数字の前後に「ｲ」などの文字を混ぜることがあるため、
        // 範囲欄に必要な数字と区切り記号だけを残します。
        var cleaned = string.Concat(normalized.Where(character =>
            char.IsDigit(character) || character == '-'));
        return RepeatedHyphenRegex().Replace(cleaned, "-").Trim('-');
    }

    private static string NormalizeMaterialName(string value) =>
        value.Replace("ー新版】", "【新版】", StringComparison.Ordinal).Trim();

    private static OcrLine? FindRangeCell(RecognizedReportPage page, double x, double y)
    {
        var rules = page.TableLines ?? [];
        var horizontal = rules.Where(line => Math.Abs(line.Y1 - line.Y2) < 2 &&
            Math.Min(line.X1,line.X2) < x && Math.Max(line.X1,line.X2) > x).ToArray();
        var top = horizontal.Where(line => line.Y1 < y).Select(line => line.Y1).DefaultIfEmpty(double.NaN).Max();
        var bottom = horizontal.Where(line => line.Y1 > y).Select(line => line.Y1).DefaultIfEmpty(double.NaN).Min();
        if (!double.IsFinite(top) || !double.IsFinite(bottom)) return null;
        var vertical = rules.Where(line => Math.Abs(line.X1-line.X2) < 2 &&
            Math.Min(line.Y1,line.Y2) <= y && Math.Max(line.Y1,line.Y2) >= y).ToArray();
        var left = vertical.Where(line => line.X1 < x).Select(line => line.X1).DefaultIfEmpty(double.NaN).Max();
        var right = vertical.Where(line => line.X1 > x).Select(line => line.X1).DefaultIfEmpty(double.NaN).Min();
        return double.IsFinite(left) && double.IsFinite(right) ? new("", left, top, right, bottom) : null;
    }

    private static bool IsSubjectHeading(string value) =>
        value.StartsWith("高校", StringComparison.Ordinal) ||
        (value.Length <= 6 && value.EndsWith("英語", StringComparison.Ordinal)) ||
        value is "現代文" or "古文" or "漢文" or "日本史" or "世界史" or "政治経済" or "公共";

    [GeneratedRegex(@"^(\d{1,3})(?:[問題])?$")]
    private static partial Regex CountRegex();

    [GeneratedRegex(@"\d")]
    private static partial Regex RangeCandidateRegex();

    [GeneratedRegex(@"[A-Za-z]\d")]
    private static partial Regex NamedRangeRegex();

    [GeneratedRegex(@"(?<=\d)新(?=\d)")]
    private static partial Regex DigitSeparatedShinRegex();

    [GeneratedRegex(@"-+")]
    private static partial Regex RepeatedHyphenRegex();

    private sealed record OcrLine(
        string Text,
        double Left,
        double Top,
        double Right,
        double Bottom)
    {
        public double CenterX => (Left + Right) / 2;

        public double CenterY => (Top + Bottom) / 2;
    }
}
