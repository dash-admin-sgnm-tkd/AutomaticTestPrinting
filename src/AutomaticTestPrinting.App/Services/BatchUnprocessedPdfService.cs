using System.Globalization;
using System.IO;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using AutomaticTestPrinting.Core.Models;
using AutomaticTestPrinting.Core.Services;
using PdfSharp.Drawing;
using PdfSharp.Pdf;

namespace AutomaticTestPrinting.App.Services;

public static class BatchUnprocessedPdfService
{
    public static async Task<ReportBatchPdfGenerationResult> MergeAsync(
        IReadOnlyList<GeneratedReportTest> generatedTests, IReadOnlyList<BatchUnprocessedEntry> entries,
        string outputFolder, DateTimeOffset createdAt, IReadOnlyList<string>? reportOrder = null)
    {
        var cover = await CreateReportSummaryAsync(generatedTests, entries, createdAt, reportOrder);
        return await Task.Run(() =>
        {
            var folder = Path.Combine(Path.GetTempPath(), "AutomaticTestPrinting");
            Directory.CreateDirectory(folder);
            var coverPath = Path.Combine(folder, $"report-summary-{Guid.NewGuid():N}.pdf");
            try
            {
                File.WriteAllBytes(coverPath, cover);
                return PdfBatchMergeService.MergeByReport(generatedTests, outputFolder, createdAt,
                    duplex: true, completedListPdfPath: coverPath);
            }
            finally
            {
                try { File.Delete(coverPath); }
                catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
                { System.Diagnostics.Debug.WriteLine(exception); }
            }
        });
    }

    public static Task<byte[]> CreateReportSummaryAsync(IReadOnlyList<GeneratedReportTest> generatedTests,
        IReadOnlyList<BatchUnprocessedEntry> entries, DateTimeOffset createdAt, IReadOnlyList<string>? reportOrder = null)
    {
        var groups = BatchReportSummaryLayout.CreateGroups(generatedTests, entries, reportOrder).ToArray();
        var snapshot = entries.ToArray();
        return RenderAsync(() => Create(snapshot, generatedTests.Count, createdAt, false, groups));
    }

    public static Task<byte[]> CreateCompletedAsync(IReadOnlyList<GeneratedReportTest> generatedTests, DateTimeOffset createdAt) =>
        CreateAsync(BatchCompletedList.CreateEntries(generatedTests), generatedTests.Count, createdAt, completedList: true);

    public static Task<byte[]> CreateAsync(IReadOnlyList<BatchUnprocessedEntry> entries, int successCount, DateTimeOffset createdAt,
        bool completedList = false)
    {
        // WPF shapes Japanese using installed Windows fonts. No font files or Python
        // installation are required on the receiving PC.
        var snapshot = entries.ToArray();
        return RenderAsync(() => Create(snapshot, successCount, createdAt, completedList));
    }

    private static Task<byte[]> RenderAsync(Func<byte[]> render)
    {
        var completion = new TaskCompletionSource<byte[]>(TaskCreationOptions.RunContinuationsAsynchronously);
        var thread = new Thread(() =>
        {
            try { completion.TrySetResult(render()); }
            catch (Exception exception) { completion.TrySetException(exception); }
        }) { IsBackground = true, Name = "Unprocessed list PDF" };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        return completion.Task;
    }

    private static byte[] Create(BatchUnprocessedEntry[] entries, int successCount, DateTimeOffset createdAt, bool completedList,
        BatchReportSummaryGroup[]? reportGroups = null)
    {
        var normalTypeface = new Typeface(new FontFamily("MS Gothic"), FontStyles.Normal, FontWeights.Normal, FontStretches.Normal);
        var boldTypeface = new Typeface(new FontFamily("MS Gothic"), FontStyles.Normal, FontWeights.Bold, FontStretches.Normal);
        var measured = new Dictionary<string, double>(StringComparer.Ordinal);
        var culture = CultureInfo.GetCultureInfo("ja-JP");
        double Measure(string element)
        {
            if (!measured.TryGetValue(element, out var units))
            {
                units = Math.Max(
                    new FormattedText(element, culture, FlowDirection.LeftToRight, normalTypeface, 10.5, Brushes.Black, 1).WidthIncludingTrailingWhitespace,
                    new FormattedText(element, culture, FlowDirection.LeftToRight, boldTypeface, 10.5, Brushes.Black, 1).WidthIncludingTrailingWhitespace) / 5.25;
                measured.Add(element, units);
            }
            return units;
        }
        var pages = reportGroups is null ? BatchUnprocessedLayout.CreatePages(entries, Measure, completedList)
            : BatchReportSummaryLayout.CreatePages(reportGroups, Measure);
        using var document = new PdfDocument();
        var title = reportGroups is not null ? "レポート別 作成結果一覧" : completedList ? "印刷用PDF 作成済み一覧" : "スキップ・未処理一覧";
        document.Info.Title = "確認テスト " + title;
        for (var index = 0; index < pages.Count; index++)
        {
            var page = document.AddPage();
            page.Size = PdfSharp.PageSize.A4;
            var width = page.Width.Point;
            var height = page.Height.Point;
            var pixelWidth = (int)Math.Ceiling(width * 2 / 4) * 4;
            var visual = new DrawingVisual();
            using (var canvas = visual.RenderOpen())
            {
                // Two pixels per PDF point: 144 dpi, readable on a monochrome printer.
                canvas.PushTransform(new ScaleTransform(2, 2));
                canvas.DrawRectangle(Brushes.White, null, new Rect(0, 0, pixelWidth / 2.0, Math.Ceiling(height * 2) / 2));
                Draw(title, 32, 26, 17, true);
                Draw(reportGroups is not null
                    ? $"{createdAt:yyyy/MM/dd HH:mm}　レポート：{reportGroups.Length}件　作成済み：{successCount}件　未作成・要確認：{entries.Length}件"
                    : $"作成日時：{createdAt:yyyy/MM/dd HH:mm}　作成成功：{successCount}件　一覧：{entries.Length}件", 32, 54, 9);
                Draw(reportGroups is not null ? "レポートごとに、作成済みと未作成・要確認の教材、理由をまとめています。"
                    : completedList ? "PDFの作成が完了したテストです。印刷後の用紙確認にお使いください。"
                    : "今回作成していない項目の一覧です。対象外・要確認・作成失敗などの理由を確認してください。", 32, 74, 9);
                for (var lineIndex = 0; lineIndex < pages[index].Count; lineIndex++)
                {
                    var line = pages[index][lineIndex];
                    var y = 104 + lineIndex * 16;
                    if (line.Text.Length == 0)
                        canvas.DrawLine(new Pen(Brushes.LightGray, .5), new Point(32, y + 5), new Point(width - 32, y + 5));
                    else Draw(line.Text, 32, y, 10.5, line.Emphasis);
                }
                Draw($"{index + 1} / {pages.Count}", width / 2 - 20, height - 28, 10);
                canvas.Pop();

                void Draw(string text, double x, double y, double size, bool bold = false)
                {
                    var formatted = new FormattedText(text, culture, FlowDirection.LeftToRight,
                        bold ? boldTypeface : normalTypeface, size, Brushes.Black, 1);
                    if (x + formatted.WidthIncludingTrailingWhitespace > width - 31)
                        throw new InvalidOperationException($"作成結果一覧の行が用紙幅に収まりません：{text}");
                    canvas.DrawText(formatted, new Point(x, y));
                }
            }
            // Align RGB scanlines and fill the padding too; transparent padding would
            // become black when converted to the opaque image embedded in the PDF.
            var bitmap = new RenderTargetBitmap(pixelWidth, (int)Math.Ceiling(height * 2), 96, 96, PixelFormats.Pbgra32);
            bitmap.Render(visual);
            var encoder = new PngBitmapEncoder();
            var opaque = new FormatConvertedBitmap(bitmap, PixelFormats.Bgr24, null, 0);
            encoder.Frames.Add(BitmapFrame.Create(opaque));
            using var png = new MemoryStream();
            encoder.Save(png);
            png.Position = 0;
            using var image = XImage.FromStream(png);
            using var graphics = XGraphics.FromPdfPage(page);
            graphics.DrawImage(image, 0, 0, width, height);
        }
        using var output = new MemoryStream();
        document.Save(output, closeStream: false);
        return output.ToArray();
    }
}
