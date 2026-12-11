using AutomaticTestPrinting.Core.Models;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;

namespace AutomaticTestPrinting.Core.Services;

public static class PdfMaterialCatalog
{
    public static PdfRequestPreparation Prepare(NormalTestRequestCandidate request,
        IReadOnlyCollection<string> folders, IReadOnlyList<PdfMaterialProfile>? profiles = null,
        IReadOnlyList<string>? knownPdfCandidates = null)
    {
        try
        {
            if (ReportMaterialVariantResolver.AppliesTo(request))
                return new(false, false, "備考の派生語・穴埋め指定をExcel設定で確認します。");
            var usesSharedCatalog = profiles is null;
            if (usesSharedCatalog)
            {
                var namedExcel = ExcelMaterialNameMatcher.FindBestMatches(ExcelTemplateProfileStore.LoadDefault().Profiles, request.MaterialName);
                if (namedExcel.Count == 1 && namedExcel[0].NamedQuestionRanges.Keys.Any(key =>
                    PdfMaterialProfileStore.NormalizeName(key) == PdfMaterialProfileStore.NormalizeName(request.Range)))
                    return new(false,false,"章名で指定された範囲をExcelの検証済み対応表で確認します。");
            }
            profiles ??= PdfMaterialProfileStore.Load();
            var name = PdfMaterialProfileStore.NormalizeName(request.MaterialName);
            var originalRange = request.Range;
            var combinedSteps = false;
            var readingStageDefault = false;
            var matches = profiles.Where(profile => profile.Aliases.Append(profile.DisplayName)
                .Any(alias => PdfMaterialProfileStore.NormalizeName(alias) == name)).ToArray();
            if(matches.Length==0)
            {
                matches=EnglishStageTestDefault.FindReading(request.MaterialName,profiles).ToArray();
                readingStageDefault=matches.Length>0;
            }
            if (matches.Length == 0)
            {
                var grouped = usesSharedCatalog ? SharedMaterialCatalog.Load().Items.FirstOrDefault(item =>
                    item.AutoEnabled && item.PdfVariants.Count > 0 && item.Aliases.Append(item.DisplayName)
                        .Any(alias=>PdfMaterialProfileStore.NormalizeName(alias)==name)) : null;
                if (grouped is not null && ChapterQuestionAddress.IsStructured(request.Range))
                {
                    var children=profiles.Where(p=>grouped.PdfVariants.Any(v=>v.Id==p.Id)).ToArray();
                    var addressProfile=CreateAddressProfile(grouped,children);
                    if(addressProfile is null)return new(true,false,"このPDFには章_問番号の対応表がありません。STEP・部などの登録名と対応表を確認してください。");
                    matches=[addressProfile];
                }
                else if (grouped is { CombinePdfVariantRanges: true })
                {
                    if (request.MaterialNotes.Contains("STEP",StringComparison.OrdinalIgnoreCase))
                        return new(true,false,"備考にSTEPの指定があります。両STEPを混ぜず、教材名でSTEP1またはSTEP2を指定して原本と照合してください。");
                    var stepBounds = request.Range.Split('-', StringSplitOptions.TrimEntries);
                    if (stepBounds.Length != 2 || !int.TryParse(stepBounds[0],out var first) || !int.TryParse(stepBounds[1],out var last) || first < 1 || last < first)
                        return new(true,false,"STEP共通の範囲は「開始番号-終了番号」で指定してください。");
                    var children=profiles.Where(p=>grouped.PdfVariants.Any(v=>v.Id==p.Id)).ToArray();
                    if (children.Length != grouped.PdfVariants.Count || last > children.Max(p=>p.Questions.Max(q=>q.Number)))
                        return new(true,false,"STEP共通の指定範囲を登録済みの問題番号内で確認してください。");
                    var selected=children.SelectMany(p=>p.Questions.Where(q=>q.Number>=first && q.Number<=last)).ToArray();
                    if(selected.Length==0)return new(true,false,"指定したSTEP共通範囲に問題がありません。");
                    var hashes=new Dictionary<string,string>();
                    foreach(var child in children)
                    foreach(var (file,hash) in child.VerifiedFileHashes??new Dictionary<string,string>())
                    {
                        if(hashes.TryGetValue(file,out var previous) && previous!=hash)throw new InvalidDataException("STEP間でPDF原本の照合値が異なります。");
                        hashes[file]=hash;
                    }
                    matches=[new(grouped.Id+"-combined",grouped.DisplayName,[],selected.Select((q,i)=>q with{Number=i+1}).ToArray(),VerifiedFileHashes:hashes)];
                    request=request with{Range=$"1-{selected.Length}"};
                    combinedSteps=true;
                }
                else if (grouped is not null)
                    return new(true,false,"この教材はSTEP・部などを区別して指定してください。登録名：" +
                        string.Join(" ／ ",grouped.PdfVariants.Select(p=>p.DisplayName)));
                var pending = usesSharedCatalog ? SharedMaterialCatalog.Load().Items.FirstOrDefault(item => item.Kind != "Excel" && !item.AutoEnabled &&
                    item.Aliases.Append(item.DisplayName).Any(alias => PdfMaterialProfileStore.NormalizeName(alias) == name)) : null;
                if (pending is not null)
                {
                    if (ExcelMaterialNameMatcher.FindBestMatches(ExcelTemplateProfileStore.LoadDefault().Profiles, request.MaterialName).Count > 0)
                        return new(false, false, "登録済みのExcel教材です。");
                    return new(true, false, string.IsNullOrWhiteSpace(pending.RegistrationReviewReason)
                        ? "PDF教材はカタログ登録済みですが、問題番号とページの対応などの作成設定が未完了です。「PDF教材を登録」で対応表・使用ファイルを確認して登録してください。"
                        : "PDF教材の登録は保留中です：" + pending.RegistrationReviewReason + " 資料を確認後、「PDF教材を登録」で設定してください。");
                }
                if (name.StartsWith("段階突破", StringComparison.Ordinal))
                    return new(true, false, $"この段階突破PDFは未登録です：{request.MaterialName}。科目・年度・段階・回が一致するPDFを用意し、「PDF教材を登録」で段階突破として登録してください。別年度・別の回は自動選択しません。");
                if(matches.Length==0)return new(false, false, "未登録のPDF教材です。");
            }
            if (matches.Length != 1) return new(true, false, "PDF教材名が複数の登録に一致しています。");
            var profile = matches[0];
            if (usesSharedCatalog && ChapterQuestionAddress.IsStructured(request.Range) &&
                profile.QuestionAddresses is not { Count: > 0 })
            {
                var family = SharedMaterialCatalog.Load().Items.FirstOrDefault(item => item.AutoEnabled &&
                    item.PdfVariants.Any(variant => variant.Id == profile.Id));
                var addressVariants = family is null ? [] : profiles.Where(p =>
                    family.PdfVariants.Any(v => v.Id == p.Id) && p.QuestionAddresses is { Count: > 0 }).ToArray();
                // Only a single explicitly mapped address variant can be chosen.
                // Plain numbers continue to use the original unit interpretation.
                if (addressVariants.Length == 1) profile = addressVariants[0];
            }
            var bounds = request.Range.Split('-');
            var start=0;var end=0;
            if(ChapterQuestionAddress.IsStructured(request.Range))
            {
                if(!ChapterQuestionAddress.TryParseRange(request.Range,out var first,out var last))
                    return new(true,false,"章_問番号は「2_3」または「2_3-2_5」で指定してください。");
                if(profile.QuestionAddresses is not {Count:>0} addresses)
                    return new(true,false,"このPDFには章_問番号の対応表が登録されていません。数字を連結して代用することはありません。");
                (start,end)=ChapterQuestionAddress.Resolve(addresses.ToDictionary(pair=>pair.Key,pair=>new[]{pair.Value,pair.Value}),first,last);
            }
            else if (bounds.Length != 2 || !int.TryParse(bounds[0], out start) || !int.TryParse(bounds[1], out end) || start < 1 || end < start)
                return new(true, false, "範囲を「開始番号-終了番号」の形で確認してください。");
            if (profile.IsStageTest && (start != 1 || end != 1 || request.QuestionCount != 1))
                return new(true, false, "段階突破は範囲1-1・問題数1で全ページを作成します。");
            var inRange = profile.Questions.Where(question => question.Number >= start && question.Number <= end).OrderBy(question => question.Number).ToArray();
            if (profile.AllowSparseRanges && end > profile.Questions.Max(question => question.Number))
                return new(true, false, $"このPDFの練習問題の項目番号は{profile.Questions.Max(question => question.Number)}までです。原本の範囲を確認してください。");
            if (!profile.AllowSparseRanges && (long)end - start + 1 != inRange.Length)
                return new(true, false, $"指定範囲 {start}-{end} に未登録の問題番号があります。登録済み：{string.Join("、", profile.Questions.Select(q => q.Number).Distinct().Order().Take(30))}。原本の範囲を確認し、必要なら「PDF教材を登録」で対応表を補完してください。");
            if (inRange.Length == 0)
                return new(true, false, "指定範囲には、このPDFに収録された練習問題がありません。原本と登録済みの項目番号を確認してください。");
            var printWholeRange = profile.PrintWholeRange || request.PrintEntirePdfRange;
            if (printWholeRange && request.UsePdfPageCount) return new(true,false,"全範囲印刷とページ数指定は同時に指定できません。");
            if (request.QuestionCount < 1 || (!printWholeRange && !request.UsePdfPageCount && request.QuestionCount > inRange.Length))
                return new(true, false, $"問題数は1-{inRange.Length}問で指定してください。");
            var files = knownPdfCandidates ?? folders.Where(Directory.Exists).Distinct(StringComparer.OrdinalIgnoreCase)
                .SelectMany(folder => Directory.EnumerateFiles(folder, "*", SearchOption.AllDirectories))
                .Where(path => path.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase))
                .Select(Path.GetFullPath).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
            var resolvedPaths = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            string Resolve(string fileName)
            {
                if (resolvedPaths.TryGetValue(fileName, out var path)) return path;
                var candidates = knownPdfCandidates is null ? files : files.Where(candidate =>
                    string.Equals(Path.GetFileName(candidate), fileName, StringComparison.OrdinalIgnoreCase) &&
                    File.Exists(candidate)).ToArray();
                var expectedHash = profile.VerifiedFileHashes?.GetValueOrDefault(fileName);
                path = PdfFileResolutionService.Resolve(fileName, candidates, expectedHash);
                resolvedPaths.Add(fileName, path);
                return path;
            }
            var resolved = inRange.Select(question => new ResolvedPdfQuestion(question.Number, Resolve(question.FileName), question.Pages,
                string.IsNullOrWhiteSpace(question.AnswerFileName) ? null : Resolve(question.AnswerFileName), question.AnswerPages, question.ExpectedPageCount,
                profile.VerifiedFileHashes?.GetValueOrDefault(question.FileName))).ToArray();
            foreach (var group in resolved.Where(q => q.ExpectedPageCount.HasValue).GroupBy(q => q.Path))
            {
                var actual = PdfMaterialGenerationService.GetPageCount(group.Key);
                if (group.Any(q => q.ExpectedPageCount != actual))
                    return new(true, false, $"PDF総ページ数が対応表と違います：{Path.GetFileName(group.Key)}（実際：{actual}ページ）。版・ファイルを確認してください。");
                foreach (var question in group) PdfMaterialGenerationService.ParsePages(question.Pages, actual);
            }
            if(request.UsePdfPageCount)
            {
                var physical=new List<ResolvedPdfQuestion>();
                var seen=new HashSet<(string Path,int Page)>();
                foreach(var q in resolved)
                {
                    if(q.AnswerPath is not null)return new(true,false,"ページ数指定は問題PDFのみの教材に対応します。解答付きの教材は問題数で指定してください。");
                    var total=q.ExpectedPageCount??PdfMaterialGenerationService.GetPageCount(q.Path);
                    foreach(var n in PdfMaterialGenerationService.ParsePages(q.Pages,total))
                        if(seen.Add((q.Path,n)))physical.Add(q with{Number=physical.Count+1,Pages=n.ToString(System.Globalization.CultureInfo.InvariantCulture)});
                }
                if(request.QuestionCount>physical.Count)return new(true,false,$"指定範囲のPDFは{physical.Count}ページです。印刷ページ数を確認してください。");
                resolved=physical.ToArray();
            }
            return new(true, true, printWholeRange
                ? $"PDF連携準備OK：指定範囲 {originalRange} の全{inRange.Length}{(profile.PrintWholeRange ? "章" : "区分")}のページを出力します。小問の抽選はしません。"
                : request.UsePdfPageCount ? $"PDF連携準備OK：範囲 {originalRange} の{resolved.Length}ページから、物理的に{request.QuestionCount}ページを抽選します。"
                : profile.IsStageTest
                ? (readingStageDefault?"英語の種類が未指定のため、同じ年度・段階・回の長文を使用します。\n":"")+
                    "段階突破PDF連携準備OK：全ページを作成します（問題・解答を分けません）"
                : $"PDF連携準備OK：範囲 {originalRange}／{request.QuestionCount}問（範囲から抽選）" +
                    (combinedSteps ? "／STEP1・STEP2の両方を抽選対象にします" : "") +
                    (profile.AllowSparseRanges ? "／PDFに未収録の項目番号は除外します" : ""), resolved,
                    EffectiveQuestionCount: printWholeRange ? inRange.Length : null);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or InvalidOperationException or ArgumentException or System.Text.Json.JsonException or PdfReaderException)
        {
            return new(true, false, $"PDF教材設定を確認してください：{exception.Message}");
        }
    }

    private static PdfMaterialProfile? CreateAddressProfile(SharedMaterialEntry entry,IReadOnlyList<PdfMaterialProfile> children)
    {
        var addresses=children.SelectMany(p=>(p.QuestionAddresses??new Dictionary<string,int>()).Select(pair=>
            (Address:pair.Key,Question:p.Questions.Single(q=>q.Number==pair.Value),Hashes:p.VerifiedFileHashes)))
            .OrderBy(p=>int.Parse(p.Address.Split('_')[0],System.Globalization.CultureInfo.InvariantCulture))
            .ThenBy(p=>int.Parse(p.Address.Split('_')[1],System.Globalization.CultureInfo.InvariantCulture)).ToArray();
        if(addresses.Length==0)return null;
        if(addresses.Select(p=>p.Address).Distinct().Count()!=addresses.Length)
            throw new InvalidDataException("章_問番号の対応が複数のPDF登録で重複しています。");
        var hashes=new Dictionary<string,string>();
        foreach(var item in addresses)
            foreach(var (file,hash) in item.Hashes??new Dictionary<string,string>())
            {
                if(hashes.TryGetValue(file,out var prior)&&prior!=hash)throw new InvalidDataException("PDF原本の照合値が一致しません。");
                hashes[file]=hash;
            }
        return new(entry.Id+"-addresses",entry.DisplayName,entry.Aliases,
            addresses.Select((p,i)=>p.Question with {Number=i+1}).ToArray(),VerifiedFileHashes:hashes,
            QuestionAddresses:addresses.Select((p,i)=>(p.Address,Number:i+1)).ToDictionary(p=>p.Address,p=>p.Number));
    }

    public static ExcelPdfGenerationResult Generate(TestGenerationPlan plan, string outputFolder)
    {
        var available = plan.PdfQuestions ?? throw new ArgumentException("PDFの対応表がありません。", nameof(plan));
        if (plan.QuestionCount < 1 || plan.QuestionCount > available.Count)
            throw new ArgumentException("問題数が登録範囲外です。", nameof(plan));
        var shuffled = available.ToArray();
        Random.Shared.Shuffle(shuffled);
        var selected = shuffled.Take(plan.QuestionCount).OrderBy(question => question.Number).ToArray();
        Directory.CreateDirectory(outputFolder);
        var paths = TestPdfOutputPaths.FindAvailable(outputFolder, plan.StudentName, plan.MaterialName,
            plan.Range, plan.QuestionCount, selected.All(question => question.AnswerPath is not null));
        var created = new List<string>(2);

        void Export(string destination, bool isAnswer)
        {
            using var output = new PdfDocument();
            var exportedPages = new Dictionary<string, HashSet<int>>(StringComparer.OrdinalIgnoreCase);
            var inputs = new Dictionary<string, PdfDocument>(StringComparer.OrdinalIgnoreCase);
            try
            {
                foreach (var question in selected)
                {
                    var source = isAnswer ? question.AnswerPath! : question.Path;
                    if (!isAnswer && question.ExpectedSha256 is { Length: > 0 } expectedHash &&
                        !string.Equals(WorkbookResolutionService.GetHash(source), expectedHash, StringComparison.OrdinalIgnoreCase))
                        throw new InvalidOperationException($"確認後にPDFの内容が変わりました：{source}。レポートの確認画面から再度読み込んでください。");
                    if (!exportedPages.TryGetValue(source, out var seenPages))
                    {
                        seenPages = [];
                        exportedPages.Add(source, seenPages);
                    }
                    // Dense question maps can refer to the same source hundreds of times.
                    if (!inputs.TryGetValue(source, out var input))
                    {
                        input = PdfReader.Open(source, PdfDocumentOpenMode.Import);
                        inputs.Add(source, input);
                    }
                    if (!isAnswer && question.ExpectedPageCount.HasValue && question.ExpectedPageCount != input.PageCount)
                        throw new InvalidOperationException($"PDF総ページ数が対応表と違います：{source}。版・ファイルを確認してください。");
                    try
                    {
                        var pages = PdfMaterialGenerationService.ParsePages(isAnswer ? question.AnswerPages : question.Pages, input.PageCount);
                        foreach (var page in pages)
                        {
                            if (seenPages.Add(page))
                                output.AddPage(input.Pages[page - 1]);
                        }
                    }
                    catch (ArgumentException exception)
                    {
                        throw new InvalidOperationException($"{plan.MaterialName}／問題番号 {question.Number}／PDF：{source}：{exception.Message}", exception);
                    }
                }
                using var stream = new FileStream(destination, FileMode.CreateNew, FileAccess.Write);
                created.Add(destination);
                output.Save(stream, closeStream: false);
            }
            finally
            {
                foreach (var input in inputs.Values) input.Dispose();
            }
        }
        try
        {
            Export(paths.ProblemPdfPath, false);
            if (paths.AnswerPdfPath is not null) Export(paths.AnswerPdfPath, true);
            return paths;
        }
        catch
        {
            foreach (var path in created)
            {
                try { File.Delete(path); }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            }
            throw;
        }
    }
}
