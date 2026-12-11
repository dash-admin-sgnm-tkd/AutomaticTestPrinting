using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.Json;
using System.Windows;
using AutomaticTestPrinting.Core.Services;
using AutomaticTestPrinting.App.Services;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.Wpf;
using Microsoft.Win32;

namespace AutomaticTestPrinting.App;

[SuppressMessage("Design", "CA1001", Justification="WPF window lifetime owns the cancellation source; SetBusy disposes it after each operation before closing is allowed.")]
public partial class ManabieImportWindow : Window
{
    private static readonly JsonSerializerOptions BrowserJson=new(){PropertyNameCaseInsensitive=true};
    private readonly ObservableCollection<ImportRow> _rows=[];
    private readonly List<CoreWebView2Frame> _frames=[];
    private readonly List<(Window Window,WebView2 Browser)> _popups=[];
    private CancellationTokenSource? _operation;
    private CoreWebView2Environment? _environment;
    private ManabieReportReference? _pendingReport;
    private TaskCompletionSource<byte[]>? _pendingPdf;
    private string? _pendingNonce;
    private string? _logPath;
    private readonly string? _browserProfileDirectory;
    private readonly bool _teacherLookupOnly;
    private readonly string? _teacherStorePath;
    public IReadOnlyList<string> SavedPaths => _savedPaths;
    public string SelectedFolder => FolderText.Text;
    private readonly List<string> _savedPaths=[];

    public ManabieImportWindow(string? inbox,string? browserProfileDirectory=null,bool teacherLookupOnly=false,string? teacherStorePath=null)
    {
        _browserProfileDirectory=browserProfileDirectory;
        _teacherLookupOnly=teacherLookupOnly;_teacherStorePath=teacherStorePath;
        InitializeComponent();ReportGrid.ItemsSource=_rows;FolderText.Text=inbox??"";
        var today=DateTime.Today;FromDate.SelectedDate=today.AddDays(-6);ToDate.SelectedDate=today;
        if(teacherLookupOnly)
        {
            Title="担当講師名を照合";
            HeadingText.Text="担当講師名を照合";
            InstructionsText.Text="保存済みレポートの担当講師名を一覧から照合します。ログイン後、「担当講師名を照合」を押してください。レポートは再取得しません。";
            ScanButton.Content="担当講師名を照合";ImportButton.Visibility=DirectCheck.Visibility=ForceCheck.Visibility=Visibility.Collapsed;
            FolderButton.IsEnabled=false;
            SaveFolderPanel.Visibility=SaveFolderHint.Visibility=Visibility.Collapsed;
        }
    }
    public void SetPeriod(DateOnly from,DateOnly to){FromDate.SelectedDate=from.ToDateTime(TimeOnly.MinValue);ToDate.SelectedDate=to.ToDateTime(TimeOnly.MinValue);}
    private async void Window_Loaded(object sender,RoutedEventArgs e)
    {
        try
        {
            var profile=_browserProfileDirectory??Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"AutomaticTestPrinting","ManabieBrowser");
            _environment=await CoreWebView2Environment.CreateAsync(userDataFolder:profile);
            await Browser.EnsureCoreWebView2Async(_environment);
            Configure(Browser.CoreWebView2);
            Browser.CoreWebView2.FrameCreated+=(_,args)=>
            {
                var frame=args.Frame;_frames.Add(frame);frame.Destroyed+=(_,_)=>_frames.Remove(frame);
                frame.WebMessageReceived+=PdfMessageReceived;
            };
            await NavigateAsync(ManabieReportImport.ListUrl,CancellationToken.None);
            ScanButton.IsEnabled=true;
            StatusText.Text="下のManabie画面でログインしてください。ログイン後に期間を選んで一覧を確認できます。";
        }
        catch(Exception error)
        {
            StatusText.Text="ブラウザを起動できませんでした。Microsoft Edge WebView2 Runtimeのインストール状態を確認してください。";
            MessageBox.Show(this,StatusText.Text+"\n"+error.GetType().Name,"Manabieの起動");
        }
    }
    private void Configure(CoreWebView2 core)
    {
        core.Profile.IsPasswordAutosaveEnabled=false;
        core.NewWindowRequested+=NewWindowRequested;
    }
    private async void NewWindowRequested(object? sender,CoreWebView2NewWindowRequestedEventArgs e)
    {
        if(_pendingReport is {} report && _pendingPdf is {} pending && ManabieReportImport.IsTeacherPdfUrl(e.Uri,report.LessonId))
        {
            e.Handled=true;
            await FetchPdfInFrameAsync(e.Uri,report,pending,_pendingNonce!);
            return;
        }
        // Ordinary login popups stay visible for the user to operate manually.
        var deferral=e.GetDeferral();e.Handled=true;
        try
        {
            var view=new WebView2();
            var popup=new Window{Title="Manabieの別ウィンドウ",Width=1000,Height=760,Owner=this,Content=view};
            _popups.Add((popup,view));
            popup.Closed+=(_,_)=>{_popups.RemoveAll(p=>p.Window==popup);view.Dispose();};
            popup.Show();
            await view.EnsureCoreWebView2Async(_environment);
            Configure(view.CoreWebView2);
            e.NewWindow=view.CoreWebView2;
        }
        catch(Exception error){_pendingPdf?.TrySetException(new InvalidOperationException("PDF用ウィンドウを開けませんでした。",error));}
        finally{deferral.Complete();}
    }
    private async Task FetchPdfInFrameAsync(string url,ManabieReportReference report,TaskCompletionSource<byte[]> pending,string nonce)
    {
        try
        {
            // Fetch only the URL opened by the source's teacher-PDF button, from its
            // authenticated same-origin iframe. Do not reconstruct export URLs or copy cookies.
            var script="""
            ((url,id,nonce)=>{
              if(new URL(location.href).searchParams.get('lessonId')!==id)return false;
              (async()=>{
                try{
                  const response=await fetch(url,{credentials:'include'});
                  if(!response.ok || !(response.headers.get('content-type')||'').toLowerCase().includes('application/pdf'))throw Error('not-pdf');
                  const length=Number(response.headers.get('content-length')||0);if(length>104857600)throw Error('too-large');
                  const bytes=new Uint8Array(await response.arrayBuffer());if(bytes.length>104857600)throw Error('too-large');
                  let binary='';for(let i=0;i<bytes.length;i+=32768)binary+=String.fromCharCode(...bytes.subarray(i,i+32768));
                  chrome.webview.postMessage(JSON.stringify({kind:'manabie-pdf',nonce,base64:btoa(binary)}));
                }catch(_){chrome.webview.postMessage(JSON.stringify({kind:'manabie-pdf',nonce,error:'PDFを取得できませんでした。ログインを確認し、講師用PDFが開けるか試してください。'}));}
              })();return true;
            })(__PDF_URL__,__LESSON__,__NONCE__)
            """.Replace("__PDF_URL__",JsonSerializer.Serialize(url),StringComparison.Ordinal)
                .Replace("__LESSON__",JsonSerializer.Serialize(report.LessonId),StringComparison.Ordinal)
                .Replace("__NONCE__",JsonSerializer.Serialize(nonce),StringComparison.Ordinal);
            foreach(var frame in _frames.ToArray())
            {
                try{if(await frame.ExecuteScriptAsync(script)=="true")return;}
                catch(System.Runtime.InteropServices.COMException){}
            }
            throw new InvalidOperationException("講師用PDFの取得元画面を確認できませんでした。一覧から再実行してください。");
        }
        catch(Exception error){pending.TrySetException(error);}
    }
    private sealed record PdfPayload(string Kind,string Nonce,string? Base64,string? Error);
    private void PdfMessageReceived(object? sender,CoreWebView2WebMessageReceivedEventArgs e)
    {
        if(_pendingPdf is not {} pending || _pendingNonce is null || !Uri.TryCreate(e.Source,UriKind.Absolute,out var source) ||
           source.Scheme!="https" || source.Host!="aver.my.site.com" || !source.AbsolutePath.StartsWith("/lessonreport/",StringComparison.Ordinal))return;
        try
        {
            var value=JsonSerializer.Deserialize<PdfPayload>(e.TryGetWebMessageAsString(),BrowserJson);
            if(value is null || value.Kind!="manabie-pdf" || value.Nonce!=_pendingNonce)return;
            if(value.Error is not null){pending.TrySetException(new InvalidOperationException(value.Error));return;}
            if(value.Base64 is null || value.Base64.Length>140000000)throw new InvalidDataException("PDFのデータ量が不正です。手動で取得してください。");
            pending.TrySetResult(Convert.FromBase64String(value.Base64));
        }
        catch(Exception error) when(error is JsonException or FormatException or InvalidDataException){pending.TrySetException(new InvalidDataException("PDFデータを確認できませんでした。再取得してください。",error));}
    }
    private async Task<T?> ReadAsync<T>(string script)
        =>JsonSerializer.Deserialize<T>(await Browser.CoreWebView2.ExecuteScriptAsync(script),BrowserJson);
    private async Task NavigateAsync(string url,CancellationToken token)
    {
        var loaded=new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        ulong? navigationId=null;
        void Starting(object? _,CoreWebView2NavigationStartingEventArgs e)
        {if(string.Equals(e.Uri,url,StringComparison.Ordinal))navigationId=e.NavigationId;}
        void Completed(object? _,CoreWebView2NavigationCompletedEventArgs e)
        {if(e.NavigationId!=navigationId)return;if(e.IsSuccess)loaded.TrySetResult(true);else loaded.TrySetException(new IOException("Manabieの画面を開けませんでした。ネット接続とログインを確認してください。"));}
        Browser.CoreWebView2.NavigationStarting+=Starting;
        Browser.CoreWebView2.NavigationCompleted+=Completed;
        try{Browser.CoreWebView2.Navigate(url);await loaded.Task.WaitAsync(TimeSpan.FromSeconds(40),token);}
        finally{Browser.CoreWebView2.NavigationCompleted-=Completed;Browser.CoreWebView2.NavigationStarting-=Starting;}
    }
    private static async Task WaitForAsync(Func<Task<bool>> ready,CancellationToken token,int seconds=35)
    {
        var end=DateTime.UtcNow.AddSeconds(seconds);
        while(DateTime.UtcNow<end)
        {
            token.ThrowIfCancellationRequested();if(await ready())return;await Task.Delay(300,token);
        }
        throw new TimeoutException("画面の読み込みが完了しませんでした。ログイン・ネット接続・絞り込み条件を確認して再実行してください。");
    }
    private async Task<ManabieDirectSnapshot> ReadDirectSnapshotAsync(string lessonId,CancellationToken token)
    {
        ManabieDirectSnapshot? snapshot=null,lastCandidate=null;
        string? stableJson=null;var firstValid=DateTime.UtcNow;var stableSince=DateTime.UtcNow;
        try
        {
            await WaitForAsync(async()=>
            {
                var foundValid=false;
                foreach(var frame in _frames.ToArray())
                {
                    try
                    {
                        var json=await frame.ExecuteScriptAsync(ManabieDirectDom.Read(lessonId));
                        var candidate=JsonSerializer.Deserialize<ManabieDirectSnapshot>(json,BrowserJson);
                        if(candidate is not null)lastCandidate=candidate;
                        if(candidate?.HomeworkVerified!=true||!candidate.StageVerified)continue;
                        foundValid=true;
                        if(stableJson is null)firstValid=DateTime.UtcNow;
                        if(stableJson!=json){stableJson=json;stableSince=DateTime.UtcNow;}
                        // Salesforce renders empty tables before its homework query completes.
                        if(DateTime.UtcNow-firstValid>=TimeSpan.FromSeconds(5)&&DateTime.UtcNow-stableSince>=TimeSpan.FromSeconds(2))
                        {snapshot=candidate;return true;}
                    }
                    catch(System.Runtime.InteropServices.COMException){}
                }
                if(!foundValid)stableJson=null;
                return false;
            },token);
        }
        catch(TimeoutException error)
        {
            var detail=lastCandidate is null?"指導簿の内容を取得できませんでした。":
                $"次回宿題欄：{(lastCandidate.HomeworkVerified?"確認済み":"確認できず")}（{lastCandidate.Homework.Count}教材）、段階突破欄：{(lastCandidate.StageVerified?"確認済み":"確認できず")}。";
            throw new TimeoutException(detail+" 読み込みが安定しませんでした。この指導簿を再取得するか、「テスト依頼を直接取り込む」のチェックを外してPDF取得を試してください。",error);
        }
        return snapshot!;
    }
    private static string ClickButton(string text)=>"(()=>{const b=[...document.querySelectorAll('button')].find(x=>x.innerText.trim()==="+JsonSerializer.Serialize(text)+");if(!b||b.disabled)return false;b.click();return true;})()";
    private static string TeacherPdfClick(string lessonId)=>"""
        ((id)=>{
          if(new URL(location.href).searchParams.get('lessonId')!==id)return false;
          const roots=[document];
          for(let i=0;i<roots.length;i++){
            const buttons=[...roots[i].querySelectorAll('button')];
            const button=buttons.find(b=>b.value==='ExportPdfForTeacher') || buttons.find(b=>b.textContent.trim()==='PDF（講師用）出力');
            if(button && !button.disabled && button.getAttribute('aria-disabled')!=='true'){button.click();return true;}
            for(const element of roots[i].querySelectorAll('*'))if(element.shadowRoot)roots.push(element.shadowRoot);
          }
          return false;
        })(__LESSON__)
        """.Replace("__LESSON__",JsonSerializer.Serialize(lessonId),StringComparison.Ordinal);
    private async Task<bool> ClickAsync(string text)=>await ReadAsync<bool>(ClickButton(text));
    private async Task<bool> ListReady()=>await ReadAsync<bool>("!document.querySelector('[role=progressbar]') && (!!document.querySelector('table tbody tr a[href*=\"/lesson/lesson_reports/\"]') || document.body.innerText.includes('キーワードに関する情報は見つかりませんでした'))");
    private const string SnapshotScript="""
    (()=>{const headers=[...document.querySelectorAll('thead th')].map(h=>h.innerText.replace(/\s+/g,''));
      const teacherColumns=headers.map((h,i)=>['講師','講師名','担当講師'].includes(h)?i:-1).filter(i=>i>=0);
      const teacherColumn=teacherColumns.length===1?teacherColumns[0]:-1;
      return {rows:[...document.querySelectorAll('tbody tr')].flatMap(r=>{
      const a=r.querySelector('a[href*="/lesson/lesson_reports/"]');
        const cells=[...r.querySelectorAll('td')].map(c=>c.innerText.trim());
        return a?[{url:a.href,reportId:a.innerText.trim(),cells,teacherName:teacherColumn>=0?cells[teacherColumn]||'':''}]:[];
    }),hasNext:!!document.querySelector('button[aria-label="Go to next page"]:not(:disabled)')};})()
    """;
    private sealed record PageSnapshot(ManabieReportRow[] Rows,bool HasNext);

    private async void Scan_Click(object sender,RoutedEventArgs e)
    {
        if(FromDate.SelectedDate is not {} start || ToDate.SelectedDate is not {} end || end<start)
        {MessageBox.Show(this,"開始日と終了日を確認してください。");return;}
        var from=DateOnly.FromDateTime(start);var to=DateOnly.FromDateTime(end);
        _rows.Clear();SetBusy(true);var token=_operation!.Token;
        var lookupComplete=false;
        try
        {
            StatusText.Text="期間を指定して指導簿一覧を確認しています…";
            await NavigateAsync(ManabieReportImport.ListUrl,token);
            await WaitForAsync(async()=>Browser.Source?.AbsolutePath=="/lesson/lesson_reports" && await ListReady(),token);
            // Reset stale teacher/date/keyword filters before applying the selected dates.
            if(await ClickAsync("リセット"))await WaitForAsync(ListReady,token);
            await Browser.CoreWebView2.ExecuteScriptAsync("(()=>{const x=document.querySelector('input[placeholder=\"生徒名を入力\"]');if(x){const s=Object.getOwnPropertyDescriptor(HTMLInputElement.prototype,'value').set;s.call(x,'');x.dispatchEvent(new Event('input',{bubbles:true}));}})()");
            if(!await ClickAsync("フィルター"))throw new InvalidOperationException("指導簿一覧を開き、ログイン状態を確認してください。");
            await WaitForAsync(()=>ReadAsync<bool>("!!document.querySelector('input[name=startDate]') && !!document.querySelector('input[name=endDate]')"),token);
            var dateScript="""
            ((dates)=>{for(const [name,value] of Object.entries(dates)){
              const input=document.querySelector('input[name="'+name+'"]');if(!input)return false;
              const setter=Object.getOwnPropertyDescriptor(HTMLInputElement.prototype,'value').set;
              setter.call(input,value);input.dispatchEvent(new Event('input',{bubbles:true}));input.dispatchEvent(new Event('change',{bubbles:true}));input.blur();
            }return true;})(DATES)
            """.Replace("DATES",JsonSerializer.Serialize(new{startDate=start.ToString("yyyy/MM/dd",CultureInfo.InvariantCulture),endDate=end.ToString("yyyy/MM/dd",CultureInfo.InvariantCulture)}),StringComparison.Ordinal);
            if(!await ReadAsync<bool>(dateScript) || !await ClickAsync("適用"))throw new InvalidOperationException("日付の絞り込みを設定できません。画面の開始日と終了日を確認してください。");
            // Manabie renders applied filters as div[role=button], not native buttons.
            // Wait for those chips before checking loading state; React updates them asynchronously.
            await WaitForAsync(()=>ReadAsync<bool>("['開始日','終了日'].every(t=>[...document.querySelectorAll('[data-testid=\"FormFilterAdvancedChipList__chipItem\"][role=\"button\"]')].some(b=>b.getClientRects().length>0 && b.innerText.trim()===t))"),token);
            await WaitForAsync(ListReady,token);
            var all=new List<ManabieReportRow>();var seenPages=new HashSet<string>(StringComparer.Ordinal);
            for(var page=1;;page++)
            {
                var snapshot=await ReadAsync<PageSnapshot>(SnapshotScript)??throw new InvalidDataException("一覧を確認できません。");
                var signature=string.Join('|',snapshot.Rows.Select(r=>r.Url));
                if(!seenPages.Add(signature))throw new InvalidDataException("同じ一覧ページが繰り返されました。取得を中断しました。");
                all.AddRange(snapshot.Rows);
                StatusText.Text=$"一覧を確認中：{page}ページ／{all.Count}件";
                if(!snapshot.HasNext)break;
                if(page>=100)throw new InvalidOperationException("一覧が100ページを超えました。期間を短くして再実行してください。");
                await Browser.CoreWebView2.ExecuteScriptAsync("document.querySelector('button[aria-label=\"Go to next page\"]').click()");
                await WaitForAsync(async()=>await ListReady() && string.Join('|',(await ReadAsync<PageSnapshot>(SnapshotScript))!.Rows.Select(r=>r.Url))!=signature,token);
            }
            var reports=ManabieReportImport.Select(all,from,to);
            var teachers=reports.Select(report=>
            {
                var names=all.Where(row=>row.Url==report.DetailUrl&&string.Concat(row.ReportId.Where(c=>!char.IsWhiteSpace(c)))==report.ReportId)
                    .Select(row=>row.TeacherName.Trim()).Where(name=>name.Length>0&&name!="--").Distinct(StringComparer.Ordinal).ToArray();
                return new ManabieTeacherRecord(report,names.Length==1?names[0]:"");
            }).Where(row=>row.TeacherName.Length>0).ToArray();
            ManabieTeacherStore.Save(teachers,_teacherStorePath);
            foreach(var report in reports)
            {
                var imported=!string.IsNullOrWhiteSpace(FolderText.Text)&&ManabieImportBatch.WasImported(FolderText.Text,report,DirectCheck.IsChecked==true);
                _rows.Add(new(report,!imported||ForceCheck.IsChecked==true,imported?"取得済み":"未取得",teachers.FirstOrDefault(t=>t.Reference==report)?.TeacherName??""));
            }
            StatusText.Text=$"提出済みの指導簿 {_rows.Count}件。一覧のチェックを確認して保存してください。";
            if(_teacherLookupOnly)
            {
                if(teachers.Length==0)throw new InvalidOperationException("一覧の講師名を確認できませんでした。「講師」「講師名」「担当講師」の列を表示してください。講師名はレポートの詳細画面でも入力できます。");
                lookupComplete=true;
            }
        }
        catch(OperationCanceledException){StatusText.Text="一覧の確認を中止しました。";}
        catch(Exception error){StatusText.Text=Friendly(error);MessageBox.Show(this,StatusText.Text,"一覧を取得できませんでした");}
        finally{SetBusy(false);}
        if(lookupComplete)DialogResult=true;
    }
    private async void Import_Click(object sender,RoutedEventArgs e)
    {
        var selected=_rows.Where(r=>r.IsSelected).ToArray();if(selected.Length==0){MessageBox.Show(this,"取得する指導簿にチェックを入れてください。");return;}
        if(string.IsNullOrWhiteSpace(FolderText.Text)||!Directory.Exists(FolderText.Text)){MessageBox.Show(this,"保存先フォルダーを選んでください。");return;}
        var root=FolderText.Text;var force=ForceCheck.IsChecked==true;var direct=DirectCheck.IsChecked==true;
        if(FromDate.SelectedDate is not {} from||ToDate.SelectedDate is not {} to){MessageBox.Show(this,"開始日と終了日を確認してください。");return;}
        if(to<from||selected.Any(row=>row.Report.Date<DateOnly.FromDateTime(from)||row.Report.Date>DateOnly.FromDateTime(to)))
        {MessageBox.Show(this,"期間を変更した場合は、期間内の一覧を確認し直してください。");return;}
        _logPath=null;
        SetBusy(true);Progress.IsIndeterminate=false;Progress.Maximum=selected.Length;Progress.Value=0;var token=_operation!.Token;
        var succeeded=0;var skipped=0;var failed=0;var consecutiveTimeouts=0;
        var processed=new HashSet<ImportRow>();
        try
        {
            var batchFolder=ManabieImportBatch.Create(root,DateOnly.FromDateTime(from),DateOnly.FromDateTime(to));
            var store=new ManabieImportStore(batchFolder);
            _logPath=Path.Combine(batchFolder,$"Manabie取得結果_{DateTime.Now:yyyyMMdd_HHmmssfff}.csv");
            await File.WriteAllTextAsync(_logPath,"記録日時,発生工程,指導簿ID,特訓日,結果,内容\r\n",new UTF8Encoding(true),token);
            foreach(var row in selected)
            {
                token.ThrowIfCancellationRequested();
                try
                {
                    if(!force&&ManabieImportBatch.WasImported(root,row.Report,direct))
                    {row.Status="取得済み";skipped++;await LogAsync(row,"スキップ","取得履歴あり（処理済みへ移動したデータも含む）");continue;}
                    row.Error="";row.Status="取得中";StatusText.Text=$"{row.ReportId} の{(direct?"テスト依頼":"講師用PDF")}を取得しています（{Progress.Value+1}/{selected.Length}）";
                    _pendingReport=row.Report;_pendingPdf=new(TaskCreationOptions.RunContinuationsAsynchronously);_pendingNonce=Guid.NewGuid().ToString("N");
                    row.Stage="指導簿画面を開く";
                    await NavigateAsync(row.Report.DetailUrl,token);
                    if(direct)
                    {
                        row.Stage="次回宿題と段階突破を読み取る";
                        ManabieDirectSnapshot snapshot;
                        try{snapshot=await ReadDirectSnapshotAsync(row.Report.LessonId,token);}
                        catch(TimeoutException)
                        {
                            row.Stage="次回宿題と段階突破を再読み込み（1回）";
                            StatusText.Text=$"{row.ReportId} の読み込みを再試行しています…";
                            await LogAsync(row,"再試行","初回の読み込みがタイムアウト。保存前に指導簿を開き直します。");
                            await NavigateAsync(row.Report.DetailUrl,token);
                            snapshot=await ReadDirectSnapshotAsync(row.Report.LessonId,token);
                        }
                        row.Stage="直接取得データを保存する";
                        var directPath=await ManabieDirectReport.SaveAsync(batchFolder,row.Report,snapshot!,token);
                        _savedPaths.Add(directPath);row.Status="取込済み";succeeded++;consecutiveTimeouts=0;await LogAsync(row,"取込済み",Path.GetFileName(directPath));
                        continue;
                    }
                    row.Stage="講師用PDFボタンを探す";
                    await WaitForAsync(async()=>
                    {
                        foreach(var frame in _frames.ToArray())
                        {
                            try
                            {
                                var result=await frame.ExecuteScriptAsync(TeacherPdfClick(row.Report.LessonId));
                                if(result=="true")return true;
                            }
                            catch(System.Runtime.InteropServices.COMException){}
                        }
                        return false;
                    },token);
                    row.Stage="PDFを受信する";
                    var bytes=await _pendingPdf.Task.WaitAsync(TimeSpan.FromSeconds(90),token);
                    row.Stage="PDFを保存する";
                    var path=await store.SaveAsync(row.Report,bytes,token);
                    _savedPaths.Add(path);row.Status="保存済み";succeeded++;consecutiveTimeouts=0;await LogAsync(row,"保存済み",Path.GetFileName(path));
                }
                catch(OperationCanceledException){row.Status="中止";await LogAsync(row,"中止","再実行できます");throw;}
                catch(Exception error)
                {
                    failed++;row.Status="失敗";row.Error=row.Stage+"："+Friendly(error);await LogAsync(row,"失敗",row.Error);
                    if(error is TimeoutException){if(++consecutiveTimeouts>=3)break;}
                    else consecutiveTimeouts=0;
                }
                finally
                {
                    processed.Add(row);
                    _pendingPdf=null;_pendingReport=null;_pendingNonce=null;
                    foreach(var popup in _popups.ToArray())popup.Window.Close();
                    Progress.Value++;
                }
            }
            var remaining=selected.Length-processed.Count;
            StatusText.Text=$"保存{succeeded}件／取得済み{skipped}件／失敗{failed}件／未処理{remaining}件。レポートとCSVは「{Path.GetFileName(batchFolder)}」に保存しました。"+
                (remaining>0?"タイムアウトが3件続いたため中断しました。ログイン・接続を確認し、再実行してください。":failed>0?"失敗した指導簿は再取得、またはPDF取得を試してください。":"");
        }
        catch(OperationCanceledException){StatusText.Text=$"中止しました。保存済み{succeeded}件は保持しています。再実行で未取得分を取得できます。";}
        catch(Exception error){StatusText.Text=Friendly(error);}
        finally
        {
            try
            {
                foreach(var row in selected.Where(r=>!processed.Contains(r)&&_logPath is not null))
                {row.Status="未処理";await LogAsync(row,"未処理","中止または先行処理のエラー。再実行してください。");}
            }
            catch(IOException){StatusText.Text+=" 未処理一覧のCSV追記に失敗しました。画面の状態を確認してください。";}
            catch(UnauthorizedAccessException){StatusText.Text+=" CSV保存先に書き込めません。画面の状態を確認してください。";}
            SetBusy(false);
        }
    }
    private Task LogAsync(ImportRow row,string result,string detail)
    {
        static string Csv(string value)=>"\""+value.Replace("\"","\"\"",StringComparison.Ordinal).Replace("\r"," ",StringComparison.Ordinal).Replace("\n"," ",StringComparison.Ordinal)+"\"";
        return File.AppendAllTextAsync(_logPath!,string.Join(',',new[]{DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss",CultureInfo.InvariantCulture),row.Stage,row.ReportId,row.Date,result,detail}.Select(Csv))+"\r\n",Encoding.UTF8);
    }
    private static string Friendly(Exception error)=>error is InvalidDataException or InvalidOperationException or TimeoutException or IOException
        ?error.Message:"処理を完了できませんでした（"+error.GetType().Name+"）。ログイン・ネット接続・保存先の空き容量を確認して再実行してください。";
    private void SetBusy(bool busy)
    {
        if(busy)_operation=new();else{_operation?.Dispose();_operation=null;}
        ScanButton.IsEnabled=!busy&&Browser.CoreWebView2 is not null;HomeButton.IsEnabled=!busy;FolderButton.IsEnabled=!busy&&!_teacherLookupOnly;
        FromDate.IsEnabled=!busy;ToDate.IsEnabled=!busy;ForceCheck.IsEnabled=!busy;ReportGrid.IsEnabled=!busy;
        DirectCheck.IsEnabled=!busy;
        ImportButton.IsEnabled=!busy&&_rows.Count>0;CancelButton.IsEnabled=busy;Progress.IsIndeterminate=busy;
        Browser.IsHitTestVisible=!busy;
    }
    private void Cancel_Click(object sender,RoutedEventArgs e){_operation?.Cancel();StatusText.Text="中止しています…";}
    private void Home_Click(object sender,RoutedEventArgs e)=>Browser.CoreWebView2?.Navigate(ManabieReportImport.ListUrl);
    private void ImportMode_Changed(object sender,RoutedEventArgs e)
    {
        if(ImportButton is null)return;
        _rows.Clear();ImportButton.IsEnabled=false;
        ImportButton.Content=DirectCheck.IsChecked==true?"選択した依頼を取り込む":"選択したPDFを保存";
    }
    private void Folder_Click(object sender,RoutedEventArgs e)
    {
        var dialog=new OpenFolderDialog{Title="取得したレポートの保存先を選択"};
        if(dialog.ShowDialog(this)!=true)return;
        FolderText.Text=dialog.FolderName;
        _rows.Clear();ImportButton.IsEnabled=false;
        StatusText.Text="保存先を変更しました。期間内の一覧を確認し直してください。";
    }
    private void Window_Closing(object? sender,CancelEventArgs e)
    {
        if(_operation is not null){e.Cancel=true;_operation.Cancel();StatusText.Text="処理を中止しています。終了してから閉じてください。";return;}
        foreach(var popup in _popups.ToArray())popup.Window.Close();Browser.Dispose();
    }
    public sealed class ImportRow(ManabieReportReference report,bool selected,string status,string teacherName=""):INotifyPropertyChanged
    {
        public ManabieReportReference Report {get;}=report;
        public string ReportId=>Report.ReportId;
        public string TeacherName=>teacherName;
        public string Date=>Report.Date.ToString("yyyy/MM/dd",CultureInfo.InvariantCulture);
        public bool IsSelected {get;set;}=selected;
        private string _status=status;
        public string Status {get=>_status;set{_status=value;PropertyChanged?.Invoke(this,new(nameof(Status)));}}
        private string _error="";
        public string Error {get=>_error;set{_error=value;PropertyChanged?.Invoke(this,new(nameof(Error)));}}
        public string Stage {get;set;}="未開始";
        public event PropertyChangedEventHandler? PropertyChanged;
    }
}
