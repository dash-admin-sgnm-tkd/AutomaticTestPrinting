using System.Globalization;
using System.IO;
using System.Text;
using System.Windows;
using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.App;

public partial class MainWindow
{
    private InstructionReviewRow[] GetInstructionReviewRows()=>_recognitionResults.SelectMany(report=>report.Requests.Select(request=>
    {
        var original=request.OriginalCandidate;
        return new InstructionReviewRow(report.TeacherName,report.SourcePath,report.StudentName,original.MaterialName,original.Range,
            original.QuestionCount>0?original.QuestionCount.ToString(CultureInfo.InvariantCulture):"",original.RequestDetails,original.MaterialNotes,
            report.IsDirectSource?request.InitialInstructionReviewReason:"",
            request.IsValid?"修正済み":!report.IsIncluded||!request.IsIncluded?"スキップ中":"要確認",report.LessonDate);
    })).ToArray();

    private async void SaveInstructionReview_Click(object sender,RoutedEventArgs e)
    {
        if(_isBusy)return;
        try
        {
            var rows=GetInstructionReviewRows();
            if(!rows.Any(row=>row.Reason.Length>0))
            {
                MessageBox.Show(this,"作成指示の確認対象はありません。教材ファイル不足・未登録・アプリ未対応は、講師別集計に含めていません。","作成指示の確認");return;
            }
            var unknown=_recognitionResults.Where(report=>report.IsDirectSource&&string.IsNullOrWhiteSpace(report.TeacherName)&&
                report.Requests.Any(request=>request.InitialInstructionReviewReason.Length>0)).ToArray();
            if(unknown.Length>0)
            {
                var dates=_recognitionResults.Where(r=>r.IsDirectSource&&r.LessonDate.HasValue).Select(r=>r.LessonDate!.Value).ToArray();
                var lookup=new ManabieImportWindow(ReportInboxFolderTextBox.Text,teacherLookupOnly:true){Owner=this};
                if(dates.Length>0)lookup.SetPeriod(dates.Min(),dates.Max());
                lookup.ShowDialog();
                foreach(var report in _recognitionResults.Where(r=>r.IsDirectSource&&string.IsNullOrWhiteSpace(r.TeacherName)))
                {
                    try{report.TeacherName=ManabieDirectReport.Load(report.SourcePath).TeacherName;}
                    catch(Exception error) when(error is IOException or UnauthorizedAccessException or System.Text.Json.JsonException){ }
                }
                rows=GetInstructionReviewRows();
            }
            if(string.IsNullOrWhiteSpace(OutputFolderTextBox.Text)){MessageBox.Show(this,"出力フォルダーを設定してください。");return;}
            var folder=Path.Combine(OutputFolderTextBox.Text,"処理ログ",$"作成指示の確認_{DateTime.Now:yyyyMMdd_HHmmssfff}_{Guid.NewGuid().ToString("N")[..4]}");
            Directory.CreateDirectory(folder);
            var csv=ReportInstructionReview.CreateCsv(rows);
            var encoding=new UTF8Encoding(true);
            await File.WriteAllTextAsync(Path.Combine(folder,"講師別集計.csv"),csv.Summary,encoding);
            await File.WriteAllTextAsync(Path.Combine(folder,"指示の確認一覧.csv"),csv.Details,encoding);
            var issueCount=rows.Count(row=>row.Reason.Length>0);
            var missing=rows.Where(row=>row.Reason.Length>0&&string.IsNullOrWhiteSpace(row.TeacherName)).Select(row=>row.SourcePath).Distinct().Count();
            StatusText.Text=$"指示の確認一覧を保存しました：{issueCount}件";
            MessageBox.Show(this,$"講師別集計と、元の指示・確認理由の一覧を保存しました。\n\n{folder}"+
                (missing>0?$"\n\n講師名未取得のレポートが{missing}件あります。詳細画面の「担当講師」を入力して再保存できます。":"")+
                "\n\n教材不足・アプリ未対応は集計対象外です。内容は原本と照合してください。","作成指示の確認一覧");
        }
        catch(Exception error) when(error is IOException or UnauthorizedAccessException or InvalidOperationException or System.Text.Json.JsonException)
        {MessageBox.Show(this,$"確認一覧を保存できませんでした。\n{error.Message}","作成指示の確認一覧");}
    }
}
