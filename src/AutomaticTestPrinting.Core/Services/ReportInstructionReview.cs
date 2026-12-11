using System.Text.RegularExpressions;

namespace AutomaticTestPrinting.Core.Services;

public sealed record InstructionReviewRow(string TeacherName,string SourcePath,string StudentName,string MaterialName,
    string Range,string Count,string RequestDetails,string Notes,string Reason,string CurrentState,DateOnly? LessonDate=null);

/// <summary>Flags instructions to verify, never scores file absence or unsupported features as staff mistakes.</summary>
public static class ReportInstructionReview
{
    public static string GetReason(string range,string count,string details,bool valid,bool policyExcluded,string validation)
    {
        if(valid||policyExcluded)return "";
        var value=string.Concat(range.Normalize(System.Text.NormalizationForm.FormKC).Where(c=>!char.IsWhiteSpace(c)));
        var rawDetails=Regex.Replace(details,@"^\s*[①-⑳]\s*","");
        var instruction=string.Concat(rawDetails.Normalize(System.Text.NormalizationForm.FormKC).Where(c=>!char.IsWhiteSpace(c)));
        // An explicit selection written in the request may be unsupported by the parser;
        // do not label its placeholder range as a missing teacher instruction.
        if(string.IsNullOrWhiteSpace(count)&&Regex.IsMatch(instruction,@"^[1-9]\d*[-ー〜～~–—][1-9]\d*(?:章)?から[1-9]\d{0,2}(?:問|題)?$"))return "";
        if(string.IsNullOrWhiteSpace(count)&&Regex.IsMatch(instruction,@"^(?:第)?[1-9]\d*章$"))
            return "作成依頼欄に章番号だけがあり、問題数を確定できません。範囲と問題数を分けて指定してください。";
        if(value is "0-0" or "0")return "出題範囲が0です。実際の問題番号・章・単元を確認してください。";
        if(string.IsNullOrWhiteSpace(value)||value=="範囲を確認"||value.All(c=>c=='-'))return "出題範囲を確定できません。範囲と番号の単位を確認してください。";
        if(validation.StartsWith("範囲は",StringComparison.Ordinal))return "指定範囲が現在の教材設定と一致しません。原本の範囲・教材の版・登録上限を照合してください。";
        if(validation.StartsWith("範囲を「開始番号",StringComparison.Ordinal))
        {
            if(Regex.IsMatch(value,@"^[1-9]\d*$"))return "単一の数字だけでは章・単元・問題番号を区別できません。番号の単位を明記してください。";
            if(Regex.IsMatch(value,@"^[1-9]\d*(?:[,、][1-9]\d*)+章?$"))return "複数の範囲が1欄にあります。範囲を分け、合計・各範囲の問題数を明記してください。";
        }
        return "";
    }
    public static (string Summary,string Details) CreateCsv(IReadOnlyList<InstructionReviewRow> rows)
    {
        static string Teacher(string value)=>string.IsNullOrWhiteSpace(value)?"講師名未取得":value.Trim();
        static string Key(string value)=>string.Concat(Teacher(value).Where(c=>!char.IsWhiteSpace(c)));
        static string Cell(string value)
        {
            if(value.TrimStart() is {Length:>0} text && "=+-@".Contains(text[0]))value="'"+value;
            return "\""+value.Replace("\"","\"\"",StringComparison.Ordinal)+"\"";
        }
        static string Line(params string[] values)=>string.Join(',',values.Select(Cell));
        var summary=new List<string>{"担当講師,確認対象レポート数,確認が必要な指示数,読込レポート数,依頼数,修正済みの指示数"};
        foreach(var group in rows.GroupBy(row=>Key(row.TeacherName)).OrderBy(g=>g.Key,StringComparer.Ordinal))
        {
            var issues=group.Where(row=>row.Reason.Length>0).ToArray();
            if(issues.Length==0)continue;
            summary.Add(Line(Teacher(group.First().TeacherName),issues.Select(r=>r.SourcePath).Distinct(StringComparer.OrdinalIgnoreCase).Count().ToString(System.Globalization.CultureInfo.InvariantCulture),
                issues.Length.ToString(System.Globalization.CultureInfo.InvariantCulture),group.Select(r=>r.SourcePath).Distinct(StringComparer.OrdinalIgnoreCase).Count().ToString(System.Globalization.CultureInfo.InvariantCulture),
                group.Count().ToString(System.Globalization.CultureInfo.InvariantCulture),issues.Count(r=>r.CurrentState=="修正済み").ToString(System.Globalization.CultureInfo.InvariantCulture)));
        }
        var details=new List<string>{"担当講師,特訓日,生徒名,レポートファイル,教材名,元の範囲,元の問題数,作成依頼の原文,備考の原文,確認理由,現在の状態"};
        foreach(var row in rows.Where(r=>r.Reason.Length>0).OrderBy(r=>Key(r.TeacherName),StringComparer.Ordinal).ThenBy(r=>r.SourcePath,StringComparer.OrdinalIgnoreCase))
            details.Add(Line(Teacher(row.TeacherName),row.LessonDate?.ToString("yyyy-MM-dd",System.Globalization.CultureInfo.InvariantCulture)??"",row.StudentName,Path.GetFileName(row.SourcePath),
                row.MaterialName,row.Range,row.Count,row.RequestDetails,row.Notes,row.Reason,row.CurrentState));
        return (string.Join("\r\n",summary)+"\r\n",string.Join("\r\n",details)+"\r\n");
    }
}
