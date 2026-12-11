using System.Text.Json;

namespace AutomaticTestPrinting.App.Services;

public static class ManabieDirectDom
{
    public static string Read(string lessonId)=>"""
    ((lessonId)=>{
      if(new URL(location.href).searchParams.get('lessonId')!==lessonId)return null;
      const deep=root=>{const roots=[root],out=new Set();if(root.shadowRoot)roots.push(root.shadowRoot);for(let i=0;i<roots.length;i++)for(const e of roots[i].querySelectorAll('*')){out.add(e);if(e.shadowRoot)roots.push(e.shadowRoot);}return [...out];};
      const text=node=>{
        if(node.nodeType===3)return node.textContent||'';
        if(node.nodeType!==1&&node.nodeType!==11)return '';
        if(node.nodeType===1&&['SCRIPT','STYLE','SVG'].includes(node.tagName))return '';
        if(node.tagName==='SLOT'){const assigned=node.assignedNodes({flatten:true});return [...(assigned.length?assigned:node.childNodes)].map(text).join(' ');}
        return [...(node.shadowRoot?node.shadowRoot.childNodes:node.childNodes)].map(text).join(' ');
      };
      const compact=s=>s.replace(/\s+/g,'');
      const elements=deep(document);
      if(elements.some(e=>(e.getAttribute('aria-busy')==='true'||e.getAttribute('role')==='progressbar'||e.tagName==='LIGHTNING-SPINNER')&&e.getClientRects().length>0))return null;
      const heading=e=>(e.shadowRoot||e).querySelector('h3')?.textContent.trim();
      const sections=elements.filter(e=>e.tagName==='C-EXPANDABLE-SECTION-CUSTOM');
      const next=sections.filter(e=>heading(e)==='次回までの宿題');
      const stage=sections.filter(e=>heading(e)==='段階突破テスト');
      const warnings=[];
      const fields=root=>{
        const result={};
        for(const host of deep(root).filter(e=>e.tagName==='C-TYPOGRAPHY-WITH-LABEL')){
          const parts=deep(host).filter(e=>e.tagName==='C-TYPOGRAPHY');
          if(parts.length!==2)continue;
          const label=parts[0].textContent.trim(),value=parts[1].textContent.trim();
          if(label in result && result[label]!==value)warnings.push('同じ欄名が重複しています：'+label);
          else result[label]=value;
        }return result;
      };
      let homeworkVerified=next.length===1,stageVerified=false;
      const homework=[];
      if(homeworkVerified){
        const tabs=deep(next[0]).filter(e=>e.tagName==='C-TAB');
        for(const tab of tabs){
          const f=fields(tab);
          const subjects=[...new Set(deep(tab).filter(e=>e.tagName==='C-TYPOGRAPHY').map(e=>compact(e.textContent.trim())).filter(s=>/^(高校|中学)?(英語|数学|物理|化学|生物|国語(?:（(?:現代文|古文|漢文)）)?|現代文|古文|漢文|日本史|世界史|地理|公共|政治.?経済|倫理)$/.test(s)))];
          if(!['テキスト','範囲','備考','テスト作成依頼'].every(k=>k in f))homeworkVerified=false;
          homework.push({materialName:f['テキスト']||'',subject:f['科目']||(subjects.length===1?subjects[0]:''),range:f['範囲']||'',notes:f['備考']==='--'?'':f['備考']||'',request:f['テスト作成依頼']||''});
        }
        if(tabs.length===0&&!text(next[0]).includes('表示情報がありません'))homeworkVerified=false;
      }
      const stages=[];
      if(stage.length===1){
        const tables=deep(stage[0]).filter(e=>e.tagName==='TABLE');
        const upcoming=tables.filter(table=>{
          const headers=[...table.querySelectorAll('thead th')].map(e=>compact(text(e))).filter(Boolean);
          return headers.length===4&&['科目','段階','年度','回'].every((h,i)=>headers[i]===h);
        });
        stageVerified=upcoming.length===1;
        for(const table of upcoming)for(const row of table.querySelectorAll('tbody tr')){
          const cells=[...row.querySelectorAll(':scope>td,:scope>th')].map(e=>text(e).trim());
          if(cells.length===1&&cells[0].includes('表示情報がありません'))continue;
          if(cells.length!==4){stageVerified=false;continue;}
          stages.push({subject:cells[0],level:cells[1],year:cells[2],round:cells[3]});
        }
      }
      const infoFields=elements.filter(e=>e.tagName==='C-TYPOGRAPHY-WITH-LABEL').flatMap(host=>{
        const p=deep(host).filter(e=>e.tagName==='C-TYPOGRAPHY');return p.length===2?[{label:p[0].textContent.trim(),value:p[1].textContent.trim()}]:[];
      });
      const info=infoFields.filter(f=>f.label==='特訓名').map(f=>f.value);
      const teachers=[...new Set(infoFields.filter(f=>f.label==='講師'||f.label==='担当講師').map(f=>f.value).filter(v=>v&&v!=='--'))];
      if(info.length!==1)return null;
      return {lessonId,lessonName:info[0],teacherName:teachers.length===1?teachers[0]:'',homeworkVerified,stageVerified,homework,stages,warnings};
    })(__LESSON__)
    """.Replace("__LESSON__",JsonSerializer.Serialize(lessonId),StringComparison.Ordinal);
}
