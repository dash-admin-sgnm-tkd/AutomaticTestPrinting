"""Build the user PDF from the editable Markdown. Requires reportlab and Windows Meiryo."""
from pathlib import Path
import re, html
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak, KeepTogether
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.colors import HexColor, white
from reportlab.lib.pagesizes import A4

root=Path(__file__).resolve().parents[1]
import xml.etree.ElementTree as ET
version=ET.parse(root/'Directory.Build.props').findtext('./PropertyGroup/Version')
pdfmetrics.registerFont(TTFont('JP',r'C:/Windows/Fonts/meiryo.ttc',subfontIndex=0))
pdfmetrics.registerFont(TTFont('JPBold',r'C:/Windows/Fonts/meiryob.ttc',subfontIndex=0))
pdfmetrics.registerFontFamily('JP',normal='JP',bold='JPBold',italic='JP',boldItalic='JPBold')
styles={
    'body':ParagraphStyle('body',fontName='JP',fontSize=9.5,leading=16,spaceAfter=8,wordWrap='CJK',textColor=HexColor('#243247')),
    'h2':ParagraphStyle('h2',fontName='JPBold',fontSize=20,leading=29,spaceAfter=16,wordWrap='CJK',textColor=HexColor('#184ab6'),keepWithNext=True),
    'h3':ParagraphStyle('h3',fontName='JPBold',fontSize=12,leading=20,spaceBefore=9,spaceAfter=7,wordWrap='CJK',keepWithNext=True),
    'cell':ParagraphStyle('cell',fontName='JP',fontSize=8.5,leading=14,wordWrap='CJK'),
    'title':ParagraphStyle('title',fontName='JPBold',fontSize=30,leading=43,textColor=HexColor('#123e91'),spaceAfter=20),
}
def fmt(s):
    s=html.escape(s)
    s=re.sub(r'\*\*(.+?)\*\*',r'<b>\1</b>',s)
    return s.replace('`','')
def p(s,style='body'): return Paragraph(fmt(s),styles[style])
source=(root/'docs/確認テスト作成_はじめての使い方.md').read_text(encoding='utf-8')
sections=re.split(r'^## ',source,flags=re.M)[1:]
story=[Spacer(1,22),p('確認テスト作成<br/>はじめての使い方'.replace('<br/>','\n'),'title'),
       p(f'Windows 11 / Excel 2021 64bit　　v{version}'),Spacer(1,18)]
for no,title,body in [('01','レポートを取り込む','Manabieから取得するか、保存済みのレポートを選びます。'),
                       ('02','内容を確認する','教材・範囲・問題数を原本と照合し、必要なところだけ直します。'),
                       ('03','PDFを作って印刷する','作成結果の一覧と本文を確認してから、校舎のプリンターで印刷します。')]:
    t=Table([[p(no,'h2'),p(title,'h3')],[p(''),p(body)]],colWidths=[48,447])
    t.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,-1),HexColor('#eff5ff')),('TOPPADDING',(0,0),(-1,-1),10),('BOTTOMPADDING',(0,0),(-1,-1),6),('VALIGN',(0,0),(-1,-1),'TOP')]))
    story.extend([t,Spacer(1,15)])
story.extend([Spacer(1,12),p('毎回の確認：原本 → 読み取り結果 → 作成したPDF → 印刷した紙','h3'),
              p('このアプリは印刷用PDFを作成します。印刷はPDFを開いて行います。数学・物理・化学・生物の通常テストは原則対象外ですが、化学・生物のリードLightノートは対象です。段階突破は全科目対象です。'),
              p('初回は「1. 初回の準備」から。設定済みなら「2. レポートを取り込む」から進めてください。')])
for sec in sections:
    heading,*lines=sec.splitlines()
    if heading.startswith('最初に覚える'):continue
    if not heading.startswith('更新・'):story.append(PageBreak())
    story.append(p(heading,'h2' if not heading.startswith('更新・') else 'h3'))
    i=0
    while i<len(lines):
        line=lines[i].strip()
        if not line:i+=1;continue
        if line.startswith('|'):
            rows=[]
            while i<len(lines) and lines[i].strip().startswith('|'):
                cells=[c.strip() for c in lines[i].strip().strip('|').split('|')]
                if not all(re.fullmatch(r'[- :]+',c) for c in cells):rows.append([p(c,'cell') for c in cells])
                i+=1
            widths={2:[125,370],4:[170,95,60,170]}.get(len(rows[0]),[495/len(rows[0])]*len(rows[0]))
            t=Table(rows,colWidths=widths,repeatRows=1,hAlign='LEFT')
            t.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),HexColor('#dfeaff')),('ROWBACKGROUNDS',(0,1),(-1,-1),[white,HexColor('#f5f7fa')]),('GRID',(0,0),(-1,-1),0.4,HexColor('#d0d8e5')),('VALIGN',(0,0),(-1,-1),'TOP'),('LEFTPADDING',(0,0),(-1,-1),8),('RIGHTPADDING',(0,0),(-1,-1),8),('TOPPADDING',(0,0),(-1,-1),7),('BOTTOMPADDING',(0,0),(-1,-1),7)]))
            story.extend([t,Spacer(1,12)]);continue
        if line.startswith('### '):story.append(p(line[4:],'h3'))
        else:story.append(p(line))
        i+=1
out=root/'docs/確認テスト作成_はじめての使い方.pdf'
def footer(c,doc):
    c.setStrokeColor(HexColor('#d7e0ee'));c.line(50,40,545,40)
    c.setFont('JP',8);c.setFillColor(HexColor('#667085'))
    c.drawString(50,25,f'確認テスト作成 / はじめての使い方 / v{version}')
    c.drawRightString(545,25,str(doc.page))
doc=SimpleDocTemplate(str(out),pagesize=A4,leftMargin=50,rightMargin=50,topMargin=42,bottomMargin=55,
    title='確認テスト作成 はじめての使い方',author='確認テスト自動作成')
doc.build(story,onFirstPage=footer,onLaterPages=footer)
print(out)
