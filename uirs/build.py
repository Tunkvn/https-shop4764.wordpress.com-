import sys, subprocess, re
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
src, out, toc = sys.argv[1], sys.argv[2], sys.argv[3]
md=open(src,encoding='utf-8').read().replace('@@TOC@@', open(toc,encoding='utf-8').read())
open('_tmp.md','w',encoding='utf-8').write(md)
subprocess.run(['pandoc','_tmp.md','-f','markdown+pipe_tables-auto_identifiers','-o',out],check=True)
d=Document(out)
for s in d.sections:
    s.left_margin=Cm(3); s.right_margin=Cm(1.5); s.top_margin=Cm(2); s.bottom_margin=Cm(2)
    s.different_first_page_header_footer=True
    p=s.footer.paragraphs[0]; p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=p.add_run()
    for t,v in (('begin',None),(None,'PAGE'),('end',None)):
        if t: e=OxmlElement('w:fldChar'); e.set(qn('w:fldCharType'),t)
        else: e=OxmlElement('w:instrText'); e.set(qn('xml:space'),'preserve'); e.text=v
        r._r.append(e)
def font(rpr,size=None,bold=None):
    rf=rpr.find(qn('w:rFonts'))
    if rf is None: rf=OxmlElement('w:rFonts'); rpr.insert(0,rf)
    for a in ('w:ascii','w:hAnsi','w:cs','w:eastAsia'): rf.set(qn(a),'Times New Roman')
    for a in list(rf.attrib):
        if 'Theme' in a or 'theme' in a: del rf.attrib[a]
font(d.styles.element.find(qn('w:docDefaults')).find(qn('w:rPrDefault')).find(qn('w:rPr')))
for st in d.styles:
    try:
        font(st.element.get_or_add_rPr())
        st.font.color.rgb=RGBColor(0,0,0)
    except Exception: pass
S={st.name:st for st in d.styles}
for p in d.paragraphs: S.setdefault(p.style.name,p.style)
for name in ('Normal','Body Text','First Paragraph','Compact'):
    try:
        st=S[name]; st.font.size=Pt(14)
        pf=st.paragraph_format; pf.line_spacing=1.5; pf.space_after=Pt(0); pf.space_before=Pt(0)
        if name!='Compact': pf.first_line_indent=Cm(1.25); pf.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
    except KeyError: pass
for name,sz,al in (('Heading 1',14,WD_ALIGN_PARAGRAPH.CENTER),('Heading 2',14,WD_ALIGN_PARAGRAPH.LEFT)):
    st=S[name]; st.font.size=Pt(sz); st.font.bold=True; st.font.italic=False
    pf=st.paragraph_format; pf.alignment=al; pf.space_before=Pt(12); pf.space_after=Pt(12); pf.line_spacing=1.5
    if name=='Heading 2': pf.first_line_indent=Cm(1.25)
# page break before every Heading 1 except first-level within appendices already broken
first=True
for p in d.paragraphs:
    sn=p.style.name
    if sn=='Heading 1':
        if not p.text.startswith('ПРИЛОЖЕНИЕ'):
            p.paragraph_format.page_break_before=True
    if sn in ('TitleCenter','TitleBig','TitleRight','TitleGap'):
        pf=p.paragraph_format; pf.first_line_indent=Cm(0); pf.line_spacing=1.5
        pf.alignment={'TitleRight':WD_ALIGN_PARAGRAPH.RIGHT}.get(sn,WD_ALIGN_PARAGRAPH.CENTER)
        for r in p.runs:
            r.font.size=Pt(16 if sn=='TitleBig' else 14); r.font.name='Times New Roman'
            if sn=='TitleBig': r.bold=True
        if sn=='TitleGap': pf.space_after=Pt(36)
    if sn=='TocLine':
        pf=p.paragraph_format; pf.first_line_indent=Cm(0); pf.line_spacing=1.5; pf.alignment=WD_ALIGN_PARAGRAPH.LEFT
        tabs=pf.tab_stops; from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
        tabs.add_tab_stop(Cm(16.5),WD_TAB_ALIGNMENT.RIGHT,WD_TAB_LEADER.DOTS)
        import re as _re
        m=_re.match(r'^(.*\S)\s+(\d+)$',p.text)
        if m:
            for r in list(p.runs): r._r.getparent().remove(r._r)
            r=p.add_run(m.group(1)); r.font.size=Pt(14)
            r=p.add_run('\t'+m.group(2)); r.font.size=Pt(14)
# list items: no first-line indent
for p in d.paragraphs:
    if p._p.pPr is not None and p._p.pPr.find(qn('w:numPr')) is not None:
        p.paragraph_format.first_line_indent=Cm(0)
for t in d.tables:
    b=OxmlElement('w:tblBorders')
    for e in ('top','left','bottom','right','insideH','insideV'):
        x=OxmlElement(f'w:{e}'); x.set(qn('w:val'),'single'); x.set(qn('w:sz'),'4'); x.set(qn('w:color'),'000000'); b.append(x)
    t._tbl.tblPr.append(b)
    for i,row in enumerate(t.rows):
        for c in row.cells:
            for p in c.paragraphs:
                p.paragraph_format.first_line_indent=Cm(0); p.paragraph_format.line_spacing=1.0
                p.paragraph_format.alignment=WD_ALIGN_PARAGRAPH.LEFT
                for r in p.runs:
                    r.font.size=Pt(12)
                    if i==0: r.bold=True
# table captions: no indent
for p in d.paragraphs:
    if p.text.startswith('Таблица '): p.paragraph_format.first_line_indent=Cm(0); p.paragraph_format.keep_with_next=True
d.save(out)
