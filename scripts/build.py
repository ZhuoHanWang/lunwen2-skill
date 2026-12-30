"""Export a plain thesis manuscript from Contents onward."""
from pathlib import Path
import sys
from docx import Document
from docx.shared import Cm, Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from win32com.client import DispatchEx

def element(tag, **attrs):
    e = OxmlElement("w:"+tag)
    for k,v in attrs.items():
        e.set(qn("w:"+k),str(v))
    return e

def run(p, text, size=14, bold=False):
    r=p.add_run(text)
    r.font.name="Times New Roman"
    r.font.size=Pt(size)
    r.bold=bold
    r._r.rPr.rFonts.set(qn("w:eastAsia"),"宋体")
    return r

def page(s, fmt):
    s.page_width,s.page_height=Cm(21),Cm(29.7)
    s.left_margin=s.right_margin=Cm(3.17)
    s.top_margin=s.bottom_margin=Cm(2.54)
    for old in s._sectPr.findall(qn("w:pgNumType")):
        s._sectPr.remove(old)
    s._sectPr.insert_element_before(element("pgNumType",fmt=fmt,start=1),"w:cols","w:docGrid")
    s.footer.is_linked_to_previous=False
    p=s.footer.paragraphs[0]
    p.alignment=1
    p._p.append(element("fldSimple",instr="PAGE"))

def para(d,align=3,indent=0):
    p=d.add_paragraph()
    p.alignment=align
    f=p.paragraph_format
    f.space_before=f.space_after=Pt(0)
    f.first_line_indent=Pt(indent)
    f.line_spacing=Pt(26)
    p._p.get_or_add_pPr().append(element("snapToGrid",val=0))
    return p

def build(src,out):
    lines=[x.strip() for x in src.read_text(encoding="utf-8-sig").splitlines() if x.strip()]
    labels=["Abstract:","Key words:","摘要：","关键词："]
    if len(lines)<7 or not lines[0].startswith("# ") or any(not lines[i+2].startswith(t) for i,t in enumerate(labels)):
        raise ValueError("检查题目、作者和四个摘要标签")
    if out.exists() or out.suffix.lower()!=".docx":
        raise ValueError("请选择新的 .docx 路径")
    d=Document()
    page(d.sections[0],"upperRoman")
    run(para(d,1),"Contents",16,True)
    toc=para(d)
    run(toc,"TOC_INSERT")
    page(d.add_section(),"decimal")
    run(para(d,1),lines[0][2:],16,True)
    run(para(d,1),lines[1])
    for t,x in zip(labels,lines[2:6]):
        p=para(d,3,28)
        run(p,t,14,True)
        run(p,x[len(t):])
    bib=False
    expected=[lines[0][2:]]+lines[1:6]
    for x in lines[6:]:
        if x.startswith(("## ","### ","#### ")):
            level=len(x.split()[0])-2
            x=x.split(" ",1)[1]
            bib=x=="Bibliography"
            p=para(d,1 if not level else 3,28 if level else 0)
            p.paragraph_format.keep_with_next=True
            p.paragraph_format.page_break_before=not level
            p._p.pPr.append(element("outlineLvl",val=level))
            run(p,x,14,level<2)
        elif bib:
            p=para(d,0,-30)
            p.paragraph_format.left_indent=Pt(30)
            run(p,x,12)
        elif x.startswith("> "):
            x=x[2:]
            p=para(d)
            f=p.paragraph_format
            f.left_indent=f.right_indent=Pt(2.57*12)
            f.space_before=f.space_after=Pt(26)
            run(p,x,12)
        else:
            run(para(d,3,28),x)
        expected.append(x)
    with out.open("xb") as stream:
        d.save(stream)
    word=DispatchEx("Word.Application")
    try:
        word.DisplayAlerts=0
        word.AutomationSecurity=3
        doc=word.Documents.Open(str(out),False,False,False)
        try:
            import pythoncom
            anchor=doc.Sections(2).Range.Paragraphs(3).Range
            anchor.Collapse(1)
            doc.TablesOfContents.MarkEntry(anchor,"Abstract",pythoncom.Missing,"C",1)
            place=doc.Paragraphs(2).Range
            place.End=place.End-1
            table=doc.TablesOfContents.Add(place,True,1,3,True,"C",True,True,"",True,True,True)
            table.Update()
            rng=table.Range
            rng.Font.Name="Times New Roman"
            rng.Font.Size=14
            rng.ParagraphFormat.LineSpacingRule=4
            rng.ParagraphFormat.LineSpacing=26
            doc.Repaginate()
            table.UpdatePageNumbers()
            if "Introduction" not in table.Range.Text or "Abstract" not in table.Range.Text:
                raise ValueError("目录缺少 Introduction 或 Abstract")
            body=doc.Sections(2).Range.Text
            for value in expected:
                pos=body.find(value)
                if pos<0:
                    raise ValueError("正文对照失败 "+value[:40])
                body=body[pos+len(value):]
            doc.Save()
            print("Verified",len(expected),"paragraphs,",doc.ComputeStatistics(2),"pages")
        finally:
            doc.Close(0)
    finally:
        word.Quit()

if __name__=="__main__":
    build(*(Path(x).resolve() for x in sys.argv[1:]))
