import requests, io
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

THEMES = {
    "أزرق رسمي": ("1F4E79", RGBColor(31, 78, 121)),
    "أسود كلاسيكي": ("222222", RGBColor(34, 34, 34)),
    "أخضر أكاديمي": ("1E5631", RGBColor(30, 86, 49))
}

def search_sources(topic):
    try:
        res = requests.get("https://openalex.org", params={"search": topic, "per-page": 5}, timeout=10)
        if res.status_code == 200:
            items = [f"- {', '.join([a.get('author', {}).get('display_name', '') for a in i.get('authorships', [])[:2] if a.get('author', {}).get('display_name')]) or 'مؤلف غير معروف'} ({i.get('publication_year') or 'غير محدد'}). {i.get('title') or 'بدون عنوان'}." for i in res.json().get("results", [])]
            return "\n".join(items) if items else "اعتمد على المراجع الجامعية المبسطة."
    except Exception:
        pass
    return "اعتمد على المراجع الجامعية المبسطة."

def create_word_doc(title, s_name, u_name, c_name, sup_name, text, refs, lang, logo, theme):
    doc = Document()
    is_ar = (lang == "العربية")
    f_name = "Arial" if is_ar else "Times New Roman"
    hex_c, rgb_c = THEMES[theme]
    for sec in doc.sections:
        sec._sectPr.append(parse_xml(f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page"><w:top w:val="single" w:sz="12" w:space="24" w:color="{hex_c}"/><w:bottom w:val="single" w:sz="12" w:space="24" w:color="{hex_c}"/><w:left w:val="single" w:sz="12" w:space="24" w:color="{hex_c}"/><w:right w:val="single" w:sz="12" w:space="24" w:color="{hex_c}"/></w:pgBorders>'))
        sec.different_first_page_header_footer = True
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT if is_ar else WD_ALIGN_PARAGRAPH.LEFT
        hr = hp.add_run(f"الطالب: {s_name} | المادة: {c_name}" if c_name else f"الطالب: {s_name}")
        hr.font.name, hr.font.size, hr.font.color.rgb = f_name, Pt(9), RGBColor(100, 100, 100)
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fp.add_run("- ")
        r = fp.add_run()
        for tag in ('<w:fldChar %s w:fldCharType="begin"/>', '<w:instrText %s xml:space="preserve"> PAGE </w:instrText>', '<w:fldChar %s w:fldCharType="separate"/>', '<w:fldChar %s w:fldCharType="end"/>'):
            r._r.append(parse_xml(tag % nsdecls('w')))
        fp.add_run(" -")

    if logo:
        lp = doc.add_paragraph()
        lp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        lp.add_run().add_picture(logo, width=Inches(1.5))
    if u_name:
        up = doc.add_paragraph()
        up.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ru = up.add_run(u_name + "\n")
        ru.font.size, ru.bold, ru.font.color.rgb = Pt(16), True, rgb_c

    doc.add_paragraph("\n\n")
    doc.add_heading(title, level=0).alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph("\n\n")
    info = doc.add_paragraph()
    info.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ri = info.add_run(f"إعداد الطالب: {s_name}\n" + (f"المادة: {c_name}\n" if c_name else "") + (f"بإشراف: {sup_name}\n" if sup_name else ""))
    ri.font.size, ri.bold = Pt(14), True
    doc.add_page_break()

    toc = doc.add_heading("قائمة المحتويات (الفهرس)", level=1)
    if is_ar: toc.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for l in [x.strip() for x in text.split("\n") if x.strip().startswith(("## ", "### "))]:
        tp = doc.add_paragraph(("▪ " if l.startswith("## ") else "    - ") + l.lstrip("# ").replace("**", ""))
        if is_ar: tp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        for r in tp.runs: r.font.name, r.font.size, r.bold = f_name, Pt(12 if l.startswith("## ") else 11), l.startswith("## ")
    doc.add_page_break()

    for l in [x.strip() for x in text.split("\n") if x.strip()]:
        if l.startswith(("## ", "### ")):
            h = doc.add_heading(l.lstrip("# ").replace("**", ""), level=1 if l.startswith("## ") else 2)
            if is_ar: h.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        else:
            clean = ("• " + l[2:].strip()) if l.startswith(("- ", "* ")) else l
            p = doc.add_paragraph()
            if is_ar: p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.line_spacing = 1.5
            for idx, part in enumerate(clean.split("**")):
                if part:
                    r = p.add_run(part)
                    r.font.name, r.font.size, r.bold = f_name, Pt(12), (idx % 2 == 1)

    doc.add_page_break()
    rh = doc.add_heading("قائمة المصادر والمراجع (References)", level=1)
    if is_ar: rh.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for ref in [x.strip() for x in refs.split("\n") if x.strip()]:
        pr = doc.add_paragraph(ref)
        pr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        for r in pr.runs: r.font.name, r.font.size = "Times New Roman", Pt(11)

    bio = io.BytesIO()
    doc.save(bio)
    return bio.getvalue()
          
