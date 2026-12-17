import streamlit as st
import requests
from google import genai
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
import io

st.set_page_config(page_title="منصة إعداد التقارير الأكاديمية", page_icon="🎓", layout="centered")
st.markdown("<style>#MainMenu {visibility: hidden;} header {visibility: hidden;} .dev-footer {text-align: center; color: #888; font-size: 14px; margin-top: 30px; padding-top: 10px; border-top: 1px solid #eee; font-weight: bold;}</style>", unsafe_allow_html=True)

APP_PASSWORD = st.secrets.get("APP_PASSWORD", "2026")
if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

if not st.session_state.authenticated:
    st.title("🔒 بوابة الطلاب - تسجيل الدخول")
    pwd = st.text_input("رمز الوصول (Password)", type="password")
    if st.button("دخول", use_container_width=True):
        if pwd == APP_PASSWORD:
            st.session_state.authenticated = True
            st.rerun()
        else:
            st.error("رمز الوصول غير صحيح!")
    st.markdown('<div class="dev-footer">Dev : muntazer ali</div>', unsafe_allow_html=True)
    st.stop()

if "report_count" not in st.session_state:
    st.session_state.report_count = 0
if "suggested_topics" not in st.session_state:
    st.session_state.suggested_topics = ""

THEMES = {
    "أزرق رسمي (Official Blue)": ("1F4E79", RGBColor(31, 78, 121)),
    "أسود كلاسيكي (Classic Black)": ("222222", RGBColor(34, 34, 34)),
    "أخضر أكاديمي (Academic Green)": ("1E5631", RGBColor(30, 86, 49))
}

def style_document(doc, student_name, course_name, is_arabic, hex_color):
    for section in doc.sections:
        sectPr = section._sectPr
        pgBorders = parse_xml(f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page"><w:top w:val="single" w:sz="12" w:space="24" w:color="{hex_color}"/><w:bottom w:val="single" w:sz="12" w:space="24" w:color="{hex_color}"/><w:left w:val="single" w:sz="12" w:space="24" w:color="{hex_color}"/><w:right w:val="single" w:sz="12" w:space="24" w:color="{hex_color}"/></w:pgBorders>')
        sectPr.append(pgBorders)
        section.different_first_page_header_footer = True
        hp = section.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT if is_arabic else WD_ALIGN_PARAGRAPH.LEFT
        h_text = f"الطالب: {student_name}  |  المادة: {course_name}" if course_name else f"الطالب: {student_name}"
        hr = hp.add_run(h_text)
        hr.font.name = "Arial" if is_arabic else "Times New Roman"
        hr.font.size = Pt(9)
        hr.font.color.rgb = RGBColor(100, 100, 100)
        fp = section.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fp.add_run("- ")
        run = fp.add_run()
        run._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w')))
        run._r.append(parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls('w')))
        run._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w')))
        run._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w')))
        fp.add_run(" -")

def search_sources(topic, limit=5):
    try:
        res = requests.get("https://openalex.org", params={"search": topic, "per-page": limit}, timeout=10)
        if res.status_code == 200:
            items = []
            for item in res.json().get("results", []):
                t = item.get("title") or "بدون عنوان"
                y = item.get("publication_year") or "غير محدد"
                auths = [a.get("author", {}).get("display_name", "") for a in item.get("authorships", [])[:2]]
                a_str = ", ".join([a for a in auths if a]) or "مؤلف غير معروف"
                items.append(f"- {a_str} ({y}). {t}.")
            return "\n".join(items) if items else "اعتمد على المراجع الجامعية المبسطة."
    except Exception:
        pass
    return "اعتمد على المراجع الجامعية المبسطة."

def create_word_doc(title, student_name, university_name, course_name, supervisor_name, content_text, references_text, lang, logo_file, theme_name):
    doc = Document()
    is_arabic = (lang == "العربية")
    font_name = "Arial" if is_arabic else "Times New Roman"
    hex_color, rgb_color = THEMES[theme_name]
    style_document(doc, student_name, course_name, is_arabic, hex_color)

    if logo_file is not None:
        lp = doc.add_paragraph()
        lp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        lp.add_run().add_picture(logo_file, width=Inches(1.5))

    if university_name:
        up = doc.add_paragraph()
        up.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ru = up.add_run(university_name + "\n")
        ru.font.size = Pt(16)
        ru.bold = True
        ru.font.color.rgb = rgb_color

    doc.add_paragraph("\n\n")
    h0 = doc.add_heading(title, level=0)
    h0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph("\n\n")

    info = doc.add_paragraph()
    info.alignment = WD_ALIGN_PARAGRAPH.CENTER
    details = f"إعداد الطالب: {student_name}\n" + (f"المادة الدراسية: {course_name}\n" if course_name else "") + (f"بإشراف: {supervisor_name}\n" if supervisor_name else "")
    ri = info.add_run(details)
    ri.font.size = Pt(14)
    ri.bold = True
    doc.add_page_break()

    # صفحة الفهرس (قائمة المحتويات)
    toc_title = doc.add_heading("قائمة المحتويات (الفهرس)", level=1)
    if is_arabic:
        toc_title.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for line in content_text.split("\n"):
        line = line.strip()
        if line.startswith("## "):
            tp = doc.add_paragraph("▪ " + line.replace("## ", "").replace("**", ""))
            if is_arabic:
                tp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            for r in tp.runs:
                r.font.name = font_name
                r.font.size = Pt(12)
                r.bold = True
        elif line.startswith("### "):
            tp = doc.add_paragraph("    - " + line.replace("### ", "").replace("**", ""))
            if is_arabic:
                tp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            for r in tp.runs:
                r.font.name = font_name
                r.font.size = Pt(11)
    doc.add_page_break()

    # محتوى التقرير
    for line in content_text.split("\n"):
        line = line.strip()
        if not line:
            continue
        if line.startswith("## "):
            h = doc.add_heading(line.replace("## ", "").replace("**", ""), level=1)
            if is_arabic:
                h.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        elif line.startswith("### "):
            h = doc.add_heading(line.replace("### ", "").replace("**", ""), level=2)
            if is_arabic:
                h.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        else:
            clean = ("• " + line[2:].strip()) if line.startswith(("- ", "* ")) else line
            p = doc.add_paragraph()
            if is_arabic:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.line_spacing = 1.5
            for idx, part in enumerate(clean.split("**")):
                if part:
                    r = p.add_run(part)
                    r.font.name = font_name
                    r.font.size = Pt(12)
                    if idx % 2 == 1:
                        r.bold = True

    doc.add_page_break()
    rh = doc.add_heading("قائمة المصادر والمراجع (References)", level=1)
    if is_arabic:
        rh.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for ref in references_text.split("\n"):
        if ref.strip():
            pr = doc.add_paragraph(ref)
            pr.alignment = WD_ALIGN_PARAGRAPH.LEFT
            for r in pr.runs:
                r.font.name = "Times New Roman"
                r.font.size = Pt(11)

    bio = io.BytesIO()
    doc.save(bio)
    return bio.getvalue()

st.title("🎓 المنصة الأكاديمية لإعداد التقارير")
st.caption(f"Dev : muntazer ali  |  التقارير المنجزة: {st.session_state.report_count}")
st.divider()

# أداة اقتراح العناوين للطلاب المحتارين
with st.expander("💡 محتار بعنوان التقرير؟ اضغط هنا لاقتراح 5 عناوين لمادتك"):
    sub_input = st.text_input("اكتب اسم المادة الدراسية هنا:", placeholder="مثال: مبادئ الاقتصاد / حقوق الإنسان")
    if st.button("اقترح لي عناوين تقارير"):
        if sub_input.strip() and "GEMINI_API_KEY" in st.secrets:
            with st.spinner("جاري اقتراح عناوين سهلة ومناسبة للمرحلة الأولى..."):
                try:
                    c_sug = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
                    r_sug = c_sug.models.generate_content(model="gemini-3.5-flash-lite", contents=f"اقترح 5 عناوين تقارير جامعية سهلة وواضحة ومناسبة لطلاب المرحلة الأولى في مادة '{sub_input}'. اكتب العناوين فقط مرقمة من 1 إلى 5.")
                    st.session_state.suggested_topics = r_sug.text
                except Exception as e:
                    st.error(f"خطأ: {e}")
    if st.session_state.suggested_topics:
        st.info(st.session_state.suggested_topics)

with st.form("pro_report_form"):
    st.subheader("1. بيانات الغلاف والترويسة")
    c1, c2 = st.columns(2)
    student_name = c1.text_input("اسم الطالب الثلاثي", placeholder="أحمد محمد علي")
    university_name = c1.text_input("اسم الجامعة / الكلية", placeholder="جامعة بغداد - كلية الهندسة")
    course_name = c2.text_input("اسم المادة الدراسية", placeholder="مبادئ الحاسوب")
    supervisor_name = c2.text_input("اسم أستاذ المادة (اختياري)", placeholder="د. سارة محمود")
    logo_file = st.file_uploader("رفع شعار الجامعة للغلاف (اختياري)", type=["png", "jpg", "jpeg"])

    st.subheader("2. تفاصيل البحث والتصميم")
    topic = st.text_input("عنوان التقرير أو موضوع البحث *")
    c3, c4, c5 = st.columns(3)
    language = c3.selectbox("لغة التقرير", ["العربية", "الإنجليزية (English)"])
    study_level = c4.selectbox("المستوى الدراسي", ["مرحلة أولى (مبسط وواضح)", "مرحلة متوسطة", "مرحلة متقدمة"])
