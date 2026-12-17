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

hide_st_style = "<style>#MainMenu {visibility: hidden;} footer {visibility: hidden;} header {visibility: hidden;}</style>"
st.markdown(hide_st_style, unsafe_allow_html=True)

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
    st.stop()

if "report_count" not in st.session_state:
    st.session_state.report_count = 0

def add_page_border(doc):
    for section in doc.sections:
        sectPr = section._sectPr
        pgBorders = parse_xml(f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page"><w:top w:val="single" w:sz="12" w:space="24" w:color="1F4E79"/><w:bottom w:val="single" w:sz="12" w:space="24" w:color="1F4E79"/><w:left w:val="single" w:sz="12" w:space="24" w:color="1F4E79"/><w:right w:val="single" w:sz="12" w:space="24" w:color="1F4E79"/></w:pgBorders>')
        sectPr.append(pgBorders)

def add_page_number(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls('w'))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)

def configure_footer(doc):
    for section in doc.sections:
        p = section.footer.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run("- ")
        add_page_number(p.add_run())
        p.add_run(" -")

def search_academic_sources(topic, limit=6):
    url = "https://openalex.org"
    params = {"search": topic, "per-page": limit}
    try:
        response = requests.get(url, params=params, timeout=10)
        if response.status_code == 200:
            sources = []
            for item in response.json().get("results", []):
                title = item.get("title") or "بدون عنوان"
                year = item.get("publication_year") or "غير محدد"
                authors = [a.get("author", {}).get("display_name", "") for a in item.get("authorships", [])[:2]]
                authors_str = ", ".join([a for a in authors if a]) or "مؤلف غير معروف"
                sources.append(f"- {authors_str} ({year}). {title}.")
            return "\n".join(sources) if sources else "اعتمد على المراجع الأكاديمية الرصينة."
    except Exception:
        pass
    return "اعتمد على المراجع الأكاديمية الرصينة."

def create_word_doc(title, student_name, university_name, course_name, supervisor_name, content_text, references_text, lang, logo_file):
    doc = Document()
    is_arabic = (lang == "العربية")
    add_page_border(doc)
    configure_footer(doc)
    
    if logo_file is not None:
        logo_p = doc.add_paragraph()
        logo_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        logo_p.add_run().add_picture(logo_file, width=Inches(1.5))
    
    if university_name:
        uni_p = doc.add_paragraph()
        uni_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_uni = uni_p.add_run(university_name + "\n")
        r_uni.font.size = Pt(16)
        r_uni.bold = True
        r_uni.font.color.rgb = RGBColor(31, 78, 121)

    doc.add_paragraph("\n\n")
    header = doc.add_heading(title, level=0)
    header.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph("\n\n")
    
    info = doc.add_paragraph()
    info.alignment = WD_ALIGN_PARAGRAPH.CENTER
    details = f"إعداد الطالب: {student_name}\n"
    if course_name:
        details += f"المادة الدراسية: {course_name}\n"
    if supervisor_name:
        details += f"بإشراف: {supervisor_name}\n"
    run_info = info.add_run(details)
    run_info.font.size = Pt(14)
    run_info.bold = True
    doc.add_page_break()
    
    for line in content_text.split('\n'):
        line = line.strip()
        if not line:
            continue
        if line.startswith('## '):
            h = doc.add_heading(line.replace('## ', ''), level=1)
            if is_arabic:
                h.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        elif line.startswith('### '):
            h = doc.add_heading(line.replace('### ', ''), level=2)
            if is_arabic:
                h.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        else:
            p = doc.add_paragraph(line.replace('**', ''))
            if is_arabic:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.line_spacing = 1.5
            for run in p.runs:
                run.font.name = 'Arial' if is_arabic else 'Times New Roman'
                run.font.size = Pt(12)

    doc.add_page_break()
    ref_heading = doc.add_heading("قائمة المصادر والمراجع (References)", level=1)
    if is_arabic:
        ref_heading.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for ref in references_text.split('\n'):
        if ref.strip():
            p_ref = doc.add_paragraph(ref)
            p_ref.alignment = WD_ALIGN_PARAGRAPH.LEFT
            for run in p_ref.runs:
                run.font.name = 'Times New Roman'
                run.font.size = Pt(11)

    bio = io.BytesIO()
    doc.save(bio)
    return bio.getvalue()

st.title("🎓 المنصة الأكاديمية لإعداد التقارير")
st.caption(f"عدد التقارير المنجزة في هذه الجلسة: {st.session_state.report_count}")
st.divider()

with st.form("pro_report_form"):
    st.subheader("1. بيانات الغلاف والطالب")
    col1, col2 = st.columns(2)
    with col1:
        student_name = st.text_input("اسم الطالب الثلاثي", placeholder="أحمد محمد علي")
        university_name = st.text_input("اسم الجامعة / الكلية", placeholder="جامعة بغداد - كلية الهندسة")
    with col2:
        course_name = st.text_input("اسم المادة الدراسية", placeholder="نظم المعلومات الإدارية")
        supervisor_name = st.text_input("اسم أستاذ المادة (اختياري)", placeholder="د. سارة محمود")
    logo_file = st.file_uploader("رفع شعار الجامعة للغلاف (اختياري)", type=["png", "jpg", "jpeg"])
    
    st.subheader("2. تفاصيل البحث والتنسيق")
    topic = st.text_input("عنوان التقرير أو موضوع البحث *")
    col3, col4, col5 = st.columns(3)
    with col3:
        language = st.selectbox("لغة التقرير", ["العربية", "الإنجليزية (English)"])
    with col4:
        citation_style = st.selectbox("نظام التوثيق", ["APA", "IEEE", "MLA", "Harvard"])
    with col5:
        pages_count = st.number_input("عدد الصفحات", min_value=2, max_value=20, value=5)
    notes = st.text_area("محاور إضافية أو تعليمات خاصة (اختياري)")
    submitted = st.form_submit_button("إنشاء وتنسيق التقرير الجامعي الآن", use_container_width=True)

if submitted:
    if not topic.strip():
        st.error("يرجى كتابة عنوان التقرير أولاً.")
    elif "GEMINI_API_KEY" not in st.secrets:
        st.error("خطأ: مفتاح GEMINI_API_KEY غير موجود في Secrets.")
    else:
        with st.spinner("جاري البحث وصياغة التقرير وتنسيقه..."):
            try:
                sources = search_academic_sources(topic.strip())
                client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
                prompt = f"اكتب بحثاً جامعياً رصيناً باللغة {language} حول: '{topic}'. المادة: {course_name}. الطول: {pages_count} صفحات ({pages_count * 350} كلمة) بتفصيل عميق بدون اختصار. تعليمات: {notes}. استشهد بنظام ({citation_style}) من هذه المصادر:\n{sources}\nاكتب بأسلوب بشري أكاديمي وتجنب العبارات المحفوظة. استخدم (## ) للعناوين الرئيسية و (### ) للفرعية. لا تكتب قائمة المراجع في النهاية."
                response = client.models.generate_content(model='gemini-3.5-flash-lite', contents=prompt)
                docx_bytes = create_word_doc(topic.strip(), student_name.strip() or "غير محدد", university_name.strip(), course_name.strip(), supervisor_name.strip(), response.text or "", sources, language, logo_file)
                st.session_state.report_count += 1
                st.success("✅ تم تجهيز التقرير الجامعي بالتنسيق الكامل!")
                safe_name = "".join([c for c in topic[:20] if c.isalnum() or c in (' ', '_', '-')]).strip() or "Report"
                st.download_button("📥 تحميل ملف التقرير (Word .docx)", data=docx_bytes, file_name=f"{safe_name}.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)
            except Exception as e:
                st.error(f"حدث خطأ أثناء المعالجة: {str(e)}")
                     
