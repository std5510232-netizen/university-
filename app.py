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
st.markdown("<style>#MainMenu {visibility: hidden;} footer {visibility: hidden;} header {visibility: hidden;}</style>", unsafe_allow_html=True)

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

def style_document(doc, student_name, course_name, is_arabic):
    for section in doc.sections:
        sectPr = section._sectPr
        pgBorders = parse_xml(f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page"><w:top w:val="single" w:sz="12" w:space="24" w:color="1F4E79"/><w:bottom w:val="single" w:sz="12" w:space="24" w:color="1F4E79"/><w:left w:val="single" w:sz="12" w:space="24" w:color="1F4E79"/><w:right w:val="single" w:sz="12" w:space="24" w:color="1F4E79"/></w:pgBorders>')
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

def create_word_doc(title, student_name, university_name, course_name, supervisor_name, content_text, references_text, lang, logo_file):
    doc = Document()
    is_arabic = (lang == "العربية")
    font_name = "Arial" if is_arabic else "Times New Roman"
    style_document(doc, student_name, course_name, is_arabic)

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
        ru.font.color.rgb = RGBColor(31, 78, 121)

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
st.caption(f"عدد التقارير المنجزة في هذه الجلسة: {st.session_state.report_count}")
st.divider()

with st.form("pro_report_form"):
    st.subheader("1. بيانات الغلاف والترويسة")
    c1, c2 = st.columns(2)
    student_name = c1.text_input("اسم الطالب الثلاثي", placeholder="أحمد محمد علي")
    university_name = c1.text_input("اسم الجامعة / الكلية", placeholder="جامعة بغداد - كلية الهندسة")
    course_name = c2.text_input("اسم المادة الدراسية", placeholder="مبادئ الحاسوب")
    supervisor_name = c2.text_input("اسم أستاذ المادة (اختياري)", placeholder="د. سارة محمود")
    logo_file = st.file_uploader("رفع شعار الجامعة للغلاف (اختياري)", type=["png", "jpg", "jpeg"])

    st.subheader("2. تفاصيل البحث والمستوى الدراسي")
    topic = st.text_input("عنوان التقرير أو موضوع البحث *")
    c3, c4, c5 = st.columns(3)
    language = c3.selectbox("لغة التقرير", ["العربية", "الإنجليزية (English)"])
    study_level = c4.selectbox("المستوى الدراسي", ["مرحلة أولى (مبسط وواضح)", "مرحلة متوسطة", "مرحلة متقدمة"])
    pages_count = c5.number_input("عدد الصفحات", min_value=2, max_value=15, value=4)
    citation_style = st.selectbox("نظام التوثيق", ["APA", "IEEE", "MLA", "Harvard"])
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
                sources = search_sources(topic.strip())
                client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
                prompt = f"اكتب تقريراً جامعياً باللغة {language} حول: '{topic}'. المادة: {course_name}. المستوى: {study_level}. الطول: {pages_count} صفحات ({pages_count * 320} كلمة). تعليمات: {notes}. استشهد بنظام ({citation_style}) من المصادر:\n{sources}\nالقواعد: 1) أسلوب طالب جامعي طبيعي ومفهوم يناسب المستوى وتجنب المصطلحات الفلسفية المعقدة. 2) استخدم (## ) للعناوين الرئيسية و (### ) للفرعية. 3) أضف بعد كل محور فقرة (### مثال تطبيقي من الواقع). 4) اختم كل محور بنقاط مرقمة (1. 2. 3.) مع وضع الكلمات المهمة بين نجمتين **هكذا**. 5) أضف قبل الخاتمة قسماً بعنوان (## شرح المصطلحات الصعبة) يوضح معنى المصطلحات بسطر واحد. 6) لا تكتب قائمة المراجع في النهاية."
                res = client.models.generate_content(model="gemini-3.5-flash-lite", contents=prompt)
                docx_bytes = create_word_doc(topic.strip(), student_name.strip() or "غير محدد", university_name.strip(), course_name.strip(), supervisor_name.strip(), res.text or "", sources, language, logo_file)
                st.session_state.report_count += 1
                st.success("✅ تم تجهيز التقرير الجامعي بالتنسيق الكامل!")
                safe_name = "".join([c for c in topic[:20] if c.isalnum() or c in (" ", "_", "-")]).strip() or "Report"
                st.download_button("📥 تحميل ملف التقرير (Word .docx)", data=docx_bytes, file_name=f"{safe_name}.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)
            except Exception as e:
                st.error(f"حدث خطأ أثناء المعالجة: {str(e)}")
