import streamlit as st
import requests
from google import genai
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import io

# إعدادات الصفحة لتبدو كمنصة خدمات أكاديمية تقليدية
st.set_page_config(page_title="منصة إعداد التقارير الأكاديمية", page_icon="📄", layout="centered")

# إخفاء قوائم Streamlit الافتراضية لإعطاء مظهر موقع مستقل
hide_st_style = """
            <style>
            #MainMenu {visibility: hidden;}
            footer {visibility: hidden;}
            header {visibility: hidden;}
            </style>
            """
st.markdown(hide_st_style, unsafe_allow_html=True)

st.title("📄 بوابة إعداد وتنسيق التقارير الجامعية")
st.write("يرجى ملء البيانات أدناه بدقة ليقوم النظام بالبحث في المصادر الأكاديمية وتجهيز ملف التقرير بصيغة Word.")
st.divider()

# دالة البحث في المصادر الأكاديمية العالمية (OpenAlex API)
def search_academic_sources(topic, limit=4):
    url = "https://api.openalex.org/works"
    params = {
        "search": topic,
        "per-page": limit
    }
    try:
        response = requests.get(url, params=params, timeout=10)
        if response.status_code == 200:
            data = response.json()
            sources = []
            for item in data.get("results", []):
                title = item.get("title") or "بدون عنوان"
                year = item.get("publication_year") or "غير محدد"
                authors = [a.get("author", {}).get("display_name", "") for a in item.get("authorships", [])[:2]]
                authors_str = ", ".join([a for a in authors if a]) if authors else "مؤلف غير معروف"
                sources.append(f"- {authors_str} ({year}). {title}.")
            return "\n".join(sources) if sources else "لم يتم العثور على مصادر مباشرة، اعتمد على المعرفة الأكاديمية العامة."
    except Exception:
        return "تعذر الاتصال بقاعدة المصادر حالياً."
    return "لم يتم العثور على مصادر."

# دالة إنشاء ملف Word منسق
def create_word_doc(title, student_name, course_name, content_text, references_text, lang):
    doc = Document()
    
    # ضبط اتجاه النص حسب اللغة
    is_arabic = (lang == "العربية")
    
    # صفحة الغلاف البسيطة
    header = doc.add_heading(title, level=0)
    header.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    info = doc.add_paragraph()
    info.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_info = info.add_run(f"\nإعداد الطالب: {student_name}\nالمادة الدراسية: {course_name}\n")
    run_info.font.size = Pt(14)
    run_info.bold = True
    
    doc.add_page_break()
    
    # محتوى التقرير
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
            for run in p.runs:
                run.font.name = 'Arial' if is_arabic else 'Times New Roman'
                run.font.size = Pt(12)

    # إضافة صفحة المصادر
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

    # حفظ الملف في الذاكرة للتحميل المباشر
    bio = io.BytesIO()
    doc.save(bio)
    return bio.getvalue()

# تصميم الواجهة بنظام الفورما (Form)
with st.form("report_form"):
    col1, col2 = st.columns(2)
    with col1:
        student_name = st.text_input("اسم الطالب (اختياري للغلاف)", placeholder="أحمد محمد")
        language = st.selectbox("لغة التقرير", ["العربية", "الإنجليزية (English)"])
    with col2:
        course_name = st.text_input("اسم المادة / التخصص", placeholder="مبادئ الإدارة / علوم الحاسوب")
        citation_style = st.selectbox("نظام التوثيق المطلوب", ["APA", "IEEE", "MLA", "Harvard"])
        
    topic = st.text_input("عنوان التقرير أو موضوع البحث *", placeholder="مثال: تأثير الذكاء الاصطناعي على الأمن السيبراني")
    pages_count = st.slider("عدد الصفحات التقريبي", min_value=2, max_value=15, value=5)
    notes = st.text_area("تعليمات إضافية من الدكتور (اختياري)", placeholder="اكتب أي محاور محددة يجب التركيز عليها...")
    
    submitted = st.form_submit_button("توليد التقرير وتجهيز الملف", use_container_width=True)

# معالجة الطلب عند الضغط على الزر
if submitted:
    if not topic.strip():
        st.error("يرجى إدخال عنوان التقرير أولاً.")
    else:
        if "GEMINI_API_KEY" not in st.secrets:
            st.error("خطأ في إعدادات الخادم: مفتاح API غير مضاف في Secrets.")
        else:
            with st.spinner("جاري البحث في قواعد البيانات الأكاديمية وصياغة التقرير وتنسيقه..."):
                try:
                    # 1. جلب المصادر الحقيقية
                    sources = search_academic_sources(topic.strip())
                    
                    # 2. إعداد الذكاء الاصطناعي لصياغة أكاديمية طبيعية
                    client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
                    
                    prompt = f"""
                    أنت باحث أكاديمي محترف. اكتب تقريراً جامعياً متكاملاً باللغة {language} حول الموضوع التالي: "{topic}".
                    المادة الدراسية: {course_name if course_name else "عام"}.
                    الطول المطلوب: ما يعادل {pages_count} صفحات (اكتب بتفصيل وعمق أكاديمي).
                    تعليمات إضافية: {notes if notes else "لا يوجد"}.
                    
                    استند في معلوماتك واستشهد داخل النص بنظام ({citation_style}) باستخدام هذه المصادر الحقيقية:
                    {sources}
                    
                    قواعد صارمة للأسلوب والتنسيق:
                    1. اكتب بأسلوب بشري أكاديمي رصين، وتجنب تماماً الكليشيهات والمقدمات الروبوتية المعتادة.
                    2. قسم التقرير إلى عناوين رئيسية باستخدام (## ) وعناوين فرعية باستخدام (### ).
                    3. ابدأ بمقدمة أكاديمية، ثم محاور الموضوع بالتفصيل، ثم خاتمة وتوصيات.
                    4. لا تكتب قائمة المراجع في النهاية لأن النظام سيضيفها تلقائياً.
                    """
                    
                    response = client.models.generate_content(
                        model='gemini-3.5-flash-lite',
                        contents=prompt,
                    )
                    
                    report_text = response.text or "لم يتم توليد نص."
                    
                    # 3. إنشاء ملف Word
                    docx_bytes = create_word_doc(
                        title=topic.strip(),
                        student_name=student_name.strip() if student_name.strip() else "غير محدد",
                        course_name=course_name.strip() if course_name.strip() else "عام",
                        content_text=report_text,
                        references_text=sources,
                        lang=language
                    )
                    
                    st.success("تم إعداد التقرير وتنسيقه بنجاح!")
                    
                    # تنظيف اسم الملف لتجنب أي رموز غير صالحة
                    safe_filename = "".join([c for c in topic[:20] if c.isalnum() or c in (' ', '_', '-')]).strip() or "University_Report"
                    
                    # زر التحميل
                    st.download_button(
                        label="📥 تحميل التقرير بصيغة Word (.docx)",
                        data=docx_bytes,
                        file_name=f"Report_{safe_filename}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True
                    )
                    
                except Exception as e:
                    st.error(f"حدث خطأ أثناء المعالجة: {str(e)}")
              
