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
st.markdown("<style>#MainMenu, header {visibility: hidden;} .dev-footer {text-align: center; color: #888; font-size: 14px; margin-top: 25px; padding-top: 10px; border-top: 1px solid #eee; font-weight: bold;}</style>", unsafe_allow_html=True)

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

st.session_state.setdefault("report_count", 0)
st.session_state.setdefault("suggested_topics", "")

THEMES = {"أزرق رسمي": ("1F4E79", RGBColor(31, 78, 121)), "أسود كلاسيكي": ("222222", RGBColor(34, 34, 34)), "أخضر أكاديمي": ("1E5631", RGBColor(30, 86, 49))}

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
    h0 = doc.add_heading(title, level=0)
    h0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph("\n\n")
    info = doc.add_paragraph()
    info.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ri = info.add_run(f"إعداد الطالب: {s_name}\n" + (f"المادة: {c_name}\n" if c_name else "") + (f"بإشراف: {sup_name}\n" if sup_name else ""))
    ri.font.size, ri.bold = Pt(14), True
    doc.add_page_break()

    toc = doc.add_heading("قائمة المحتويات (الفهرس)", level=1)
    if is_ar:
        toc.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for line in text.split("\n"):
        l = line.strip()
        if l.startswith(("## ", "### ")):
            tp = doc.add_paragraph(("▪ " if l.startswith("## ") else "    - ") + l.lstrip("# ").replace("**", ""))
            if is_ar:
                tp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            for r in tp.runs:
                r.font.name, r.font.size, r.bold = f_name, Pt(12 if l.startswith("## ") else 11), l.startswith("## ")
    doc.add_page_break()

    for line in text.split("\n"):
        l = line.strip()
        if not l:
            continue
        if l.startswith(("## ", "### ")):
            h = doc.add_heading(l.lstrip("# ").replace("**", ""), level=1 if l.startswith("## ") else 2)
            if is_ar:
                h.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        else:
            clean = ("• " + l[2:].strip()) if l.startswith(("- ", "* ")) else l
            p = doc.add_paragraph()
            if is_ar:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.line_spacing = 1.5
            for idx, part in enumerate(clean.split("**")):
                if part:
                    r = p.add_run(part)
                    r.font.name, r.font.size, r.bold = f_name, Pt(12), (idx % 2 == 1)

    doc.add_page_break()
    rh = doc.add_heading("قائمة المصادر والمراجع (References)", level=1)
    if is_ar:
        rh.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for ref in refs.split("\n"):
        if ref.strip():
            pr = doc.add_paragraph(ref)
            pr.alignment = WD_ALIGN_PARAGRAPH.LEFT
            for r in pr.runs:
                r.font.name, r.font.size = "Times New Roman", Pt(11)

    bio = io.BytesIO()
    doc.save(bio)
    return bio.getvalue()

st.title("🎓 المنصة الأكاديمية لإعداد التقارير")
st.caption(f"Dev : muntazer ali  |  التقارير المنجزة: {st.session_state.report_count}")
st.divider()

with st.expander("💡 محتار بعنوان التقرير؟ اضغط هنا لاقتراح 5 عناوين لمادتك"):
    sub_in = st.text_input("اكتب اسم المادة الدراسية:", placeholder="مثال: دوائر كهربائية / مبادئ الاقتصاد")
    if st.button("اقترح لي عناوين تقارير"):
        if sub_in.strip() and "GEMINI_API_KEY" in st.secrets:
            with st.spinner("جاري اقتراح عناوين مناسبة للمرحلة الأولى..."):
                try:
                    c_sug = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
                    st.session_state.suggested_topics = c_sug.models.generate_content(model="gemini-3.5-flash-lite", contents=f"اقترح 5 عناوين تقارير جامعية سهلة وواضحة ومناسبة لطلاب المرحلة الأولى في مادة '{sub_in}'. اكتب العناوين فقط مرقمة.").text
                except Exception as e:
                    st.error(f"خطأ: {e}")
    if st.session_state.suggested_topics:
        st.info(st.session_state.suggested_topics)

with st.form("pro_report_form"):
    st.subheader("1. بيانات الغلاف والترويسة")
    c1, c2 = st.columns(2)
    s_name, u_name = c1.text_input("اسم الطالب الثلاثي"), c1.text_input("اسم الجامعة / الكلية")
    c_name, sup_name = c2.text_input("اسم المادة الدراسية"), c2.text_input("اسم أستاذ المادة (اختياري)")
    logo = st.file_uploader("رفع شعار الجامعة للغلاف (اختياري)", type=["png", "jpg", "jpeg"])

    st.subheader("2. تفاصيل البحث والتصميم")
    topic = st.text_input("عنوان التقرير أو موضوع البحث *")
    c3, c4, c5 = st.columns(3)
    lang = c3.selectbox("لغة التقرير", ["العربية", "الإنجليزية (English)"])
    level = c4.selectbox("المستوى الدراسي", ["مرحلة أولى (مبسط وواضح)", "مرحلة متوسطة", "مرحلة متقدمة"])
    pages = c5.number_input("عدد الصفحات", min_value=2, max_value=15, value=4)
    c6, c7, c8 = st.columns(3)
    cite = c6.selectbox("نظام التوثيق", ["APA", "IEEE", "MLA", "Harvard"])
    theme = c7.selectbox("لون التصميم", list(THEMES.keys()))
    device = c8.selectbox("نوع جهازك للتحميل", ["أندرويد / كمبيوتر (Android/PC)", "آيفون / آيباد (iPhone/iOS)"])
    notes = st.text_area("محاور إضافية أو تعليمات خاصة (اختياري)")
    submitted = st.form_submit_button("إنشاء وتنسيق التقرير الجامعي الآن", use_container_width=True)

if submitted:
    if not topic.strip():
        st.error("يرجى كتابة عنوان التقرير أولاً.")
    elif "GEMINI_API_KEY" not in st.secrets:
        st.error("خطأ: مفتاح GEMINI_API_KEY غير موجود في Secrets.")
    else:
        with st.spinner("جاري البحث وبناء الفهرس وصياغة التقرير وتنسيقه..."):
            try:
                sources = search_sources(topic.strip())
                client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
                prompt = f"اكتب تقريراً جامعياً باللغة {lang} حول: '{topic}'. المادة: {c_name}. المستوى: {level}. الطول: {pages} صفحات ({pages * 320} كلمة). تعليمات: {notes}. استشهد بنظام ({cite}) من المصادر:\n{sources}\nالقواعد: 1) أسلوب طالب جامعي طبيعي ومفهوم يناسب المستوى وتجنب المصطلحات المعقدة. 2) التزم بالهيكلية: (## المقدمة)، (## أهداف التقرير)، ثم محاور الموضوع الرئيسية بـ (## ) والفرعية بـ (### )، ثم (## شرح المصطلحات الصعبة)، وأخيراً (## الخاتمة والاستنتاجات). 3) أضف بعد كل محور فقرة (### مثال تطبيقي من الواقع). 4) اختم كل محور بنقاط مرقمة (1. 2. 3.) مع وضع الكلمات المهمة بين نجمتين **هكذا**. 5) لا تكتب قائمة المراجع في النهاية."
                res = client.models.generate_content(model="gemini-3.5-flash-lite", contents=prompt)
                docx_bytes = create_word_doc(topic.strip(), s_name.strip() or "غير محدد", u_name.strip(), c_name.strip(), sup_name.strip(), res.text or "", sources, lang, logo, theme)
                st.session_state.report_count += 1
      
