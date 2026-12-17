import streamlit as st
import streamlit.components.v1 as components
from google import genai
from word_helper import THEMES, search_sources, create_word_doc

st.set_page_config(page_title="منصة التقارير الأكاديمية", page_icon="🎓", layout="centered")

matrix_style = """
<style>
#MainMenu, header {visibility: hidden;}
.stApp { background-color: #000000 !important; }
[data-testid="stAppViewContainer"], .main { background: transparent !important; position: relative; z-index: 10 !important; }
.block-container {
    background-color: rgba(8, 14, 10, 0.94) !important;
    border: 1px solid #00ff41;
    border-radius: 15px;
    padding: 25px !important;
    margin-top: 20px;
    box-shadow: 0 0 25px rgba(0, 255, 65, 0.25);
    position: relative;
    z-index: 20 !important;
}
h1, h2, h3, label, .stMarkdown p, .stCaption { color: #e8ffe8 !important; }
.dev-footer { text-align: center; color: #00ff41; font-size: 14px; margin-top: 25px; padding-top: 10px; border-top: 1px solid #004411; font-weight: bold; }
</style>
"""
st.markdown(matrix_style, unsafe_allow_html=True)

matrix_and_music = """
<div style="display:flex; justify-content:center; align-items:center; gap:12px; background:#051408; padding:8px 18px; border-radius:25px; border:1px solid #00ff41; width:fit-content; margin:auto;">
    <span style="font-size:13px; font-family:sans-serif; color:#00ff41;">🎵 موسيقى التركيز الهادئة</span>
    <audio id="bg-music" loop preload="auto" src="https://soundhelix.com"></audio>
    <button onclick="toggleAudio()" id="btn-audio" style="background:#00ff41; color:#000; font-weight:bold; border:none; border-radius:15px; padding:5px 15px; cursor:pointer; font-size:12px;">تشغيل الصوت ▶</button>
</div>
<script>
var audio = document.getElementById("bg-music");
var btn = document.getElementById("btn-audio");
audio.volume = 0.25;
function toggleAudio() {
    if (audio.paused) {
        audio.play().then(() => { btn.innerText = "إيقاف الصوت ⏸"; }).catch(() => {});
    } else {
        audio.pause();
        btn.innerText = "تشغيل الصوت ▶";
    }
}
const parentDoc = window.parent.document;
let oldCanvas = parentDoc.getElementById("matrix-canvas");
if (oldCanvas) oldCanvas.remove();

const canvas = parentDoc.createElement("canvas");
canvas.id = "matrix-canvas";
canvas.style.cssText = "position:fixed; top:0; left:0; width:100vw; height:100vh; z-index:0; pointer-events:none; opacity:0.45;";
parentDoc.body.insertBefore(canvas, parentDoc.body.firstChild);

const ctx = canvas.getContext("2d");
canvas.width = window.parent.innerWidth;
canvas.height = window.parent.innerHeight;
const chars = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZابتثجحخدذرزسشصضطظعغفقكلمنهوي";
const fontSize = 14;
const drops = Array(Math.floor(canvas.width / fontSize)).fill(1);

setInterval(() => {
    ctx.fillStyle = "rgba(0, 0, 0, 0.08)";
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.fillStyle = "#00ff41";
    ctx.font = fontSize + "px monospace";
    for (let i = 0; i < drops.length; i++) {
        ctx.fillText(chars[Math.floor(Math.random() * chars.length)], i * fontSize, drops[i] * fontSize);
        if (drops[i] * fontSize > canvas.height && Math.random() > 0.975) drops[i] = 0;
        drops[i]++;
    }
}, 50);
</script>
"""
components.html(matrix_and_music, height=58)

st.session_state.setdefault("authenticated", False)
st.session_state.setdefault("report_count", 0)
st.session_state.setdefault("suggested_topics", "")

if not st.session_state.authenticated:
    st.title("🔒 بوابة الطلاب - تسجيل الدخول")
    pwd = st.text_input("رمز الوصول (Password)", type="password")
    if st.button("دخول", use_container_width=True):
        if pwd == st.secrets.get("APP_PASSWORD", "2026"):
            st.session_state.authenticated = True
            st.rerun()
        else:
            st.error("رمز الوصول غير صحيح!")
    st.markdown('<div class="dev-footer">Dev : muntazer ali</div>', unsafe_allow_html=True)
    st.stop()

st.title("🎓 المنصة الأكاديمية لإعداد التقارير")
st.caption(f"Dev : muntazer ali  |  التقارير المنجزة: {st.session_state.report_count}")
st.divider()

with st.expander("💡 محتار بعنوان التقرير؟ اضغط هنا لاقتراح 5 عناوين لمادتك"):
    sub_in = st.text_input("اكتب اسم المادة الدراسية:")
    if st.button("اقترح لي عناوين تقارير") and sub_in.strip() and "GEMINI_API_KEY" in st.secrets:
        with st.spinner("جاري الاقتراح..."):
            try:
                client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
                res_sug = client.models.generate_content(
                    model="gemini-3.5-flash-lite",
                    contents=f"اقترح 5 عناوين تقارير جامعية سهلة لطلاب المرحلة الأولى في مادة '{sub_in}'. اكتب العناوين فقط مرقمة."
                )
                st.session_state.suggested_topics = res_sug.text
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
    device = c8.selectbox("نوع جهازك للتحميل", ["أندرويد / كمبيوتر", "آيفون / آيباد"])
    notes = st.text_area("محاور إضافية (اختياري)")
    submitted = st.form_submit_button("إنشاء وتنسيق التقرير الجامعي الآن", use_container_width=True)

if submitted:
    if not topic.strip():
        st.error("يرجى كتابة عنوان التقرير.")
    elif "GEMINI_API_KEY" not in st.secrets:
        st.error("مفتاح API غير موجود.")
    else:
        with st.spinner("جاري بناء التقرير..."):
            try:
                sources = search_sources(topic.strip())
                client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
                prompt = f"اكتب تقريراً جامعياً باللغة {lang} حول: '{topic}'. المادة: {c_name}. المستوى: {level}. الطول: {pages} صفحات ({pages * 320} كلمة). تعليمات: {notes}. استشهد بنظام ({cite}) من:\n{sources}\nالقواعد: أسلوب طالب جامعي طبيعي. الهيكلية: (## المقدمة)، (## أهداف التقرير)، المحاور بـ (## ) والفرعية بـ (### )، (## شرح المصطلحات الصعبة)، (## الخاتمة). أضف بعد كل محور فقرة (### مثال تطبيقي من الواقع) ثم نقاط مرقمة (1. 2. 3.) مع كلمات مهمة بين **نجمتين**. لا تكتب قائمة المراجع."
                res = client.models.generate_content(
                    model="gemini-3.5-flash-lite",
                    contents=prompt
                )
                docx_bytes = create_word_doc(topic.strip(), s_name.strip() or "غير محدد", u_name.strip(), c_name.strip(), sup_name.strip(), res.text or "", sources, lang, logo, theme)
                st.session_state.report_count += 1
                st.success("✅ تم تجهيز التقرير!")
                safe_name = "".join([c for c in topic[:20] if c.isalnum() or c in (" ", "_", "-")]).strip() or "Report"
                if "آيفون" in device:
                    st.info("📱 للآيفون: اضغط مشاركة في Safari ثم (حفظ في الملفات).")
                    st.download_button("🍏 تحميل للآيفون (.docx)", data=docx_bytes, file_name=f"{safe_name}_iOS.docx", mime="application/octet-stream", use_container_width=True)
                else:
                    st.download_button("🤖 تحميل للأندرويد والكمبيوتر (.docx)", data=docx_bytes, file_name=f"{safe_name}.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)
            except Exception as e:
                st.error(f"حدث خطأ: {str(e)}")

st.markdown('<div class="dev-footer">جميع الحقوق محفوظة © | Dev : muntazer ali</div>', unsafe_allow_html=True)
  
