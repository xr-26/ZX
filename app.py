import streamlit as st
from groq import Groq
import os, re, io, base64, hashlib
import fitz
import docx

st.set_page_config(page_title="بيان", layout="centered", page_icon="📖")

api_key = os.getenv("GROQ_API_KEY") or st.secrets.get("GROQ_API_KEY", None)
if not api_key:
    st.error("حط GROQ_API_KEY في secrets.toml"); st.stop()
client = Groq(api_key=api_key)

TEXT_MODEL = "openai/gpt-oss-20b"
VISION_MODEL = "meta-llama/llama-4-scout-17b-16e-instruct"

def ocr_page(img_bytes):
    b64 = base64.b64encode(img_bytes).decode()
    res = client.chat.completions.create(
        model=VISION_MODEL, temperature=0, max_tokens=4096,
        messages=[{"role": "user", "content": [
            {"type": "text", "text":
             "انسخ محتوى هذه الصفحة حرفياً كما هو بالضبط، بدون شرح وبدون اختصار وبدون إضافة. "
             "حافظ على العناوين والنقاط والترقيم. الجداول اكتبها بصيغة جدول ماركداون. "
             "المعادلات اكتبها كما هي. اذا فيه رسم أو مخطط، اكتب كل الكلمات والأرقام اللي عليه."},
            {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{b64}"}},
        ]}])
    return res.choices[0].message.content or ""

def text_is_broken(text):
    t = text.strip()
    if len(t) < 30:
        return True
    weird = sum(1 for c in t if c in "[STRIPPED 3 bytes]□■●◆" or "\ufb50" <= c <= "\ufeff")
    return weird / max(len(t), 1) > 0.05

def read_pdf(data, bar):
    doc = fitz.open(stream=data, filetype="pdf")
    pages = []
    for i, page in enumerate(doc):
        bar.progress((i + 1) / len(doc), text=f"يقرأ صفحة {i+1} من {len(doc)}")
        text = page.get_text("text", sort=True).strip()
        if text_is_broken(text):
            pix = page.get_pixmap(dpi=200)
            text = ocr_page(pix.tobytes("jpeg")).strip()
        pages.append((i + 1, text))
    return pages

def read_docx(data):
    d = docx.Document(io.BytesIO(data))
    parts = [p.text for p in d.paragraphs if p.text.strip()]
    for t in d.tables:
        for row in t.rows:
            parts.append(" | ".join(c.text for c in row.cells))
    return [(1, "\n".join(parts))]

def make_chunks(pages):
    chunks = []
    for page_no, text in pages:
        clean = re.sub(r"[ \t]+", " ", text).strip()
        start = 0
        while start < len(clean):
            piece = clean[start:start+1200]
            if len(piece) > 30:
                chunks.append({"page": page_no, "text": piece})
            start += 1000
    return chunks

def normalize(s):
    s = re.sub(r"[ً-ٰٟ]", "", s)
    return s.replace("أ","ا").replace("إ","ا").replace("آ","ا").replace("ة","ه").replace("ى","ي").lower()

STOP = {"وش","ما","هو","هي","في","من","الى","على","التي","الذي","هذا","هذه","عرف","اشرح","اذكر","عدد","قارن","بين","لماذا","كيف","متى"}

def search(query, chunks, top=12):
    words = [w for w in re.findall(r"\w+", normalize(query)) if len(w) > 2 and w not in STOP]
    if not words:
        return chunks[:top]
    scored = []
    for c in chunks:
        t = normalize(c["text"])
        score = sum(t.count(w) * 3 + (t.count(w[:4]) if len(w) > 4 else 0) for w in words)
        if score:
            scored.append((score, c))
    scored.sort(key=lambda x: x[0], reverse=True)
    return [c for _, c in scored[:top]]

for k, v in [("chat", []), ("chunks", []), ("pages", []), ("file_id", None),
             ("file_name", None), ("pdf_data", None)]:
    if k not in st.session_state:
        st.session_state[k] = v

st.markdown("""
<style>header{visibility:hidden}#MainMenu{visibility:hidden}</style>
<div style='text-align:center;margin-bottom:10px'>
    <h1 style='font-size:90px;font-weight:950;margin:0;color:#34D399'>بيان</h1>
    <p style='color:#9CA3AF;font-weight:700'>مساعدك التقني</p>
</div>
""", unsafe_allow_html=True)

uploaded = st.file_uploader("ارفع مذكرتك", type=["pdf", "docx", "txt", "png", "jpg", "jpeg", "webp"],
                            label_visibility="collapsed")

if uploaded:
    data = uploaded.getvalue()
    file_id = hashlib.md5(data).hexdigest()
    if file_id != st.session_state.file_id:
        st.session_state.pdf_data = data if uploaded.name.lower().endswith(".pdf") else None
        bar = st.progress(0, text="يقرأ المذكرة...")
        try:
            low = uploaded.name.lower()
            if low.endswith(".pdf"):
                pages = read_pdf(data, bar)
            elif low.endswith(".docx"):
                pages = read_docx(data)
            elif low.endswith((".png", ".jpg", ".jpeg", ".webp")):
                pages = [(1, ocr_page(data))]
            else:
                pages = [(1, data.decode("utf-8", errors="ignore"))]
            st.session_state.pages = pages
            st.session_state.chunks = make_chunks(pages)
            st.session_state.file_id = file_id
            st.session_state.file_name = uploaded.name
            st.session_state.chat = []
        except Exception as e:
            st.error(f"تعثر في القراءة: {e}")
        bar.empty()

if st.session_state.file_name:
    empty = [p for p, t in st.session_state.pages if len(t.strip()) < 30]
    st.success(f"📖 {st.session_state.file_name} — {len(st.session_state.pages)} صفحة، "
               f"{len(st.session_state.chunks)} جزء")
    if empty:
        st.warning(f"انتبه: الصفحات {empty} طلعت شبه فاضية، يمكنها صور بدون كلام أو قراءتها فشلت.")
    with st.expander("👀 شوف وش قرأ من مذكرتك بالضبط"):
        page_no = st.selectbox("الصفحة", [p for p, _ in st.session_state.pages])
        st.markdown(dict(st.session_state.pages)[page_no] or "— فاضية —")

for m in st.session_state.chat:
    with st.chat_message(m["role"]):
        st.markdown(m["content"])

mode = st.radio(" ", ["📖 تفصيلي", "✂️ مختصر", "⚖️ متوسط"], horizontal=True, label_visibility="collapsed")
query = st.chat_input("اسأل من المذكرة...")

if query:
    st.session_state.chat.append({"role": "user", "content": query})
    with st.chat_message("user"):
        st.markdown(query)

    extra = "اختصر." if "مختصر" in mode else "توازن." if "متوسط" in mode else "بتفصيل."
    found = []

    if st.session_state.chunks:
        found = search(query, st.session_state.chunks)
        context = "\n\n".join(f"[صفحة {c['page']}]\n{c['text']}" for c in found) or "لا توجد نتائج مطابقة."
        system = (
            "أنت بيان، ترد بالعربي. جاوب فقط من مقتطفات المذكرة المرفقة حرفياً بالمعنى، "
            "ولا تستخدم أي معلومة خارجية ولا تكمل من عندك أبداً، حتى لو تعرف الجواب. "
            "اذكر رقم الصفحة بعد كل معلومة مثل [صفحة 5]. "
            "اذا الجواب مو موجود في المقتطفات قل بالضبط: غير موجودة في المذكرة. "
            f"{extra}"
        )
        user_msg = f"مقتطفات من المذكرة:\n{context}\n\nالسؤال: {query}"
        temp = 0.1
    else:
        system = f"أنت بيان، ترد بالعربي. {extra}"
        user_msg, temp = query, 0.5

    try:
        with st.chat_message("assistant"):
            with st.spinner("بيان يدور في المذكرة..."):
                res = client.chat.completions.create(
                    model=TEXT_MODEL,
                    messages=[{"role": "system", "content": system},
                              {"role": "user", "content": user_msg}],
                    temperature=temp, max_tokens=2048)
                ans = res.choices[0].message.content
                st.markdown(ans)
                st.session_state.chat.append({"role": "assistant", "content": ans})

                if found and st.session_state.pdf_data:
                    page_numbers = []
                    for c in found:
                        if c["page"] not in page_numbers:
                            page_numbers.append(c["page"])
                    doc = fitz.open(stream=st.session_state.pdf_data, filetype="pdf")
                    for pno in page_numbers[:3]:
                        with st.expander(f"📄 صفحة {pno} من المذكرة"):
                            pix = doc[pno - 1].get_pixmap(dpi=150)
                            st.image(pix.tobytes("png"))
    except Exception as e:
        st.error(f"خطأ: {e}")

if st.button("🗑️ مسح"):
    for k in ["chat", "chunks", "pages"]:
        st.session_state[k] = []
    st.session_state.file_id = None
    st.session_state.file_name = None
    st.session_state.pdf_data = None
    st.rerun()
