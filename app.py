import streamlit as st
from groq import Groq
import os, re, io, base64, hashlib
import fitz
import docx
from pptx import Presentation

st.set_page_config(page_title="بيان", layout="centered", page_icon="📖")

api_key = os.getenv("GROQ_API_KEY") or st.secrets.get("GROQ_API_KEY", None)
if not api_key:
    st.error("حط GROQ_API_KEY في secrets.toml"); st.stop()
client = Groq(api_key=api_key)

TEXT_MODEL = "openai/gpt-oss-20b"
VISION_MODEL = "qwen/qwen3.8-27b"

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

def expand_query(query):
    try:
        res = client.chat.completions.create(
            model=TEXT_MODEL, temperature=0, max_tokens=300,
            messages=[
                {"role": "system", "content":
                 "أنت محرك بحث. المستخدم بيعطيك سؤال، وانت ترجع فقط قائمة كلمات مفتاحية "
                 "مفصولة بفاصلة، تشمل: كلمات السؤال المهمة، مرادفاتها بالعربي، "
                 "ترجمتها بالإنجليزي، اختصاراتها، والمصطلحات المرتبطة بها مباشرة. "
                 "بدون شرح وبدون ترقيم وبدون جمل. مثال: شبكة محلية, LAN, Local Area Network"},
                {"role": "user", "content": query},
            ])
        raw = res.choices[0].message.content or ""
        terms = [t.strip() for t in re.split(r"[,\n،]", raw) if len(t.strip()) > 2]
        return terms[:25]
    except Exception:
        return []

def text_is_broken(text):
    t = text.strip()
    if len(t) < 30:
        return True
    weird = sum(1 for c in t if c in "\ufffd□■●◆" or "\ufb50" <= c <= "\ufeff")
    return weird / max(len(t), 1) > 0.05

def read_pdf(data, bar, name):
    doc = fitz.open(stream=data, filetype="pdf")
    pages = []
    for i, page in enumerate(doc):
        bar.progress((i + 1) / len(doc), text=f"يقرأ {name} — صفحة {i+1} من {len(doc)}")
        text = page.get_text("text", sort=True).strip()
        if text_is_broken(text):
            pix = page.get_pixmap(dpi=200)
            text = ocr_page(pix.tobytes("jpeg")).strip()
        pages.append((i + 1, text))
    return pages

def read_pptx(data, bar, name):
    prs = Presentation(io.BytesIO(data))
    pages = []
    total = len(prs.slides)
    for i, slide in enumerate(prs.slides):
        bar.progress((i + 1) / max(total, 1), text=f"يقرأ {name} — شريحة {i+1} من {total}")
        parts = []
        for shape in slide.shapes:
            if shape.has_text_frame and shape.text.strip():
                parts.append(shape.text.strip())
            if shape.has_table:
                for row in shape.table.rows:
                    parts.append(" | ".join(c.text for c in row.cells))
            if shape.shape_type == 13:
                try:
                    txt = ocr_page(shape.image.blob).strip()
                    if len(txt) > 20:
                        parts.append(txt)
                except Exception:
                    pass
        if slide.has_notes_slide:
            notes = slide.notes_slide.placeholders[1].text.strip() \
                if len(slide.notes_slide.placeholders) > 1 else ""
            if notes:
                parts.append(notes)
        pages.append((i + 1, "\n".join(parts)))
    return pages

def read_docx(data):
    d = docx.Document(io.BytesIO(data))
    parts = [p.text for p in d.paragraphs if p.text.strip()]
    for t in d.tables:
        for row in t.rows:
            parts.append(" | ".join(c.text for c in row.cells))
    return [(1, "\n".join(parts))]

def make_chunks(source, pages):
    chunks = []
    for page_no, text in pages:
        clean = re.sub(r"[ \t]+", " ", text).strip()
        start = 0
        while start < len(clean):
            piece = clean[start:start+1200]
            if len(piece) > 30:
                chunks.append({"source": source, "page": page_no, "text": piece})
            start += 1000
    return chunks

def normalize(s):
    s = re.sub(r"[ً-ٰٟ]", "", s)
    return s.replace("أ","ا").replace("إ","ا").replace("آ","ا").replace("ة","ه").replace("ى","ي").lower()

STOP = {"وش","ما","هو","هي","في","من","الى","على","التي","الذي","هذا","هذه","عرف","اشرح","اذكر","عدد","قارن","بين","لماذا","كيف","متى","حل","السؤال"}

def search(query, chunks, extra_terms=None, top=15):
    words = [w for w in re.findall(r"\w+", normalize(query)) if len(w) > 2 and w not in STOP]
    extra_words = []
    for term in (extra_terms or []):
        extra_words += [w for w in re.findall(r"\w+", normalize(term)) if len(w) > 2 and w not in STOP]
    extra_words = [w for w in dict.fromkeys(extra_words) if w not in words]
    if not words and not extra_words:
        return chunks[:top]
    scored = []
    for c in chunks:
        t = normalize(c["text"])
        score = 0
        for w in words:
            score += t.count(w) * 3 + (t.count(w[:4]) if len(w) > 4 else 0)
        for w in extra_words:
            score += t.count(w) * 2 + (t.count(w[:4]) if len(w) > 4 else 0)
        for term in (extra_terms or []):
            if len(term) > 4 and normalize(term) in t:
                score += 15
        if score:
            scored.append((score, c))
    if not scored:
        return chunks[:top]
    scored.sort(key=lambda x: x[0], reverse=True)
    return [c for _, c in scored[:top]]

for k, v in [("chat", []), ("chunks", []), ("files", {}), ("pdf_data", {}), ("uploader_key", 0)]:
    if k not in st.session_state:
        st.session_state[k] = v

st.markdown("""
<style>header{visibility:hidden}#MainMenu{visibility:hidden}[data-testid="stChatMessage"]{direction:rtl;text-align:right}
[data-testid="stChatMessage"] code,[data-testid="stChatMessage"] pre{direction:ltr;text-align:left}</style>
<div style='text-align:center;margin-bottom:10px'>
    <h1 style='font-size:90px;font-weight:950;margin:0;color:#34D399'>بيان</h1>
    <p style='color:#9CA3AF;font-weight:700'>مساعدك التقني</p>
</div>
""", unsafe_allow_html=True)

uploaded_files = st.file_uploader(
    "ارفع مذكراتك، لين 5 أو أكثر",
    type=["pdf", "pptx", "docx", "txt", "png", "jpg", "jpeg", "webp"],
    accept_multiple_files=True,
    label_visibility="collapsed",
    key=f"uploader_{st.session_state.uploader_key}",
)

for uploaded in (uploaded_files or []):
    data = uploaded.getvalue()
    file_id = hashlib.md5(data).hexdigest()
    if file_id in st.session_state.files:
        continue
    bar = st.progress(0, text=f"يقرأ {uploaded.name}...")
    try:
        low = uploaded.name.lower()
        if low.endswith(".pdf"):
            pages = read_pdf(data, bar, uploaded.name)
            st.session_state.pdf_data[uploaded.name] = data
        elif low.endswith(".pptx"):
            pages = read_pptx(data, bar, uploaded.name)
        elif low.endswith(".docx"):
            pages = read_docx(data)
        elif low.endswith((".png", ".jpg", ".jpeg", ".webp")):
            pages = [(1, ocr_page(data))]
        else:
            pages = [(1, data.decode("utf-8", errors="ignore"))]
        st.session_state.files[file_id] = {"name": uploaded.name, "pages": pages}
        st.session_state.chunks.extend(make_chunks(uploaded.name, pages))
        st.toast(f"✅ {uploaded.name} جاهزة")
    except Exception as e:
        st.error(f"تعثر في {uploaded.name}: {e}")
    bar.empty()

if st.session_state.files:
    names = [f["name"] for f in st.session_state.files.values()]
    st.success(f"📚 {len(names)} مذكرة: " + "، ".join(names) +
               f" — {len(st.session_state.chunks)} جزء جاهز للبحث")
    with st.expander("👀 شوف وش قرأ من مذكراتك بالضبط"):
        chosen = st.selectbox("المذكرة", names)
        pages = next(f["pages"] for f in st.session_state.files.values() if f["name"] == chosen)
        page_no = st.selectbox("الصفحة / الشريحة", [p for p, _ in pages])
        st.markdown(dict(pages)[page_no] or "— فاضية —")

for m in st.session_state.chat:
    with st.chat_message(m["role"]):
        st.markdown(m["content"])

source_mode = st.radio(" ", ["📚 من المذكرات", "🧮 حل أسئلة"], horizontal=True, label_visibility="collapsed")
mode = st.radio(" ", ["📖 تفصيلي", "✂️ مختصر", "⚖️ متوسط"], horizontal=True, label_visibility="collapsed")
query = st.chat_input("اسأل بصياغتك، وبيان يدور بالمعنى...")

if query:
    st.session_state.chat.append({"role": "user", "content": query})
    with st.chat_message("user"):
        st.markdown(query)

    extra = "اختصر." if "مختصر" in mode else "توازن." if "متوسط" in mode else "بتفصيل."
    solve = "حل" in source_mode
    found = []

    if st.session_state.chunks:
        if solve:
            found = st.session_state.chunks[:15]
        else:
            with st.spinner("بيان يفهم سؤالك ويدور بالمعنى..."):
                terms = expand_query(query)
            if terms:
                st.caption("🔎 دوّر بعد عن: " + "، ".join(terms[:12]))
            found = search(query, st.session_state.chunks, extra_terms=terms)
        context = "\n\n".join(f"[{c['source']} — شريحة/صفحة {c['page']}]\n{c['text']}" for c in found) \
                  or "لا توجد نتائج مطابقة."
        if solve:
            system = (
                "أنت بيان، ترد بالعربي. المقتطفات المرفقة فيها سؤال أو تمرين، "
                "حله بنفسك حل كامل وصحيح، واشرح الخطوات باختصار. "
                "اذا فيه كود مطلوب اكتبه كامل جاهز للنسخ. "
                "لا تقل غير موجودة في المذكرات أبداً. "
                f"{extra}"
            )
            temp = 0.2
        else:
            system = (
                "أنت بيان، ترد بالعربي. جاوب فقط من مقتطفات المذكرات المرفقة حرفياً بالمعنى، "
                "ولا تستخدم أي معلومة خارجية ولا تكمل من عندك أبداً، حتى لو تعرف الجواب. "
                "انتبه: السؤال ممكن يكون بصياغة مختلفة عن المذكرة لكن نفس المعنى، فدوّر على المعنى مو الكلمة. "
                "اذا فيه كود في المقتطفات، اكتبه كما هو بدون تغيير. "
                "اذا الجواب موجود في أكثر من مذكرة، اذكرهم كلهم وقارن بينهم اذا اختلفوا. "
                "اذكر اسم المذكرة ورقم الشريحة أو الصفحة بعد كل معلومة مثل [PLSQL_1_1.pptx — شريحة 5]. "
                "اذا الجواب مو موجود في المقتطفات قل بالضبط: غير موجودة في المذكرات. "
                f"{extra}"
            )
            temp = 0.1
        user_msg = f"مقتطفات من المذكرات:\n{context}\n\nالسؤال: {query}"
    else:
        system = f"أنت بيان، ترد بالعربي. {extra}"
        user_msg, temp = query, 0.5

    try:
        with st.chat_message("assistant"):
            with st.spinner("بيان يطلع لك الحل..."):
                res = client.chat.completions.create(
                    model=TEXT_MODEL,
                    messages=[{"role": "system", "content": system},
                              {"role": "user", "content": user_msg}],
                    temperature=temp, max_tokens=2048)
                ans = res.choices[0].message.content
                st.markdown(ans)
                st.session_state.chat.append({"role": "assistant", "content": ans})

                shown = []
                for c in found:
                    key = (c["source"], c["page"])
                    if key not in shown:
                        shown.append(key)
                for source, pno in shown[:3]:
                    with st.expander(f"📄 {source} — شريحة/صفحة {pno}"):
                        if source in st.session_state.pdf_data:
                            doc = fitz.open(stream=st.session_state.pdf_data[source], filetype="pdf")
                            pix = doc[pno - 1].get_pixmap(dpi=150)
                            st.image(pix.tobytes("png"))
                        else:
                            pages = next((f["pages"] for f in st.session_state.files.values()
                                          if f["name"] == source), [])
                            st.markdown(dict(pages).get(pno, "— فاضية —"))
    except Exception as e:
        st.error(f"خطأ: {e}")

if st.button("🗑️ مسح كل شي"):
    st.session_state.chat = []
    st.session_state.chunks = []
    st.session_state.files = {}
    st.session_state.pdf_data = {}
    st.session_state.uploader_key += 1
    st.rerun()
