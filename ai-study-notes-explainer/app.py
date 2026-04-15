import streamlit as st
import io
import random
import textwrap

# ── Page config (must be first Streamlit call) ──────────────────────────────
st.set_page_config(
    page_title="AI Study Notes Explainer",
    page_icon="🧠",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Optional heavy imports ───────────────────────────────────────────────────
try:
    import pypdf
    PYPDF_OK = True
except ImportError:
    PYPDF_OK = False

try:
    from docx import Document
    DOCX_OK = True
except ImportError:
    DOCX_OK = False

try:
    import google.generativeai as genai
    GEMINI_OK = True
except ImportError:
    GEMINI_OK = False

# ── Global CSS ───────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Syne:wght@400;600;700;800&family=DM+Sans:wght@300;400;500;600;700&display=swap');

/* ─── GLOBAL APP BACKGROUND FIX ──────────────────────────────── */
html, body, [class*="css"], [data-testid="stAppViewContainer"] {
    font-family: 'DM Sans', sans-serif;
    background: #0b1020 !important;
    color: #f8fafc !important;
}

[data-testid="stAppViewContainer"] {
    background: linear-gradient(180deg, #0b1020 0%, #11162a 100%) !important;
}

[data-testid="stAppViewBlockContainer"],
.main,
.block-container {
    background: transparent !important;
}

section[data-testid="stSidebar"] {
    background: #0f0c29 !important;
}

/* Hide default Streamlit chrome */
#MainMenu, footer, header {
    visibility: hidden;
}
.block-container {
    padding-top: 0rem !important;
    padding-bottom: 2rem !important;
}

/* ─── HERO HEADER ─────────────────────────────────────────────── */
.hero {
    background: linear-gradient(135deg, #0f0c29 0%, #302b63 40%, #24243e 70%, #1a1a2e 100%);
    border-radius: 20px;
    padding: 3rem 2.5rem 2.5rem;
    margin-bottom: 2rem;
    position: relative;
    overflow: hidden;
    border: 1px solid rgba(255,255,255,0.08);
    box-shadow: 0 10px 30px rgba(0,0,0,0.25);
}
.hero::before {
    content: "";
    position: absolute;
    top: -60px;
    left: -60px;
    width: 260px;
    height: 260px;
    background: radial-gradient(circle, rgba(99,102,241,0.35) 0%, transparent 70%);
    pointer-events: none;
}
.hero::after {
    content: "";
    position: absolute;
    bottom: -40px;
    right: -40px;
    width: 200px;
    height: 200px;
    background: radial-gradient(circle, rgba(236,72,153,0.25) 0%, transparent 70%);
    pointer-events: none;
}
.hero-badge {
    display: inline-block;
    background: rgba(99,102,241,0.2);
    border: 1px solid rgba(99,102,241,0.5);
    color: #c7d2fe;
    font-size: 0.72rem;
    font-weight: 700;
    letter-spacing: 0.12em;
    text-transform: uppercase;
    padding: 0.28rem 0.85rem;
    border-radius: 100px;
    margin-bottom: 1rem;
}
.hero h1 {
    font-family: 'Syne', sans-serif;
    font-size: clamp(2rem, 4vw, 3rem);
    font-weight: 800;
    color: #fff;
    margin: 0 0 0.6rem;
    line-height: 1.1;
    background: linear-gradient(90deg, #ffffff 0%, #c7d2fe 55%, #f9a8d4 100%);
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
}
.hero p {
    color: rgba(255,255,255,0.82);
    font-size: 1rem;
    max-width: 560px;
    line-height: 1.7;
    margin: 0;
}
.hero-pills {
    display: flex;
    flex-wrap: wrap;
    gap: 0.5rem;
    margin-top: 1.4rem;
}
.pill {
    background: rgba(255,255,255,0.07);
    border: 1px solid rgba(255,255,255,0.12);
    color: rgba(255,255,255,0.92);
    padding: 0.3rem 0.75rem;
    border-radius: 100px;
    font-size: 0.78rem;
    font-weight: 600;
}

/* ─── CARDS ───────────────────────────────────────────────────── */
.card {
    background: linear-gradient(180deg, #1b1f43 0%, #151934 100%);
    border: 1px solid rgba(99,102,241,0.2);
    border-radius: 16px;
    padding: 1.4rem 1.6rem;
    margin-bottom: 1.2rem;
    box-shadow: 0 4px 24px rgba(0,0,0,0.28);
}
.card-title {
    font-family: 'Syne', sans-serif;
    font-size: 0.85rem;
    font-weight: 700;
    letter-spacing: 0.08em;
    text-transform: uppercase;
    color: #c7d2fe;
    margin-bottom: 0.8rem;
}

/* ─── ACTION BUTTONS ──────────────────────────────────────────── */
div[data-testid="stButton"] > button {
    width: 100%;
    border-radius: 12px !important;
    font-family: 'DM Sans', sans-serif !important;
    font-weight: 700 !important;
    font-size: 0.92rem !important;
    padding: 0.7rem 1.2rem !important;
    transition: all 0.2s ease !important;
    border: none !important;
    color: white !important;
}

div[data-testid="stButton"] > button:hover {
    transform: translateY(-2px) !important;
    box-shadow: 0 6px 20px rgba(99,102,241,0.4) !important;
    opacity: 0.95 !important;
}

div[data-testid="stButton"]:nth-of-type(1) > button {
    background: linear-gradient(135deg, #6366f1, #8b5cf6) !important;
}
div[data-testid="stButton"]:nth-of-type(2) > button {
    background: linear-gradient(135deg, #0ea5e9, #06b6d4) !important;
}
div[data-testid="stButton"]:nth-of-type(3) > button {
    background: linear-gradient(135deg, #ec4899, #f43f5e) !important;
}

/* ─── INPUTS ──────────────────────────────────────────────────── */
div[data-testid="stTextInput"] input,
div[data-testid="stTextArea"] textarea {
    background: rgba(255,255,255,0.04) !important;
    border: 1px solid rgba(99,102,241,0.3) !important;
    border-radius: 10px !important;
    color: #f8fafc !important;
    font-family: 'DM Sans', sans-serif !important;
}
div[data-testid="stTextInput"] input::placeholder,
div[data-testid="stTextArea"] textarea::placeholder {
    color: rgba(255,255,255,0.45) !important;
}
div[data-testid="stTextInput"] input:focus,
div[data-testid="stTextArea"] textarea:focus {
    border-color: #818cf8 !important;
    box-shadow: 0 0 0 2px rgba(99,102,241,0.2) !important;
}

/* ─── SIDEBAR ─────────────────────────────────────────────────── */
[data-testid="stSidebar"] {
    background: #0f0c29 !important;
    border-right: 1px solid rgba(99,102,241,0.15) !important;
}
[data-testid="stSidebar"] .stRadio label,
[data-testid="stSidebar"] .stSelectbox label,
[data-testid="stSidebar"] p,
[data-testid="stSidebar"] span,
[data-testid="stSidebar"] label,
[data-testid="stSidebar"] div {
    color: #dbe4ff !important;
}

/* ─── OUTPUT SECTION ──────────────────────────────────────────── */
.output-wrap {
    background: linear-gradient(180deg, #141b34 0%, #0b1020 100%);
    border: 1px solid rgba(129,140,248,0.35);
    border-radius: 20px;
    padding: 2rem;
    margin-top: 1.5rem;
    box-shadow: 0 10px 30px rgba(0,0,0,0.35);
}
.output-header {
    display: flex;
    align-items: center;
    gap: 0.6rem;
    margin-bottom: 1.4rem;
    padding-bottom: 0.9rem;
    border-bottom: 1px solid rgba(99,102,241,0.2);
    flex-wrap: wrap;
}
.output-title {
    font-family: 'Syne', sans-serif;
    font-size: 1.15rem;
    font-weight: 800;
    color: #ffffff;
    text-shadow: 0 0 10px rgba(165,180,252,0.35);
}
.output-tag {
    margin-left: auto;
    background: rgba(99,102,241,0.2);
    color: #eef2ff;
    border: 1px solid rgba(99,102,241,0.4);
    padding: 0.2rem 0.6rem;
    border-radius: 100px;
    font-size: 0.72rem;
    font-weight: 700;
}

/* ─── SECTION BLOCKS ──────────────────────────────────────────── */
.section-block {
    background: rgba(255,255,255,0.03);
    border-left: 3px solid #6366f1;
    border-radius: 0 10px 10px 0;
    padding: 0.9rem 1.1rem;
    margin-bottom: 1rem;
}
.section-block.cyan  { border-left-color: #22d3ee; }
.section-block.pink  { border-left-color: #ec4899; }
.section-block.amber { border-left-color: #f59e0b; }
.section-block.green { border-left-color: #22c55e; }

.section-label {
    font-family: 'Syne', sans-serif;
    font-size: 0.72rem;
    font-weight: 700;
    letter-spacing: 0.1em;
    text-transform: uppercase;
    color: #a5b4fc;
    margin-bottom: 0.4rem;
}
.section-label.cyan  { color: #67e8f9; }
.section-label.pink  { color: #f9a8d4; }
.section-label.amber { color: #fcd34d; }
.section-label.green { color: #86efac; }

.section-content {
    color: #f8fafc;
    font-size: 0.98rem;
    line-height: 1.8;
    font-weight: 500;
}

/* ─── QUIZ CARD ───────────────────────────────────────────────── */
.quiz-card {
    background: rgba(99,102,241,0.08);
    border: 1px solid rgba(99,102,241,0.25);
    border-radius: 14px;
    padding: 1.1rem 1.3rem;
    margin-bottom: 0.9rem;
}
.quiz-q {
    font-weight: 700;
    color: #eef2ff;
    font-size: 0.96rem;
    margin-bottom: 0.55rem;
}
.quiz-a {
    color: #dcfce7;
    font-weight: 500;
    font-size: 0.9rem;
}

/* ─── PREVIEW BOX ─────────────────────────────────────────────── */
.preview-box {
    background: rgba(255,255,255,0.03);
    border: 1px dashed rgba(99,102,241,0.3);
    border-radius: 12px;
    padding: 1rem 1.2rem;
    font-size: 0.83rem;
    color: #e5e7eb;
    max-height: 160px;
    overflow-y: auto;
    font-family: 'Courier New', monospace;
    white-space: pre-wrap;
    word-break: break-word;
}

/* ─── STATUS CHIPS ────────────────────────────────────────────── */
.chip {
    display: inline-block;
    padding: 0.25rem 0.7rem;
    border-radius: 100px;
    font-size: 0.75rem;
    font-weight: 700;
    margin-right: 0.4rem;
}
.chip-ok {
    background: rgba(34,197,94,0.15);
    color: #86efac;
    border: 1px solid rgba(34,197,94,0.3);
}
.chip-warn {
    background: rgba(245,158,11,0.15);
    color: #fcd34d;
    border: 1px solid rgba(245,158,11,0.3);
}
.chip-info {
    background: rgba(99,102,241,0.15);
    color: #c7d2fe;
    border: 1px solid rgba(99,102,241,0.3);
}

/* ─── EXPANDER ────────────────────────────────────────────────── */
.streamlit-expanderHeader {
    background: rgba(99,102,241,0.08) !important;
    border-radius: 10px !important;
    color: #c7d2fe !important;
}

/* ─── MISC MARKDOWN ───────────────────────────────────────────── */
.stMarkdown h1,
.stMarkdown h2,
.stMarkdown h3,
.stMarkdown h4,
.stMarkdown h5 {
    font-family: 'Syne', sans-serif !important;
    color: #eaf2ff !important;
    font-weight: 800 !important;
}

.stMarkdown p,
.stMarkdown li,
.stMarkdown div,
.stMarkdown span,
.stMarkdown strong,
.stMarkdown em {
    color: #f8fafc !important;
}

.stMarkdown table {
    color: #f8fafc !important;
    border-collapse: collapse !important;
}
.stMarkdown th,
.stMarkdown td {
    border: 1px solid rgba(255,255,255,0.12) !important;
    padding: 0.55rem 0.7rem !important;
}
.stMarkdown blockquote {
    color: #e2e8f0 !important;
    border-left: 3px solid #818cf8 !important;
    padding-left: 0.8rem !important;
}
hr {
    border-color: rgba(99,102,241,0.2) !important;
}
</style>
""", unsafe_allow_html=True)


# ════════════════════════════════════════════════════════════════════════════
#  UTILITIES
# ════════════════════════════════════════════════════════════════════════════

def extract_text_from_file(uploaded_file) -> str:
    """Extract text from txt / pdf / docx uploads."""
    fname = uploaded_file.name.lower()
    raw = uploaded_file.read()

    if fname.endswith(".txt"):
        return raw.decode("utf-8", errors="ignore")

    if fname.endswith(".pdf"):
        if not PYPDF_OK:
            return "[pypdf not installed — cannot read PDF]"
        reader = pypdf.PdfReader(io.BytesIO(raw))
        return "\\n".join(page.extract_text() or "" for page in reader.pages)

    if fname.endswith(".docx"):
        if not DOCX_OK:
            return "[python-docx not installed — cannot read DOCX]"
        doc = Document(io.BytesIO(raw))
        return "\\n".join(p.text for p in doc.paragraphs)

    return f"[Unsupported file type: {uploaded_file.name}]"


def truncate(text: str, max_chars: int = 4000) -> str:
    return text[:max_chars] + "..." if len(text) > max_chars else text


# ════════════════════════════════════════════════════════════════════════════
#  DEMO MODE
# ════════════════════════════════════════════════════════════════════════════

DEMO_TEACH = """\
## 📚 Topic: {topic}

---

### 🔹 Introduction
{topic} is one of the most fascinating and important concepts you'll encounter in your academic journey. Understanding it deeply will open doors to countless applications in science, technology, and everyday life.

---

### 🔹 Definition
**{topic}** can be defined as: *a fundamental principle or phenomenon that governs a specific domain of knowledge, characterised by well-defined rules, observable patterns, and practical implications.*

In simpler terms — it's the backbone concept that explains *why* and *how* certain things work the way they do.

---

### 🔹 Detailed Explanation
Think of {topic} like a recipe. Just as a recipe has ingredients, steps, and an outcome, {topic} has:

- **Core Elements** — the building blocks that define it
- **Governing Rules** — the principles that dictate how those elements interact
- **Observable Outcomes** — what you can measure, predict, or produce

Scientists and engineers use {topic} to design systems that are efficient, reliable, and scalable.

---

### 🔹 Key Important Points
1. {topic} follows well-defined laws that can be mathematically represented.
2. It operates consistently across different scales.
3. Real-world deviations can occur due to external variables.
4. The concept connects with many related fields.
5. Understanding it helps unlock advanced topics.

---

### 🔹 Easy Examples
**Example 1 — Everyday Life:** Filling a bottle with water.

**Example 2 — Technology:** Smartphones using engineered principles.

**Example 3 — Nature:** Natural systems showing similar patterns.

---

### 🔹 Real-World Applications

| Application | Industry | Impact |
|---|---|---|
| Optimisation systems | Engineering | Better efficiency |
| Predictive models | AI & Finance | Smarter decisions |
| Diagnostics | Healthcare | Faster results |

---

### 🔹 Quick Revision Points ⚡
- ✅ Core principle + governing rules + measurable outcomes
- ✅ Useful across science and engineering
- ✅ Helps connect theory with practice
- ✅ Important for exams and understanding
- ✅ Forms a base for advanced study

---

### 🔹 5 Exam Questions with Answers

**Q1. Define {topic}.**  
> {topic} is a foundational concept that explains how certain elements behave and interact.

**Q2. Why is {topic} important?**  
> It helps explain systems clearly and supports problem solving.

**Q3. Give one real-world example.**  
> A common example is its role in modern technology.

**Q4. What are its main components?**  
> Core elements, governing rules, and measurable outcomes.

**Q5. How is it useful in exams?**  
> It is often tested through definitions, examples, and applications.
"""

DEMO_SUMMARY = """\
## 📝 Summary: {topic}

### Core Idea
{topic} is a foundational concept involving key principles, practical uses, and theoretical understanding.

### Main Points
- **Definition**: A systematic principle within a subject
- **Key Laws**: Follows consistent rules
- **Scale**: Useful from small to large systems
- **Relevance**: Important in science, technology, and real life

### Critical Takeaways
1. Learn the basics first.
2. Connect theory to examples.
3. Use revision points for exams.
4. Applications help understanding.
5. Practice improves memory.

### Memory Hook 🧠
> Think of {topic} as the grammar of its field.
"""

DEMO_QUIZ = [
    ("What is the fundamental definition of {topic}?",
     "{topic} is a core principle that explains how elements interact under defined conditions."),
    ("Name two real-world applications of {topic}.",
     "Engineering optimisation and predictive modelling."),
    ("How does {topic} contribute to technology?",
     "It provides the basis for designing efficient and reliable systems."),
    ("What are the key components that define {topic}?",
     "Core elements, governing rules, and measurable outcomes."),
    ("Why is {topic} considered foundational?",
     "Because it supports more advanced ideas and practical applications."),
    ("Give one analogy for {topic}.",
     "It is like a recipe with ingredients, rules, and results."),
    ("What happens if {topic} is misunderstood?",
     "It can lead to wrong analysis or poor system design."),
    ("How does {topic} appear in nature?",
     "Many natural systems display its patterns and principles."),
]


def demo_teach(topic: str) -> str:
    return DEMO_TEACH.format(topic=topic)


def demo_summary(topic: str, notes: str) -> str:
    base = DEMO_SUMMARY.format(topic=topic)
    if notes.strip():
        snippet = textwrap.shorten(notes, width=300, placeholder="...")
        base += f"\\n\\n### Notes Preview\\n> {snippet}"
    return base


def demo_quiz(topic: str) -> list[tuple[str, str]]:
    selected = random.sample(DEMO_QUIZ, 5)
    return [(q.format(topic=topic), a.format(topic=topic)) for q, a in selected]


# ════════════════════════════════════════════════════════════════════════════
#  GEMINI MODE
# ════════════════════════════════════════════════════════════════════════════

def gemini_call(api_key: str, prompt: str) -> str:
    if not GEMINI_OK:
        return "❌ google-generativeai not installed. Run: pip install google-generativeai"
    try:
        genai.configure(api_key=api_key)
        model = genai.GenerativeModel("gemini-2.0-flash")
        resp = model.generate_content(prompt)
        return resp.text
    except Exception as e:
        return f"❌ Gemini API error: {e}"


def gemini_teach(api_key: str, topic: str, notes: str) -> str:
    context = f"\\n\\nAdditional context/notes from the student:\\n{truncate(notes)}" if notes.strip() else ""
    prompt = f'''You are an expert teacher. Explain the topic "{topic}" completely for a student in simple, engaging language.{context}

Structure your response with these clearly labeled sections using markdown:
1. **Introduction** — why this topic matters
2. **Definition** — clear, simple definition
3. **Detailed Explanation** — thorough breakdown with sub-points
4. **Key Important Points** — 5 bullet points
5. **Easy Examples** — 3 relatable real-world examples
6. **Real-World Applications** — table with Application, Industry, Impact
7. **Quick Revision Points** — 5 checkmark bullets for last-minute review
8. **5 Exam Questions with Answers** — numbered Q&A format

Use emojis, bold text, and markdown tables to make it visually rich and student-friendly.'''
    return gemini_call(api_key, prompt)


def gemini_summary(api_key: str, topic: str, notes: str) -> str:
    content = f'Topic: "{topic}"'
    if notes.strip():
        content += f"\\n\\nNotes:\\n{truncate(notes)}"
    prompt = f'''Summarize the following study material clearly and concisely for a student preparing for exams.

{content}

Include:
- A one-paragraph core summary
- 5 main bullet points
- Key terms with brief definitions
- A memorable analogy or memory hook
- 3 critical takeaways

Format beautifully with markdown headings and bullet points.'''
    return gemini_call(api_key, prompt)


def gemini_quiz(api_key: str, topic: str, notes: str) -> str:
    context = f"\\n\\nNotes:\\n{truncate(notes)}" if notes.strip() else ""
    prompt = f'''Generate 8 quiz questions with detailed answers about "{topic}".{context}

For each question:
- Vary difficulty: 2 easy, 3 medium, 3 hard
- Include MCQ, short-answer, and application-based types
- Provide a full, well-explained answer

Format each as:
**Q[N] [Type] — [Difficulty]**
Question text...
> **Answer:** Detailed answer here...

Use markdown formatting throughout.'''
    return gemini_call(api_key, prompt)


# ════════════════════════════════════════════════════════════════════════════
#  RENDER HELPERS
# ════════════════════════════════════════════════════════════════════════════

def render_teach_demo(topic: str) -> None:
    st.markdown(demo_teach(topic))


def render_summary_demo(topic: str, notes: str) -> None:
    st.markdown(demo_summary(topic, notes))


def render_quiz_demo(topic: str) -> None:
    questions = demo_quiz(topic)
    for i, (q, a) in enumerate(questions, 1):
        st.markdown(f"""
<div class="quiz-card">
  <div class="quiz-q">Q{i}. {q}</div>
  <div class="quiz-a">💡 {a}</div>
</div>
""", unsafe_allow_html=True)


def render_gemini_output(text: str) -> None:
    st.markdown(text)


# ════════════════════════════════════════════════════════════════════════════
#  SIDEBAR
# ════════════════════════════════════════════════════════════════════════════

with st.sidebar:
    st.markdown("""
    <div style='text-align:center; padding: 1rem 0 0.5rem;'>
      <span style='font-family:Syne,sans-serif; font-size:1.3rem; font-weight:800;
                   background:linear-gradient(90deg,#a5b4fc,#f9a8d4);
                   -webkit-background-clip:text; -webkit-text-fill-color:transparent;'>
        ⚙️ Settings
      </span>
    </div>
    """, unsafe_allow_html=True)

    st.divider()

    mode = st.radio(
        "**Mode**",
        ["🎭 Demo Mode", "🤖 Gemini AI Mode"],
        help="Demo Mode works offline. Gemini Mode requires a Google API key."
    )

    gemini_key = ""
    if mode == "🤖 Gemini AI Mode":
        gemini_key = st.text_input(
            "Google Gemini API Key",
            type="password",
            placeholder="AIza...",
            help="Get a free key at aistudio.google.com"
        )
        if gemini_key:
            st.markdown('<span class="chip chip-ok">✓ Key entered</span>', unsafe_allow_html=True)
        else:
            st.markdown('<span class="chip chip-warn">⚠ Key required</span>', unsafe_allow_html=True)

    st.divider()
    st.markdown("**Library Status**")

    pypdf_status = "chip-ok ✓ pypdf" if PYPDF_OK else "chip-warn ✗ pypdf"
    docx_status = "chip-ok ✓ python-docx" if DOCX_OK else "chip-warn ✗ python-docx"
    gem_status = "chip-ok ✓ genai" if GEMINI_OK else "chip-warn ✗ genai"

    for s in [pypdf_status, docx_status, gem_status]:
        chip_class, label = s.split(" ", 1)
        st.markdown(f'<span class="chip {chip_class}">{label}</span>', unsafe_allow_html=True)

    st.divider()
    st.markdown("""
    <div style='color:rgba(255,255,255,0.55); font-size:0.72rem; line-height:1.6;'>
      Stack: Python · Streamlit · Gemini
    </div>
    """, unsafe_allow_html=True)


# ════════════════════════════════════════════════════════════════════════════
#  HERO HEADER
# ════════════════════════════════════════════════════════════════════════════

st.markdown("""
<div class="hero">
  <div class="hero-badge">🏆 SMART STUDY TOOL</div>
  <h1>AI Study Notes Explainer</h1>
  <p>Your personal AI tutor — paste notes, upload files, or just enter a topic. Get full explanations, smart summaries, and exam-ready quizzes in seconds.</p>
  <div class="hero-pills">
    <span class="pill">📖 Teach Me</span>
    <span class="pill">📝 Summarize</span>
    <span class="pill">❓ Quiz Generator</span>
    <span class="pill">📄 PDF · DOCX · TXT</span>
    <span class="pill">🤖 Gemini AI</span>
  </div>
</div>
""", unsafe_allow_html=True)


# ════════════════════════════════════════════════════════════════════════════
#  MAIN LAYOUT
# ════════════════════════════════════════════════════════════════════════════

left_col, right_col = st.columns([1, 1.6], gap="large")

with left_col:
    st.markdown('<div class="card"><div class="card-title">🎯 Topic</div>', unsafe_allow_html=True)
    topic = st.text_input(
        "Enter the topic you want to study",
        placeholder="e.g. Newton's Laws of Motion, Photosynthesis, Recursion…",
        label_visibility="collapsed",
    )
    st.markdown("</div>", unsafe_allow_html=True)

    st.markdown('<div class="card"><div class="card-title">📁 Upload Notes (optional)</div>', unsafe_allow_html=True)
    uploaded_files = st.file_uploader(
        "Upload TXT, PDF, or DOCX files",
        type=["txt", "pdf", "docx"],
        accept_multiple_files=True,
        label_visibility="collapsed",
    )

    all_file_text = ""
    if uploaded_files:
        for uf in uploaded_files:
            extracted = extract_text_from_file(uf)
            all_file_text += f"\\n\\n--- {uf.name} ---\\n{extracted}"

        st.markdown(
            f'<span class="chip chip-ok">✓ {len(uploaded_files)} file(s) loaded</span>',
            unsafe_allow_html=True,
        )

        with st.expander("📄 Preview extracted text"):
            st.markdown(
                f'<div class="preview-box">{all_file_text[:1500]}{"…" if len(all_file_text) > 1500 else ""}</div>',
                unsafe_allow_html=True,
            )
    st.markdown("</div>", unsafe_allow_html=True)

    st.markdown('<div class="card"><div class="card-title">✏️ Paste Notes (optional)</div>', unsafe_allow_html=True)
    pasted_notes = st.text_area(
        "Paste your notes here",
        placeholder="Paste any notes, textbook content, or context here…",
        height=140,
        label_visibility="collapsed",
    )
    st.markdown("</div>", unsafe_allow_html=True)

    combined_notes = (pasted_notes + "\\n" + all_file_text).strip()

    if combined_notes:
        char_count = len(combined_notes)
        st.markdown(
            f'<span class="chip chip-info">📊 {char_count:,} chars of context loaded</span>',
            unsafe_allow_html=True,
        )

    st.markdown("<br>", unsafe_allow_html=True)

    st.markdown(
        '<div class="card-title" style="color:#c7d2fe; font-size:0.8rem; font-weight:700; letter-spacing:0.1em; text-transform:uppercase; margin-bottom:0.7rem;">⚡ Choose an Action</div>',
        unsafe_allow_html=True
    )

    btn_teach = st.button("📖  Teach Me Completely", use_container_width=True)
    btn_summary = st.button("📝  Summarize My Notes", use_container_width=True)
    btn_quiz = st.button("❓  Generate Quiz Questions", use_container_width=True)


with right_col:
    if "output" not in st.session_state:
        st.session_state.output = None
    if "out_type" not in st.session_state:
        st.session_state.out_type = None

    if btn_teach or btn_summary or btn_quiz:
        if not topic.strip():
            st.warning("⚠️ Please enter a topic first.")
        else:
            is_gemini = mode == "🤖 Gemini AI Mode"
            if is_gemini and not gemini_key.strip():
                st.error("🔑 Please enter your Gemini API key in the sidebar.")
            else:
                with st.spinner("🤖 AI is thinking…"):
                    if btn_teach:
                        st.session_state.out_type = "teach"
                        st.session_state.output = (
                            gemini_teach(gemini_key, topic, combined_notes)
                            if is_gemini else "demo_teach"
                        )
                    elif btn_summary:
                        st.session_state.out_type = "summary"
                        st.session_state.output = (
                            gemini_summary(gemini_key, topic, combined_notes)
                            if is_gemini else "demo_summary"
                        )
                    elif btn_quiz:
                        st.session_state.out_type = "quiz"
                        st.session_state.output = (
                            gemini_quiz(gemini_key, topic, combined_notes)
                            if is_gemini else "demo_quiz"
                        )

    if st.session_state.output and topic.strip():
        labels = {
            "teach": ("📖 Full Explanation", "Teach Me"),
            "summary": ("📝 Notes Summary", "Summarize"),
            "quiz": ("❓ Quiz Questions", "Quiz Gen"),
        }
        title_text, tag_text = labels.get(st.session_state.out_type, ("Output", "AI"))
        is_gemini_out = mode == "🤖 Gemini AI Mode" and gemini_key.strip()
        engine_tag = "Gemini AI" if is_gemini_out else "Demo Mode"

        st.markdown(f"""
        <div class="output-wrap">
          <div class="output-header">
            <span class="output-title">{title_text}: <em style='color:#c4b5fd; font-style:normal; font-weight:700;'>{topic}</em></span>
            <span class="output-tag">{tag_text}</span>
            <span style='font-size:0.78rem; color:#ffffff; font-weight:700; margin-left:0.4rem;'>
              ⚙ {engine_tag}
            </span>
          </div>
        """, unsafe_allow_html=True)

        otype = st.session_state.out_type
        output_val = st.session_state.output

        if otype == "quiz" and output_val == "demo_quiz":
            render_quiz_demo(topic)
        elif output_val in ("demo_teach", "demo_summary"):
            if output_val == "demo_teach":
                render_teach_demo(topic)
            else:
                render_summary_demo(topic, combined_notes)
        else:
            render_gemini_output(output_val)

        st.markdown("</div>", unsafe_allow_html=True)

        if output_val == "demo_teach":
            export_text = demo_teach(topic)
        elif output_val == "demo_summary":
            export_text = demo_summary(topic, combined_notes)
        elif output_val == "demo_quiz":
            qs = demo_quiz(topic)
            export_text = "\\n\\n".join(f"Q{i}. {q}\\nA: {a}" for i, (q, a) in enumerate(qs, 1))
        else:
            export_text = output_val

        st.download_button(
            "⬇️ Download as Markdown",
            data=export_text,
            file_name=f"{topic.replace(' ', '_')}_{otype}.md",
            mime="text/markdown",
            use_container_width=True,
        )

    else:
        st.markdown("""
        <div class="output-wrap" style="min-height:420px; display:flex; align-items:center; justify-content:center; flex-direction:column; text-align:center;">
          <div style="font-size:3.5rem; margin-bottom:1rem;">🧠</div>
          <div style="font-family:'Syne',sans-serif; font-size:1.2rem; font-weight:700; color:#a5b4fc; margin-bottom:0.5rem;">
            Ready to Learn
          </div>
          <div style="color:rgba(255,255,255,0.72); font-size:0.95rem; max-width:320px; line-height:1.7;">
            Enter a topic on the left, optionally upload your notes, then choose an action to get started.
          </div>
          <div style="margin-top:2rem; display:flex; gap:1rem; flex-wrap:wrap; justify-content:center;">
            <span class="pill">📖 Teach Me</span>
            <span class="pill">📝 Summarize</span>
            <span class="pill">❓ Quiz Me</span>
          </div>
        </div>
        """, unsafe_allow_html=True)


# ════════════════════════════════════════════════════════════════════════════
#  FOOTER
# ════════════════════════════════════════════════════════════════════════════

st.divider()
st.markdown("""
<div style="text-align:center; padding:1.2rem 0; color:rgba(255,255,255,0.35); font-size:0.78rem;">
  <strong style="color:rgba(255,255,255,0.55);">AI Study Notes Explainer</strong>
  &nbsp;·&nbsp; Built with ❤️ using Streamlit & Google Gemini
</div>
""", unsafe_allow_html=True)