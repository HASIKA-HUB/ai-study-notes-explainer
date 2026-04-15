# 🧠 AI Study Notes Explainer

> **Google Hack2Skill PromptWars Edition**  
> A premium AI-powered study tool that teaches, summarises, and quizzes students on any topic.

[![Streamlit](https://img.shields.io/badge/Built%20with-Streamlit-FF4B4B?style=flat-square&logo=streamlit)](https://streamlit.io)
[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?style=flat-square&logo=python)](https://python.org)
[![Gemini](https://img.shields.io/badge/Powered%20by-Google%20Gemini-4285F4?style=flat-square&logo=google)](https://aistudio.google.com)

---

## ✨ Features

| Feature | Description |
|---|---|
| 📖 **Teach Me Completely** | Full explanation with intro, definition, examples, applications, revision points & 5 exam Q&As |
| 📝 **Summarize Notes** | Crisp, exam-ready summary with key terms, bullet points & a memory hook |
| ❓ **Quiz Generator** | 8 varied quiz questions (easy → hard) with full model answers |
| 📁 **File Upload** | Supports TXT, PDF, and DOCX — multiple files at once |
| ✏️ **Paste Notes** | Drop in raw text alongside uploads |
| 🎭 **Demo Mode** | Works fully offline — no API key needed |
| 🤖 **Gemini AI Mode** | Powered by Google Gemini 1.5 Flash |
| ⬇️ **Export** | Download any output as a Markdown file |

---

## 🚀 Quick Start

### 1. Clone the repository
```bash
git clone https://github.com/your-username/ai-study-notes-explainer.git
cd ai-study-notes-explainer
```

### 2. Install dependencies
```bash
pip install -r requirements.txt
```

### 3. Run the app
```bash
streamlit run app.py
```

The app opens automatically at `http://localhost:8501`

---

## 🔑 Getting a Free Gemini API Key

1. Go to [aistudio.google.com](https://aistudio.google.com)
2. Sign in with your Google account
3. Click **"Get API Key"** → **"Create API Key"**
4. Copy the key and paste it in the app's sidebar

> **Note:** Demo Mode works without any API key. Perfect for testing!

---

## 🗂️ Project Structure

```
ai-study-notes-explainer/
├── app.py              ← Main Streamlit application
├── requirements.txt    ← Python dependencies
└── README.md           ← This file
```

---

## 🖥️ Usage Guide

### Step-by-step:
1. **Enter a topic** in the topic input box (e.g. *"Photosynthesis"*, *"Recursion"*, *"Newton's Laws"*)
2. **Optionally upload notes** as TXT, PDF, or DOCX files
3. **Optionally paste notes** in the text area
4. **Choose your mode** in the sidebar (Demo or Gemini AI)
5. **Click an action button**:
   - 📖 *Teach Me Completely* — full structured lesson
   - 📝 *Summarize My Notes* — condensed summary
   - ❓ *Generate Quiz Questions* — exam preparation
6. **Download the output** as a Markdown file

---

## 🧪 Demo Mode

Demo Mode generates **high-quality, realistic sample content** without any API call. It's great for:
- Testing the app
- Offline use
- Demonstrating the product

All demo content is dynamically populated with your topic name.

---

## 🤖 AI Output Quality

When using Gemini AI Mode, the **"Teach Me Completely"** output includes:

- ✅ Introduction & motivation
- ✅ Clear definition
- ✅ Detailed explanation with sub-points
- ✅ 5 key important points
- ✅ 3 relatable examples
- ✅ Real-world applications table
- ✅ Quick revision bullet points
- ✅ 5 exam questions with model answers

---

## 📦 Dependencies

| Package | Purpose |
|---|---|
| `streamlit` | Web app framework |
| `pypdf` | PDF text extraction |
| `python-docx` | DOCX text extraction |
| `google-generativeai` | Google Gemini API client |

---

## 🎨 Design Highlights

- **Dark cosmic theme** — deep indigo/violet gradient palette
- **Syne + DM Sans** typography — professional, modern, distinctive
- **Glassmorphism cards** — subtle borders, soft shadows
- **Gradient action buttons** — purple, cyan, pink per action
- **Responsive two-column layout** — input left, output right
- **Animated hover states** — polished micro-interactions

---

## 📝 License

MIT License — free to use, modify, and distribute.

---

## 🏆 Hack2Skill PromptWars

This project was built as part of **Google Hack2Skill PromptWars 2025**, demonstrating the power of prompt engineering and AI integration in educational tools.

> *"Learning shouldn't be hard. Let AI make it easy."*
