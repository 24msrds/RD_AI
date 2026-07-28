<div align="center">
<img src="https://raw.githubusercontent.com/24msrds/RD_AI/main/ai.png" width="120" alt="RD AI Logo"/>

# RD AI
### Multi-Modal AI Assistant — Free & Open Source

[![Live Demo](https://img.shields.io/badge/Live%20Demo-Online-10a37f?style=for-the-badge&logoColor=white)](https://rahul-dominick-7.streamlit.app)
[![GitHub](https://img.shields.io/badge/GitHub-24msrds%2FRD__AI-181717?style=for-the-badge&logo=github&logoColor=white)](https://github.com/24msrds/RD_AI)
[![Built by](https://img.shields.io/badge/Built%20by-Rahul%20Dominick-10a37f?style=for-the-badge)](https://github.com/24msrds)

![Python](https://img.shields.io/badge/Python-3776AB?style=flat&logo=python&logoColor=white)
![Streamlit](https://img.shields.io/badge/Streamlit-FF4B4B?style=flat&logo=streamlit&logoColor=white)
![Groq](https://img.shields.io/badge/Groq-LLaMA-00A67E?style=flat&logoColor=white)
![SQLite](https://img.shields.io/badge/SQLite-003B57?style=flat&logo=sqlite&logoColor=white)

</div>

---

## 📸 Screenshots

<div align="center">

![RD AI Welcome Screen](https://raw.githubusercontent.com/24msrds/RD_AI/main/ai.png)
![RD AI Chat](https://raw.githubusercontent.com/24msrds/RD_AI/main/image.png)

</div>

---

## ✨ What is RD AI?

RD AI is a free, premium-grade multi-modal AI assistant built with Streamlit and powered by Groq's ultra-fast LLaMA models. It combines live web search, image vision, document processing, and conversational AI into one seamless dark-themed interface.

**🔗 Live App:** [rahul-dominick-7.streamlit.app](https://rahul-dominick-7.streamlit.app)

---

## 🚀 Features

| Feature | Description |
|---------|-------------|
| 🌐 Live Web Search | Real-time RAG pipeline — DuckDuckGo + Wikipedia + DDG Instant |
| 👁️ Image Vision | Upload any image for full AI analysis using LLaMA 4 Scout |
| 📄 Document Processing | PDF, DOCX, XLSX, CSV extraction and summarization |
| 💻 Code Expert | Write, debug and explain code in any language |
| 🧮 Math Solver | Equations, calculus, statistics, proofs |
| 🎙️ Voice Input | Browser-based speech recognition |
| 🔊 Voice Output | Text-to-speech reply reading |
| 🧠 Auto Memory | Remembers facts you share across the conversation |
| 📝 Chat History | Persistent sessions with SQLite, load and delete anytime |
| 🎨 6 Response Modes | Chat, Detailed, Concise, Code Expert, Creative, Research |

---

## 🛠 Tech Stack

| Layer | Technology |
|-------|-----------|
| Frontend | Streamlit + Custom HTML/CSS/JS |
| LLM | Groq — LLaMA 3.3 70B Versatile |
| Vision | Groq — LLaMA 4 Scout 17B |
| Search | DuckDuckGo Search + Wikipedia REST API |
| Database | SQLite |
| Language | Python 3.10+ |

---

## ⚙️ Setup & Run Locally

**1. Clone the repo**
```bash
git clone https://github.com/24msrds/RD_AI.git
cd RD_AI
```

**2. Install dependencies**
```bash
pip install -r requirements.txt
```

**3. Add your Groq API key**

Create `.streamlit/secrets.toml`:
```toml
GROQ_API_KEY = "your_groq_api_key_here"
```

Get your free key at: https://console.groq.com/keys

**4. Run the app**
```bash
streamlit run app.py
```
