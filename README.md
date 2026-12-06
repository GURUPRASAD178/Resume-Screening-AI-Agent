# AI Resume Screening Agent

[![Streamlit](https://img.shields.io/badge/Built%20with-Streamlit-FF4B4B?logo=streamlit&logoColor=white)](https://streamlit.io/)
[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![License](https://img.shields.io/badge/License-TBD-lightgrey)](#license)

**An explainable, human-in-the-loop resume screening workspace for ranking candidates against a job description.**

Upload PDF or DOCX resumes, configure the scoring model, compare candidates, manage recruitment stages, generate interview questions, and export professional reports - all through a local Streamlit interface.

---

## Highlights

- **Multi-resume analysis** for PDF and DOCX files
- **Transparent suitability scoring** with configurable skill, semantic, and experience weights
- **Candidate profile extraction** for name, email, phone, education, experience, and skills
- **Side-by-side comparisons** with interactive Plotly visualizations
- **Candidate-specific interview prompts** based on matched skills and gaps
- **AI agent** for evidence-grounded recruiter assistance with confirmation-gated record updates
- **Agent scorecards** for structured strengths, gaps, unknowns, and interview priorities
- **Agent tool trace** to make tool-driven reasoning and evidence use inspectable
- **Human-approved update audit trail** for confirmed candidate status and note changes
- **Voice features** for spoken summaries, interview questions, assistant responses, and voice prompts
- **Local recruitment pipeline** with statuses and recruiter notes
- **Consolidated exports** as PDF, Excel, and CSV
- **Human oversight first**: scores support decisions but do not replace recruiter judgment

---

## How It Works

```text
PDF / DOCX Resume ──> Text Extraction ──> Candidate Profile
                                                |
                                                v
Job Description ────> Skills + Experience ---> Weighted Ranking
                                                |
                                                v
                      Candidate Dashboard + Reports + Shortlist
```

1. Enter a job title and paste the job description.
2. Upload one or more PDF or DOCX resumes.
3. Adjust the scoring weights or enable optional embeddings.
4. Analyze the resumes and review each candidate's score breakdown.
5. Compare candidates, prepare interview questions, update pipeline stages, and export reports.

---

## Scoring Model

The overall score is normalized to a maximum of 100.

| Component | Default weight | What it measures |
|---|---:|---|
| Skill coverage | 50 | Required tracked skills found in the resume |
| Semantic relevance | 35 | Similarity between the job description and resume |
| Experience evidence | 15 | Extracted experience relative to the requirement |

Weights are fully configurable. If the job description does not state a required number of years, the experience weight is redistributed to skill coverage.

### Semantic analysis

- **Sentence Transformers** can use `all-MiniLM-L6-v2` for embedding-based similarity.
- The first embeddings run downloads the model.
- **TF-IDF with cosine similarity** is used as the automatic fallback when embeddings are unavailable.

---

## Application Views

| View | Purpose |
|---|---|
| **Screen resumes** | Upload resumes, configure scoring, and review ranked results |
| **Compare candidates** | Compare shortlisted candidates and shared skills |
| **Interview assistant** | Generate candidate-specific technical, gap, and behavioral questions |
| **Candidate database** | Manage pipeline stages and private recruiter notes |
| **Reports & exports** | Download PDF, Excel, and CSV reports |
| **Methodology** | Review scoring logic, limitations, and responsible-use guidance |

---

## Tech Stack

- **Interface:** Streamlit
- **Data:** Pandas, SQLite
- **Visualization:** Plotly
- **Document parsing:** PyPDF, python-docx
- **Similarity:** scikit-learn TF-IDF; optional sentence-transformers
- **Exports:** ReportLab and openpyxl

---

## Getting Started

### 1. Clone the repository

```powershell
git clone https://github.com/GURUPRASAD178/Resume-Screening-AI-Agent.git
cd Resume-Screening-AI-Agent
```

### 2. Create a virtual environment

```powershell
py -m venv .venv
.venv\Scripts\Activate.ps1
```

### 3. Install dependencies

```powershell
py -m pip install --upgrade pip
py -m pip install streamlit pandas plotly pypdf python-docx scikit-learn reportlab openpyxl
```

For optional embedding support:

```powershell
py -m pip install sentence-transformers
```

### 4. Run the application

```powershell
py -m streamlit run app.py
```

Open the local URL shown by Streamlit, usually `http://localhost:8501`.

### Optional AI Agent

The **AI Agent** defaults to a local Ollama server, using a model with tool-calling support. No OpenAI API key is needed for local chat. An OpenAI-compatible remote provider remains available as an opt-in alternative by setting `AI_PROVIDER=openai` or choosing it in the AI Agent tab.

For local development, install [Ollama](https://ollama.com/), start its local server, and download a model that supports tool calling:

```powershell
ollama pull qwen3:8b
$env:OLLAMA_BASE_URL = "http://localhost:11434/v1"
$env:OLLAMA_MODEL = "qwen3:8b"
py -m streamlit run app.py
```

Ollama defaults to `http://localhost:11434/v1` and `qwen3:8b`; setting these environment variables is optional unless you use a different local endpoint or model. You can also set `AI_PROVIDER=ollama` explicitly. Local mode sends prompts and candidate information to your Ollama server. Model availability and performance depend on your machine.

### Optional remote provider

The remote provider uses an OpenAI-compatible Chat Completions endpoint. Set `AI_PROVIDER=openai` to select it. These optional remote-provider settings can go in a `.env` file in the project root; the app loads `.env` automatically, and it should never be committed.

| Variable | Purpose | Default |
|---|---|---|
| `OPENAI_API_KEY` | API key for the remote provider (required only when selected) | None |
| `OPENAI_BASE_URL` | Provider API base URL | `https://api.openai.com/v1` |
| `OPENAI_MODEL` | Provider model name; it must support tool calling | `gpt-4o-mini` |
| `OPENAI_TRANSCRIPTION_MODEL` | Audio transcription model used for recorded prompts | `whisper-1` |

PowerShell example for the current terminal session:

```powershell
$secureKey = Read-Host "AI provider API key" -AsSecureString
$env:OPENAI_API_KEY = [System.Net.NetworkCredential]::new("", $secureKey).Password
Remove-Variable secureKey
$env:OPENAI_BASE_URL = "https://api.openai.com/v1"
$env:OPENAI_MODEL = "gpt-4o-mini"
py -m streamlit run app.py
```

The local provider does not require an API key unless your Ollama server is configured to require one. Ensure the selected model supports OpenAI-compatible tool calling. Voice transcription remains available only through the configured remote transcription provider; local chat itself does not send requests to that provider.

In the AI Agent tab, enable the data-sharing consent checkbox before sending a prompt. The provider may receive the prompt, job description, candidate names, screening summaries, and only the resume excerpts requested by the agent. Review the provider's data-handling terms before use. The agent cannot set a candidate to **Not selected**; any other proposed status or recruiter-note change must be explicitly confirmed in the interface before it is saved. Candidate decisions remain the recruiter's responsibility.

The agent plans the minimum evidence needed for a request, separates observed evidence from inference and uncertainty, and exposes a tool-use trace for review. Structured candidate scorecards summarize strengths, gaps, experience evidence, and interview priorities without making an automatic hiring decision. Confirmed candidate updates are recorded in the local `agent_audit` table with a timestamp and human-confirmation marker.

You can enter the API key directly in the **AI provider configuration** expander. It is password-masked and kept only in the Streamlit session; do not paste keys into source code or commit them. For server-managed deployments, you can instead set `OPENAI_API_KEY`, `OPENAI_BASE_URL`, `OPENAI_MODEL`, and `OPENAI_TRANSCRIPTION_MODEL` as environment variables or Streamlit secrets.

### Voice Features

- Use the **Listen** controls to read top-candidate summaries, interview questions, and AI assistant responses aloud through browser speech synthesis.
- Use **Record a voice prompt** in the AI Agent tab to dictate a prompt. Transcription is sent to the configured OpenAI-compatible `/audio/transcriptions` endpoint only after consent and when you select **Transcribe and send voice prompt**; local Ollama mode does not provide voice transcription.
- Browser speech playback requires a browser with Web Speech API support. Voice dictation uses the provider model configured by `OPENAI_TRANSCRIPTION_MODEL`; it does not run locally.

---

## Project Structure

```text
.
├── app.py          # Streamlit interface and screening pipeline
├── screening.db    # Local SQLite candidate database
└── README.md       # Project documentation
```

---

## Data and Privacy

Candidate information is saved locally in `screening.db`, including names, contact details, resume text, extracted skills, recruitment status, and recruiter notes.

- Use only for authorized recruitment workflows.
- Use only job-related criteria.
- Do not infer protected characteristics or make proxies for them.
- Verify resume claims against the source documents.
- Secure the database and apply an appropriate retention and deletion policy.
- Keep qualified humans responsible for hiring decisions.
- Do not reject candidates solely because of an automated score.

---

## Known Limitations

- Resume parsing is heuristic and complex layouts may be parsed incorrectly.
- Scanned PDFs require OCR because text extraction alone may produce no usable content.
- Extracted experience is an estimate when it must be derived from date ranges.
- Interview questions are template-generated; they are not produced by a hosted LLM.
- Scores are decision-support indicators, not predictions of job performance.

---


