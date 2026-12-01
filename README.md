# Archive+ | AI SmartArchive

**AI-powered document intelligence for Arabic and English archives.**

Archive+ is a Python-based document intelligence prototype designed to turn scanned and digital documents into searchable, interactive knowledge. It combines bilingual OCR, natural language processing, sensitive-data flagging, full-text retrieval and document-grounded AI question answering.

## Key features

- Arabic and English OCR for scanned PDFs using PaddleOCR.
- Text extraction from Word (.docx) and Excel (.xlsx).
- Batch document ingestion and page-level indexing.
- Arabic text normalization, word segmentation and OCR quality checks.
- Arabic named entity recognition (NER) and date/number extraction.
- Rule-based sensitive-data detection and confidentiality flagging.
- Full-text search using Whoosh with Arabic normalization.
- Retrieval-augmented generation (RAG) using retrieved document excerpts.
- Interactive document viewer with source-page references.
- Optional Claude, Gemini and local Ollama backends, with extracted-text fallback when generation is unavailable.

## System architecture

```mermaid
flowchart TD
    A[PDF / Word / Excel] --> B[OCR or text extraction]
    B --> C[Text cleaning and quality checks]
    C --> D[Entity extraction and sensitive-data flagging]
    D --> E[SQLite metadata and Whoosh full-text index]
    Q[User question] --> F[Full-text retrieval]
    E --> F
    F --> G[Retrieved document excerpts]
    G --> H[Configured LLM or extractive fallback]
    H --> I[Answer and source references]
```

## Technology stack

| Component | Technology |
| --- | --- |
| Application and interface | Python, Streamlit |
| OCR | PaddleOCR, pdf2image |
| NLP | Hugging Face Transformers, PyTorch, pyspellchecker |
| Search | Whoosh |
| Storage | SQLite |
| Office document processing | python-docx, openpyxl |
| AI backends | Ollama, optional Claude and Gemini APIs |

## Getting started

Clone the repository (replace `YOUR-USERNAME` with the repository owner's GitHub username):

```bash
git clone https://github.com/YOUR-USERNAME/AI-SmartArchive.git
cd AI-SmartArchive
python -m venv .venv
```

Activate the virtual environment (`.venv\Scripts\activate` on Windows or `source .venv/bin/activate` on macOS/Linux).

Install dependencies:

```bash
pip install -r requirements.txt
```

Install Poppler separately and ensure its executables are available on PATH. OCR and NER models may require initial downloads. Dependency versions should be validated against the original development environment.

For optional local question answering, install Ollama and download a compatible model, for example:

```bash
ollama pull qwen2.5
```

Copy `.env.example` to `.env` and configure `OLLAMA_MODEL=qwen2.5`. Leave cloud API keys unset for local-only generation.

Start the application:

```bash
streamlit run app.py
```

## Usage

1. Upload supported documents using the dashboard.
2. Allow the system to extract text, perform quality checks, flag potential sensitive data and build its index.
3. Ask a question across the archive, or open an individual document for focused question answering.
4. Review the retrieved excerpts and source-page references. Verify answers against original documents.

## Privacy and limitations

This is a prototype, not a certified security or compliance solution. Confidentiality labels are heuristic flags, not access controls. OCR, entity detection and generated answers can be inaccurate. Cloud LLM backends transmit retrieved document excerpts to the selected provider; use local-only configuration for sensitive workflows and validate network isolation separately. Local operation requires models and dependencies to be provisioned in advance. Do not commit API keys, private documents, populated databases or search indexes.

## Potential applications

- Government and enterprise document archives
- Administrative document retrieval
- Arabic and English document digitization
- Internal knowledge discovery and document review

## Project status

Research and development prototype. Feedback and suggestions are welcome.
