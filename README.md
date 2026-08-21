# 🎓 Thesis Formatter Web App

An offline, interactive Streamlit web application that audits Microsoft Word documents (`.docx`) against thesis and research report formatting standards and provides one-click in-memory automated fixing and downloads.

---

## ✨ Features

- **📑 Configurable Formatting Rules & Academic Presets**:
  - **Presets**: *Generic Thesis (1in, TNR 12, 1.5 spacing)*, *APA Format*, *IEEE Format*, and *Custom*.
  - **Font Family & Size**: Times New Roman, Arial, Calibri, Cambria, or any custom font; selectable 8–24pt.
  - **Line Spacing**: 1.0, 1.15, 1.5, 2.0, or custom multiplier.
  - **Page Margins**: Configurable from 0.5" to 2.0" on all four sides.
  - **Headings**: Heading 1 font size (10–32pt) and bold toggles.
  - **Footer Page Numbers**: Dynamic Word XML `PAGE` field check and injection toggle.
- **🔍 Comprehensive Audit Reporting**:
  - Numbered list of violations pinpointing exact paragraph index and text snippets.
  - Rule compliance badges and document statistics.
- **⚡ One-Click In-Memory Auto-Fixing**:
  - Automatically corrects margins, paragraph fonts, line spacing, headings, and footer page numbers.
  - Works entirely in memory using `io.BytesIO()` (no files saved to disk).
- **📥 Direct Download**:
  - Export the corrected `.docx` with filename prefixed as `formatted_<filename>.docx`.
- **🧪 Built-in Test Sample Generator**:
  - Download a sample `.docx` with intentional formatting violations from the sidebar to test all features immediately.

---

## 🛠️ Installation & Setup

1. **Clone the repository**:
   ```bash
   git clone https://github.com/AnjaliJeswani/thesis-formatter.git
   cd thesis-formatter
   ```

2. **Install dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

3. **Run the Streamlit application**:
   ```bash
   streamlit run thesis_formatter.py
   ```

4. Open your browser at `http://localhost:8501`.

---

## 🧪 Running Automated Tests

Run the included test suite to verify auditing and auto-fixing across presets and custom rules:

```bash
python test_formatter.py
```

---

## 🔒 Privacy & Offline Operation

This application runs 100% locally and offline without external API calls or LLM dependencies. All document processing is handled in-memory using `python-docx`.
