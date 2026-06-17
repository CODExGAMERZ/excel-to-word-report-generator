# Linguistic Profiler and Document Report Generator

A unified command-line utility and Python suite that performs advanced Natural Language Processing (NLP) text analysis and compiles beautifully formatted Microsoft Word (`.docx`) executive reports from structured Excel data.

This tool merges **automated Excel-to-Word report generation** and **comparative linguistic profiling** (e.g., comparing human vs. AI-generated text) into a single, cohesive, publication-quality research and data analysis tool.

---

## Key Features

### 1. Comparative Linguistic & NLP Profiling
Processes JSON-based text datasets (categorized by tags like `original`/`human` or `sampled`/`ai`) to extract detailed language features:
*   **Structural Metrics:** Character count, word count, sentence count, paragraph count, average word length, and average sentence length.
*   **Stylometric Richness:** Lexical diversity (Type-Token Ratio) and Hapax Legomena ratio (words occurring only once).
*   **Readability Indices (via `textstat`):** Flesch Reading Ease, Flesch-Kincaid Grade Level, Gunning Fog Index, and SMOG Index.
*   **Sentiment Polarity (via `nltk` VADER):** Positive, negative, neutral, and compound scores.
*   **Affective Emotions (via `NRCLex`):** Categorized emotional profiles mapping 8 core emotions (anger, fear, anticipation, trust, surprise, sadness, joy, disgust) plus positive/negative affect.
*   **Excel Export:** Outputs a structured workbook containing an aggregate comparative summary sheet and detailed individual text profiling sheets.

### 2. Publication-Quality Word Report Generation
Reads any multi-sheet Excel file (such as standard business metrics or the exported linguistic analysis) and compiles a professional executive report:
*   **Executive Cover Page:** Displays document titles, descriptions, and automatic dataset metadata summaries.
*   **KPI Callout Panels:** Top highlight blocks displaying key data points and sizes.
*   **Custom Styled Tables:** Auto-fitted columns, deep-slate backgrounds for headers, alternating row colors, and custom border structures.
*   **Advanced Visualizations (via `matplotlib`):**
    *   *Linguistic reports:* Comparative side-by-side grouped bar charts for emotional intensity profiles and readability grade comparisons.
    *   *Business reports:* Horizontal metrics comparisons and variable distribution histograms.
*   **Layout Polish:** Professional navy/teal accent themes, page number pagination footers ("Page X of Y"), and clean section dividing rules.

---

## Installation & Setup

1.  **Clone the repository:**
    ```bash
    git clone https://github.com/CODExGAMERZ/excel-to-word-report-generator
    cd excel-to-word-report-generator
    ```

2.  **Create and activate a virtual environment:**
    ```bash
    # On Windows
    python -m venv venv
    .\venv\Scripts\activate

    # On macOS/Linux
    python3 -m venv venv
    source venv/bin/activate
    ```

3.  **Install dependencies:**
    ```bash
    pip install -r requirements.txt
    ```

    *Note: On module load, the tool automatically downloads necessary NLTK corpora (`punkt`, `punkt_tab`, `vader_lexicon`) for text analysis.*

---

## CLI Usage Guide

The utility is driven by the main CLI wrapper `main.py`.

### 1. Run the End-to-End Demo
To immediately test the entire pipeline (mock data generation, text analysis, and report compiling for both business and linguistic data):
```bash
python main.py demo
```
This produces:
*   `sample_data.xlsx` & `sample_data_report.docx` (Business reporting demo)
*   `sample_text_data.json`, `sample_text_analysis.xlsx`, and `sample_text_analysis_report.docx` (NLP evaluation demo)

### 2. Analyze Text Data (Linguistic Profiling)
To analyze raw text samples inside a JSON file and output computed statistics to Excel:
```bash
python main.py analyze --input your_texts.json --output analysis_results.xlsx
```
*   **Input JSON Format:** A dictionary mapping category names to lists of paragraphs:
    ```json
    {
      "human": [
        "First human text paragraph...",
        "Second human text paragraph..."
      ],
      "ai": [
        "First AI-generated text paragraph...",
        "Second AI-generated text paragraph..."
      ]
    }
    ```

### 3. Generate Word Reports
To compile a formatted Word report from any processed Excel workbook:
```bash
python main.py report --input dataset.xlsx --output executive_report.docx
```

### 4. Interactive GUI mode (File Picker)
If you run the script without any CLI arguments, it opens a GUI window to let you choose an Excel file for report building:
```bash
python main.py
```

---

## Project Structure

*   `main.py`: Main CLI entry point.
*   `linguistic_analyzer.py`: Module for performing text NLP and exporting computed metrics to Excel.
*   `report_generator.py`: Module for compiling formatted Word documents and generating matplotlib plots.
*   `generate_samples.py`: Helper script to generate mock sales Excel workbooks and comparative JSON text samples.
*   `requirements.txt`: Unified python package dependencies list.
*   `.gitignore`: Prevents runtime artifacts (like generated Excel, Word, and temporary files) from cluttering source control.
