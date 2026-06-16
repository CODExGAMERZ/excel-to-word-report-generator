# Automated Excel to Word Report Generator

An automated data analysis tool that reads multi-sheet Excel files, processes the datasets, and generates beautifully styled Microsoft Word (.docx) executive reports containing numerical/categorical statistics and custom-designed charts.

## Features

- **Multi-Sheet Support**: Automatically scans all worksheets within an Excel file.
- **Auto-Profiling**: 
  - **Numerical Columns**: Computes count, average, standard deviation, min, max, and percentiles.
  - **Categorical Columns**: Computes total observations, unique values, primary mode, and mode frequency.
- **Professional Formatting**: Automatically formats numbers (e.g., thousands separators, precision matching).
- **Custom Charts**:
  - Horizontal bar charts comparing values of primary numeric attributes.
  - Histograms showing frequency distributions of numeric attributes.
  - Charts are styled with a modern, clean palette and automatically embedded with captions.
- **Modern Typography & Layout**: Built-in document structure styling with professional navy/teal theme colors, custom table borders, page headers/footers, and executive callout panels.
- **Interactive File Picker**: Falls back to a file explorer selection prompt if no CLI argument is supplied.

## Project Structure

- `report_generator.py`: Main python script that processes Excel data and builds the report document.
- `generate_sample_data.py`: A helper script that generates a mock multi-sheet Excel file (`sample_data.xlsx`) for testing.
- `requirements.txt`: Python package dependencies.
- `.gitignore`: Standard gitignore file to ignore virtual environments, cache, Excel data, and output documents.

## Installation & Setup

1. **Clone the repository**:
   ```bash
   git clone https://github.com/CODExGAMERZ/excel-to-word-report-generator
   cd excel-to-word-report-generator
   ```

2. **Create and activate a virtual environment**:
   ```bash
   # On Windows
   python -m venv venv
   .\venv\Scripts\activate

   # On macOS/Linux
   python3 -m venv venv
   source venv/bin/activate
   ```

3. **Install dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

## Usage

You can run the script in three ways:

### 1. Specifying Input File (Default Output Name)
Runs the generator on the input Excel file and saves the report as `<input_name>_report.docx` in the same directory:
```bash
python report_generator.py sample_data.xlsx
```

### 2. Specifying Both Input and Output Files
```bash
python report_generator.py sample_data.xlsx custom_output_name.docx
```

### 3. Running Interactively (File Picker)
If tkinter is available on your system, running the script without arguments opens a GUI file selector:
```bash
python report_generator.py
```

## Running the Demo

To test the generator using mock data:

1. Generate the test dataset:
   ```bash
   python generate_sample_data.py
   ```
2. Generate the report:
   ```bash
   python report_generator.py sample_data.xlsx
   ```
3. Open the generated `sample_data_report.docx` to view your report.
