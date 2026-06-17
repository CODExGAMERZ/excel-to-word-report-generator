import sys
import argparse
from pathlib import Path

# Import local modules
import generate_samples
import linguistic_analyzer
import report_generator

def run_interactive_report():
    """Opens a GUI file dialog to select an Excel workbook and compiles a Word report."""
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        root.attributes('-topmost', True)
        fp = filedialog.askopenfilename(
            title="Select Excel File for Report Generation",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        root.destroy()
        if not fp:
            print("No file selected. Exiting.")
            return
        inp_path = Path(fp)
        out_path = inp_path.with_name(inp_path.stem + "_report.docx")
        report_generator.main(inp_path, out_path)
    except Exception as e:
        print("Could not launch file dialog. Run 'python main.py --help' to see CLI options.")

def run_demo():
    """Runs a complete end-to-end test of the unified analysis and reporting tool."""
    print("======================================================================")
    print("                  STARTING PIPELINE DEMONSTRATION                     ")
    print("======================================================================")
    
    # Step 1: Create sample files
    print("\n[Step 1/4] Generating mock sales data and text sample files...")
    generate_samples.generate_excel_data()
    generate_samples.generate_json_data()
    
    # Step 2: Build business report
    print("\n[Step 2/4] Compiling standard business metrics report (.docx)...")
    report_generator.main('sample_data.xlsx', 'sample_data_report.docx')
    
    # Step 3: Run linguistic NLP analysis
    print("\n[Step 3/4] Running comparative linguistic analysis (Human vs. AI)...")
    linguistic_analyzer.run_linguistic_analysis('sample_text_data.json', 'sample_text_analysis.xlsx')
    
    # Step 4: Build linguistic report
    print("\n[Step 4/4] Compiling styled linguistic report document (.docx)...")
    report_generator.main('sample_text_analysis.xlsx', 'sample_text_analysis_report.docx')
    
    print("\n======================================================================")
    print("                 DEMONSTRATION PIPELINE COMPLETE                      ")
    print("======================================================================")
    print("The following files have been successfully generated:")
    print("  - sample_data.xlsx                  (Sales and Employee lists)")
    print("  - sample_data_report.docx           (Formatted business summary report)")
    print("  - sample_text_data.json             (Human vs machine paragraph text samples)")
    print("  - sample_text_analysis.xlsx         (Computed readability, sentiment & emotion statistics)")
    print("  - sample_text_analysis_report.docx  (Comparative NLP evaluation report)")
    print("======================================================================")

def main():
    parser = argparse.ArgumentParser(
        description="Unified Text Linguistic Profiler and Excel-to-Word Document Report Generator"
    )
    
    subparsers = parser.add_subparsers(dest="command", help="Subcommand to execute")
    
    # 'analyze' command
    parser_analyze = subparsers.add_parser(
        "analyze", 
        help="Perform stylometric and NLP profiling on text JSON data"
    )
    parser_analyze.add_argument(
        "-i", "--input", 
        required=True, 
        help="Path to input JSON file mapping text categories to lists of texts"
    )
    parser_analyze.add_argument(
        "-o", "--output", 
        default="linguistic_analysis.xlsx", 
        help="Path to save the generated multi-sheet Excel file"
    )
    
    # 'report' command
    parser_report = subparsers.add_parser(
        "report", 
        help="Generate a formatted Word document report from Excel data"
    )
    parser_report.add_argument(
        "-i", "--input", 
        required=True, 
        help="Path to input Excel (.xlsx) file"
    )
    parser_report.add_argument(
        "-o", "--output", 
        help="Path to save the generated Word (.docx) report"
    )
    
    # 'demo' command
    subparsers.add_parser(
        "demo", 
        help="Run the end-to-end demo (generates samples, runs analysis, compiles reports)"
    )
    
    args = parser.parse_args()
    
    if args.command == "analyze":
        linguistic_analyzer.run_linguistic_analysis(args.input, args.output)
    elif args.command == "report":
        report_generator.main(args.input, args.output)
    elif args.command == "demo":
        run_demo()
    else:
        # If no arguments provided in CLI, trigger interactive mode
        if len(sys.argv) == 1:
            print("No arguments provided. Running in interactive Excel-to-Word report mode...")
            run_interactive_report()
        else:
            parser.print_help()

if __name__ == '__main__':
    main()
