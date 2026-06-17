import sys
from pathlib import Path
from math import ceil
import pandas as pd
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import numpy as np

# Styling configuration
plt.rcParams['font.family'] = 'sans-serif'
plt.rcParams['font.sans-serif'] = ['Segoe UI', 'Arial', 'Calibri', 'DejaVu Sans']
plt.rcParams['text.color'] = '#334155'
plt.rcParams['axes.labelcolor'] = '#334155'
plt.rcParams['xtick.color'] = '#64748b'
plt.rcParams['ytick.color'] = '#64748b'

NAVY = RGBColor(0x0f, 0x17, 0x2a)
DARK = RGBColor(0x33, 0x41, 0x55)
MID = RGBColor(0x64, 0x74, 0x8b)
ACCENT = RGBColor(0x0f, 0x76, 0x6e)
GREEN = RGBColor(0x02, 0x84, 0xc7)
WHITE = RGBColor(0xff, 0xff, 0xff)

LIGHT_BG = "f8fafc"
HDR_BG = "0f172a"
ALT_BG = "ffffff"
BORDER_CLR = "cbd5e1"
PANEL_BG = "f1f5f9"

MAX_CHART_COLS = 12
MAX_TABLE_COLS = 8
CHART_PALETTE = ['#0f766e', '#1e3a8a', '#f59e0b', '#4f46e5', '#db2777', '#0d9488', '#334155']

def _xml(s):
    return parse_xml(s)

def _cell_bg(cell, c):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn('w:shd'))
    if shd is not None:
        tcPr.remove(shd)
    tcPr.append(_xml(f'<w:shd {nsdecls("w")} w:fill="{c}"/>'))

def _cell_margins(cell, t=100, b=100, l=140, r=140):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = tcPr.find(qn('w:tcMar'))
    if tcMar is not None:
        tcPr.remove(tcMar)
    tcPr.append(_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{t}" w:type="dxa"/>'
        f'<w:bottom w:w="{b}" w:type="dxa"/>'
        f'<w:left w:w="{l}" w:type="dxa"/>'
        f'<w:right w:w="{r}" w:type="dxa"/>'
        f'</w:tcMar>'
    ))

def _tbl_margins(tbl, t=90, b=90, l=100, r=100):
    tblPr = tbl._tbl.tblPr
    tblCellMar = tblPr.find(qn('w:tblCellMar'))
    if tblCellMar is not None:
        tblPr.remove(tblCellMar)
    tblPr.append(_xml(
        f'<w:tblCellMar {nsdecls("w")}>'
        f'<w:top w:w="{t}" w:type="dxa"/>'
        f'<w:bottom w:w="{b}" w:type="dxa"/>'
        f'<w:left w:w="{l}" w:type="dxa"/>'
        f'<w:right w:w="{r}" w:type="dxa"/>'
        f'</w:tblCellMar>'
    ))

def _cell_border_b(cell, c=BORDER_CLR, sz="4"):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn('w:tcBorders'))
    if tcBorders is not None:
        tcPr.remove(tcBorders)
    tcPr.append(_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{c}"/>'
        f'<w:left w:val="none"/>'
        f'<w:right w:val="none"/>'
        f'<w:top w:val="none"/>'
        f'</w:tcBorders>'
    ))

def _cell_borders_custom(cell, left=None):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn('w:tcBorders'))
    if tcBorders is not None:
        tcPr.remove(tcBorders)
    parts = []
    for side in ["left", "right", "top", "bottom"]:
        if side == "left" and left:
            parts.append(f'<w:{side} w:val="{left[0]}" w:sz="{left[1]}" w:space="0" w:color="{left[2]}"/>')
        else:
            parts.append(f'<w:{side} w:val="none"/>')
    tcPr.append(_xml(
        f'<w:tcBorders {nsdecls("w")}>{"".join(parts)}</w:tcBorders>'
    ))

def _apply_col_widths(tbl, widths):
    for row in tbl.rows:
        for i, w in enumerate(widths):
            if i < len(row.cells):
                row.cells[i].width = Inches(w)

def _fmt_num(val):
    if pd.isna(val):
        return "\u2014"
    if isinstance(val, (int, np.integer)):
        return f"{val:,}"
    if isinstance(val, (float, np.floating)):
        if val.is_integer():
            return f"{int(val):,}"
        if abs(val) < 0.0001:
            return "0.00"
        if abs(val) < 1:
            return f"{val:.4f}"
        if abs(val) < 100:
            return f"{val:.2f}"
        return f"{val:,.2f}"
    try:
        fval = float(val)
        if fval.is_integer():
            return f"{int(fval):,}"
        return f"{fval:,.2f}"
    except (ValueError, TypeError):
        pass
    return str(val)

def _add_rule(doc, color="CBD5E1", sz="6"):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(8)
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="1" w:color="{color}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)

def _add_cover_page(doc, title, subtitle, source_name, metadata_list, now):
    doc.sections[0].different_first_page_header_footer = True
    
    p = doc.paragraphs[0] if doc.paragraphs else doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(100)
    p.paragraph_format.space_after = Pt(8)
    
    r_title = p.add_run(title)
    r_title.font.size = Pt(28)
    r_title.font.bold = True
    r_title.font.color.rgb = NAVY
    
    p_sub = doc.add_paragraph()
    p_sub.paragraph_format.space_before = Pt(4)
    p_sub.paragraph_format.space_after = Pt(24)
    r_sub = p_sub.add_run(subtitle)
    r_sub.font.size = Pt(13)
    r_sub.font.color.rgb = ACCENT
    
    _add_rule(doc, color="0f766e", sz="16")
    
    p_spacer = doc.add_paragraph()
    p_spacer.paragraph_format.space_before = Pt(30)
    
    p_meta = doc.add_paragraph()
    p_meta.paragraph_format.space_before = Pt(0)
    p_meta.paragraph_format.space_after = Pt(6)
    r_meta_lbl = p_meta.add_run("REPORT METADATA")
    r_meta_lbl.font.bold = True
    r_meta_lbl.font.size = Pt(9.5)
    r_meta_lbl.font.color.rgb = NAVY
    
    for item in metadata_list:
        p_item = doc.add_paragraph()
        p_item.paragraph_format.space_before = Pt(2)
        p_item.paragraph_format.space_after = Pt(2)
        r_item = p_item.add_run(item)
        r_item.font.size = Pt(9.5)
        r_item.font.color.rgb = MID
        
    doc.add_page_break()

def _add_xml_field(run, field_name):
    fldChar1 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
    instrText = parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> {field_name} </w:instrText>')
    fldChar2 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>')
    fldChar3 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>')
    run._r.extend([fldChar1, instrText, fldChar2, fldChar3])

def _add_page_number_footer(section, doc_title, now):
    footer = section.footer
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.text = ""
    
    tbl = footer.add_table(rows=1, cols=2, width=Inches(6.5))
    tbl.style = 'Normal Table'
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    
    widths = [3.25, 3.25]
    _cell_margins(tbl.rows[0].cells[0], 0, 0, 0, 0)
    _cell_margins(tbl.rows[0].cells[1], 0, 0, 0, 0)
    
    p_left = tbl.rows[0].cells[0].paragraphs[0]
    p_left.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r_left = p_left.add_run(f"{doc_title} \u2502 {now.strftime('%d %B %Y')}")
    r_left.font.size = Pt(8)
    r_left.font.color.rgb = MID
    r_left.font.name = 'Segoe UI'
    
    p_right = tbl.rows[0].cells[1].paragraphs[0]
    p_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r_right_text1 = p_right.add_run("Page ")
    r_right_text1.font.size = Pt(8)
    r_right_text1.font.color.rgb = MID
    r_right_text1.font.name = 'Segoe UI'
    
    run_page = p_right.add_run()
    run_page.font.size = Pt(8)
    run_page.font.color.rgb = MID
    run_page.font.name = 'Segoe UI'
    _add_xml_field(run_page, "PAGE")
    
    r_right_text2 = p_right.add_run(" of ")
    r_right_text2.font.size = Pt(8)
    r_right_text2.font.color.rgb = MID
    r_right_text2.font.name = 'Segoe UI'
    
    run_numpages = p_right.add_run()
    run_numpages.font.size = Pt(8)
    run_numpages.font.color.rgb = MID
    run_numpages.font.name = 'Segoe UI'
    _add_xml_field(run_numpages, "NUMPAGES")
    
    _apply_col_widths(tbl, widths)

def _section_head(doc, number, title):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(22)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    nr = p.add_run(f"{number}  ")
    nr.font.size = Pt(16)
    nr.font.bold = True
    nr.font.color.rgb = ACCENT
    tr = p.add_run(title)
    tr.font.size = Pt(13)
    tr.font.bold = True
    tr.font.color.rgb = NAVY

def _sub_head(doc, title):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.size = Pt(11)
    r.font.bold = True
    r.font.color.rgb = NAVY

def _body(doc, text):
    p = doc.add_paragraph(text)
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(8)
    for r in p.runs:
        r.font.size = Pt(9.5)
        r.font.color.rgb = MID

def _add_figure(doc, path, caption):
    if not Path(path).exists():
        return
    try:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(str(path), width=Inches(5.4))
        cp = doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_before = Pt(3)
        cp.paragraph_format.space_after = Pt(14)
        cr = cp.add_run(caption)
        cr.font.italic = True
        cr.font.size = Pt(8.5)
        cr.font.color.rgb = MID
    except Exception as e:
        print(f"Warning: Failed to insert graphic {path}: {e}")

# --- Standard KPI and Table Builders ---

def _add_kpi_cards(doc, nrows, n_numeric, n_categorical):
    tbl = doc.add_table(rows=1, cols=3)
    tbl.style = 'Normal Table'
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    widths = [2.16, 2.16, 2.16]
    cards_data = [
        (str(nrows), "Total Observations"),
        (str(n_numeric), "Numerical Metrics"),
        (str(n_categorical), "Categorical Attributes")
    ]
    for i, (val, label) in enumerate(cards_data):
        cell = tbl.rows[0].cells[i]
        _cell_bg(cell, PANEL_BG)
        _cell_borders_custom(cell, left=("single", "18", "0f766e"))
        _cell_margins(cell, 100, 100, 140, 140)
        
        p1 = cell.paragraphs[0]
        p1.paragraph_format.space_before = Pt(0)
        p1.paragraph_format.space_after = Pt(2)
        r1 = p1.add_run(val)
        r1.font.bold = True
        r1.font.size = Pt(16)
        r1.font.color.rgb = ACCENT
        
        p2 = cell.add_paragraph()
        p2.paragraph_format.space_before = Pt(0)
        p2.paragraph_format.space_after = Pt(0)
        r2 = p2.add_run(label)
        r2.font.size = Pt(8.5)
        r2.font.color.rgb = DARK
        
    _apply_col_widths(tbl, widths)
    doc.add_paragraph().paragraph_format.space_before = Pt(6)

def _build_generic_table(doc, df, is_summary=False, max_cols=MAX_TABLE_COLS, max_rows=50):
    orig_rows, orig_cols = df.shape
    if orig_cols > max_cols:
        df = df.iloc[:, :max_cols]
        col_truncated = True
    else:
        col_truncated = False

    row_truncated = False
    if orig_rows > max_rows:
        df = df.iloc[:max_rows, :]
        row_truncated = True

    ncols = len(df.columns)
    nrows = len(df)
    
    widths = [1.7] + [4.8 / ncols] * ncols
    font_sz = Pt(8) if ncols > 7 else Pt(8.5) if ncols > 4 else Pt(9)

    # Offset if index is included
    idx_offset = 1 if df.index.name or not isinstance(df.index, pd.RangeIndex) else 0

    tbl = doc.add_table(rows=1 + nrows, cols=ncols + idx_offset)
    tbl.style = 'Normal Table'
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True
    _tbl_margins(tbl, 100, 100, 140, 140)

    # Write Headers
    headers = []
    if idx_offset:
        headers.append(df.index.name if df.index.name else "Index")
    headers.extend([str(c) for c in df.columns])

    for ci, h in enumerate(headers):
        cell = tbl.rows[0].cells[ci]
        _cell_bg(cell, HDR_BG)
        p = cell.paragraphs[0]
        p.text = h
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        if p.runs:
            r = p.runs[0]
            r.font.bold = True
            r.font.size = font_sz
            r.font.color.rgb = WHITE

    # Write Rows
    for ri in range(nrows):
        bg = LIGHT_BG if ri % 2 == 0 else ALT_BG
        
        # Write index cell if needed
        if idx_offset:
            cell0 = tbl.rows[ri + 1].cells[0]
            _cell_bg(cell0, bg)
            _cell_border_b(cell0)
            p0 = cell0.paragraphs[0]
            p0.text = str(df.index[ri])
            p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
            if p0.runs:
                r0 = p0.runs[0]
                r0.font.bold = True
                r0.font.size = font_sz
                r0.font.color.rgb = DARK

        # Write data cells
        for ci, col in enumerate(df.columns):
            cell = tbl.rows[ri + 1].cells[ci + idx_offset]
            _cell_bg(cell, bg)
            _cell_border_b(cell)
            p = cell.paragraphs[0]
            val = df.iloc[ri, ci]
            p.text = _fmt_num(val)
            
            # Numeric alignment right, text left
            if isinstance(val, (int, float, np.number)):
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT

            if p.runs:
                r = p.runs[0]
                r.font.size = font_sz
                if isinstance(val, (int, float, np.number)):
                    r.font.color.rgb = GREEN
                else:
                    r.font.color.rgb = DARK

    # Apply widths
    actual_cols = ncols + idx_offset
    col_widths = [6.5 / actual_cols] * actual_cols
    _apply_col_widths(tbl, col_widths)
    
    doc.add_paragraph().paragraph_format.space_before = Pt(4)

    if col_truncated or row_truncated:
        notes = []
        if row_truncated:
            notes.append(f"Showing first {max_rows} of {orig_rows} rows")
        if col_truncated:
            notes.append(f"first {max_cols} of {orig_cols} columns")
        
        tp = doc.add_paragraph(f"Note: Table is truncated ({', '.join(notes)}). Full dataset available in Excel.")
        tp.paragraph_format.space_before = Pt(0)
        tp.paragraph_format.space_after = Pt(8)
        for r in tp.runs:
            r.font.size = Pt(8)
            r.font.italic = True
            r.font.color.rgb = MID

# --- Standard Matplotlib Charts ---

def _chart_bar_top_n(df, num_cols, label_col, output_path, n=10):
    if len(num_cols) == 0:
        return False
    cols_to_plot = num_cols[:MAX_CHART_COLS]
    plot_df = df.head(n).copy()
    if label_col is None:
        labels = [str(i) for i in plot_df.index]
    else:
        labels = [str(v)[:25] for v in plot_df[label_col]]
    
    ncols = len(cols_to_plot)
    fig, ax = plt.subplots(figsize=(6.0, max(2.5, len(labels) * 0.45)), dpi=300)
    bar_h = 0.75 / ncols
    y_pos = np.arange(len(labels))
    
    for i, col in enumerate(cols_to_plot):
        vals = pd.to_numeric(plot_df[col], errors='coerce').fillna(0).values
        offset = (i - ncols / 2 + 0.5) * bar_h
        rects = ax.barh(y_pos + offset, vals, height=bar_h * 0.88,
                        color=CHART_PALETTE[i % len(CHART_PALETTE)], label=str(col)[:20], edgecolor='none')
                        
        if ncols <= 2:
            for rect in rects:
                width = rect.get_width()
                if width > 0:
                    ax.annotate(f'{_fmt_num(width)}',
                                xy=(width, rect.get_y() + rect.get_height() / 2),
                                xytext=(4, 0),
                                textcoords="offset points",
                                ha='left', va='center', fontsize=6.5, color='#475569')
                
    ax.set_yticks(y_pos)
    ax.set_yticklabels(labels, fontsize=8, color='#334155')
    ax.invert_yaxis()
    
    for spine in ax.spines.values():
        spine.set_visible(False)
        
    ax.xaxis.grid(True, linestyle=':', alpha=0.6, color='#cbd5e1')
    ax.set_axisbelow(True)
    ax.tick_params(left=False, bottom=False, labelsize=8, colors='#64748b')
    
    if ncols > 1:
        ax.legend(loc='upper center', bbox_to_anchor=(0.5, -0.15),
                  ncol=min(ncols, 4), frameon=False, fontsize=8)
                  
    plt.tight_layout()
    plt.savefig(output_path, bbox_inches='tight', transparent=True)
    plt.close()
    return True

def _chart_distribution(df, num_cols, output_path):
    cols = num_cols[:6]
    n = len(cols)
    if n == 0:
        return False
    ncols_grid = min(n, 3)
    nrows_grid = ceil(n / ncols_grid)
    fig, axes = plt.subplots(nrows_grid, ncols_grid,
                             figsize=(6.0, nrows_grid * 2.0), dpi=300)
    if n == 1:
        axes = np.array([axes])
    axes = axes.flatten()
    
    plotted = 0
    for i, col in enumerate(cols):
        vals = pd.to_numeric(df[col], errors='coerce').dropna()
        if len(vals) == 0:
            axes[i].set_visible(False)
            continue
            
        axes[i].hist(vals, bins=min(20, max(5, len(vals) // 5)),
                     color=CHART_PALETTE[i % len(CHART_PALETTE)], edgecolor='white', alpha=0.9)
        axes[i].set_title(str(col)[:25], fontsize=8.5, fontweight='bold', color='#0f172a')
        
        for spine in axes[i].spines.values():
            spine.set_visible(False)
            
        axes[i].tick_params(labelsize=7.5, left=False, bottom=False, colors='#64748b')
        axes[i].yaxis.grid(True, linestyle=':', alpha=0.5, color='#cbd5e1')
        axes[i].set_axisbelow(True)
        plotted += 1
        
    for j in range(n, len(axes)):
        axes[j].set_visible(False)
        
    if plotted == 0:
        plt.close()
        return False
        
    plt.tight_layout()
    plt.savefig(output_path, bbox_inches='tight', transparent=True)
    plt.close()
    return True

# --- Specialized Linguistic Visualizations ---

def _plot_linguistic_emotions(summary_df, categories, output_path):
    """Plots a side-by-side comparison of emotion scores between categories."""
    # Rows containing emotions start with 'NRCLex '
    emot_mask = summary_df['Linguistic Feature'].str.startswith('NRCLex ')
    if not emot_mask.any():
        return False
        
    emot_df = summary_df[emot_mask].copy()
    emot_df['Emotion'] = emot_df['Linguistic Feature'].str.replace('NRCLex ', '')
    
    # We ignore 'Positive' and 'Negative' from NRCLex to focus on primary 8 emotions
    exclude = ['Positive', 'Negative']
    emot_df = emot_df[~emot_df['Emotion'].isin(exclude)]
    
    fig, ax = plt.subplots(figsize=(6.2, 3.4), dpi=300)
    
    n_groups = len(emot_df)
    index = np.arange(n_groups)
    width = 0.75 / len(categories)
    
    for idx, cat in enumerate(categories):
        # NRC scores are typically ratios, express as percentages
        vals = emot_df[cat].fillna(0).values * 100
        rects = ax.bar(index + (idx - len(categories)/2 + 0.5)*width, vals, width,
                       color=CHART_PALETTE[idx % len(CHART_PALETTE)], label=str(cat).upper())
        
    ax.set_title('Comparative Emotional Profiles (NRC Lexicon)', fontsize=10, fontweight='bold', pad=12)
    ax.set_ylabel('Affect Frequency Intensity (%)', fontsize=8)
    ax.set_xticks(index)
    ax.set_xticklabels(emot_df['Emotion'], fontsize=8, rotation=25)
    
    for spine in ax.spines.values():
        spine.set_visible(False)
        
    ax.yaxis.grid(True, linestyle=':', alpha=0.6, color='#cbd5e1')
    ax.set_axisbelow(True)
    ax.tick_params(left=False, bottom=False, labelsize=8, colors='#64748b')
    ax.legend(loc='upper right', frameon=False, fontsize=8)
    
    plt.tight_layout()
    plt.savefig(output_path, bbox_inches='tight', transparent=True)
    plt.close()
    return True

def _plot_linguistic_readability(summary_df, categories, output_path):
    """Plots a side-by-side comparison of readability scores."""
    readability_metrics = [
        'Flesch Reading Ease', 
        'Flesch-Kincaid Grade', 
        'Gunning Fog', 
        'SMOG Index'
    ]
    read_df = summary_df[summary_df['Linguistic Feature'].isin(readability_metrics)].copy()
    if read_df.empty:
        return False
        
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(6.2, 3.0), dpi=300, gridspec_kw={'width_ratios': [1, 2]})
    
    # Plot Ease (which is out of 100)
    ease_data = read_df[read_df['Linguistic Feature'] == 'Flesch Reading Ease']
    
    # Plot Grade levels (which are typically 0 to 20 grade levels)
    grade_data = read_df[read_df['Linguistic Feature'] != 'Flesch Reading Ease']
    
    # 1. Reading Ease Plot
    width = 0.5 / len(categories)
    if not ease_data.empty:
        for idx, cat in enumerate(categories):
            val = ease_data[cat].values[0]
            ax1.bar(idx * width, val, width, color=CHART_PALETTE[idx % len(CHART_PALETTE)], label=str(cat).upper())
            ax1.annotate(f"{val:.1f}", xy=(idx*width, val), xytext=(0, 3), 
                         textcoords="offset points", ha='center', fontsize=7.5, color='#475569')
        ax1.set_title('Flesch Reading Ease', fontsize=9, fontweight='bold', pad=8)
        ax1.set_xticks([])
        ax1.set_ylabel('Score (Higher = Easier)', fontsize=8)
        ax1.set_ylim(0, 110)
        
    # 2. Grade Levels Plot
    n_grades = len(grade_data)
    index = np.arange(n_grades)
    width = 0.75 / len(categories)
    if n_grades > 0:
        for idx, cat in enumerate(categories):
            vals = grade_data[cat].values
            ax2.bar(index + (idx - len(categories)/2 + 0.5)*width, vals, width, 
                   color=CHART_PALETTE[idx % len(CHART_PALETTE)], label=str(cat).upper())
            
        ax2.set_title('Readability Grade Index', fontsize=9, fontweight='bold', pad=8)
        ax2.set_xticks(index)
        ax2.set_xticklabels(grade_data['Linguistic Feature'], fontsize=8)
        ax2.set_ylabel('Grade Level', fontsize=8)
        
    for ax in [ax1, ax2]:
        for spine in ax.spines.values():
            spine.set_visible(False)
        ax.yaxis.grid(True, linestyle=':', alpha=0.6, color='#cbd5e1')
        ax.set_axisbelow(True)
        ax.tick_params(left=False, bottom=False, labelsize=7.5, colors='#64748b')
        
    ax2.legend(loc='upper right', frameon=False, fontsize=7)
    
    plt.tight_layout()
    plt.savefig(output_path, bbox_inches='tight', transparent=True)
    plt.close()
    return True

# --- Main Report Generator Core ---

def build_report(sheets_dict, output_file, source_name):
    doc = Document()
    now = pd.Timestamp.now()
    
    # Determine if this is a linguistic report by checking the structure of the sheets
    is_linguistic_report = False
    summary_df = None
    detailed_df = None
    
    if 'Summary Comparison' in sheets_dict and 'Detailed Scores' in sheets_dict:
        is_linguistic_report = True
        summary_df = sheets_dict['Summary Comparison']
        detailed_df = sheets_dict['Detailed Scores']

    # Page Margins & Header/Footer setup
    for section in doc.sections:
        section.top_margin = Inches(0.9)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)
        
        hp = section.header.paragraphs[0] if section.header.paragraphs else section.header.add_paragraph()
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hp.paragraph_format.space_after = Pt(0)
        
        doc_header_title = "Linguistic Feature Analysis Report" if is_linguistic_report else f"Data Analysis: {source_name}"
        hr = hp.add_run(f"{doc_header_title} \u2502 Generated Report")
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = MID
        hr.font.name = 'Segoe UI'
        
        _add_page_number_footer(section, doc_header_title, now)

    # Styles Setup
    style = doc.styles['Normal']
    style.font.name = 'Segoe UI'
    style.font.size = Pt(9.5)
    style.font.color.rgb = DARK
    for h in ['Heading 1', 'Heading 2', 'Heading 3']:
        doc.styles[h].font.name = 'Segoe UI'
        doc.styles[h].font.color.rgb = NAVY

    # --- Cover Page ---
    if is_linguistic_report:
        title = "Comparative Text Analysis"
        subtitle = "Stylometric, Readability, Sentiment, and Emotional Profiling of Text Datasets"
        categories = [c for c in summary_df.columns if c != 'Linguistic Feature']
        sample_count = len(detailed_df)
        
        metadata = [
            f"Source Analysis: {source_name}",
            f"Generated On: {now.strftime('%d %B %Y at %H:%M')}",
            f"Categories Evaluated: {', '.join([c.upper() for c in categories])}",
            f"Total Paragraphs Analyzed: {sample_count}"
        ]
        _add_cover_page(doc, title, subtitle, source_name, metadata, now)
    else:
        total_sheets = len(sheets_dict)
        total_rows = sum(len(df) for df in sheets_dict.values())
        total_cols = sum(len(df.columns) for df in sheets_dict.values())
        
        title = "Executive Statistical Summary"
        subtitle = "Automated Data Profiling and Business Analysis Report"
        
        metadata = [
            f"Source Dataset: {source_name}",
            f"Generated On: {now.strftime('%d %B %Y at %H:%M')}",
            f"Total Worksheets: {total_sheets}",
            f"Aggregate Observations: {total_rows:,}",
            f"Aggregate Variables: {total_cols}"
        ]
        _add_cover_page(doc, title, subtitle, source_name, metadata, now)

    tmp = output_file.parent
    fig_counter = 1
    sec_counter = 1
    created_files = []

    # --- Content Sections ---
    if is_linguistic_report:
        # A. SECTION 1: Executive Comparative Summary Table
        _section_head(doc, sec_counter, "Executive Summary Comparison")
        _body(doc, "This section presents the average linguistic values computed across all evaluated text categories. "
                   "Stylometric features reflect sentence and word patterns, readability indices represent text difficulty, "
                   "sentiment analysis displays polarity scores, and emotional scores measure the intensity of underlying feelings in the text.")
        
        _build_generic_table(doc, summary_df)
        sec_counter += 1
        _add_rule(doc, BORDER_CLR)
        
        # B. SECTION 2: Readability & Text Complexity Comparison
        _section_head(doc, sec_counter, "Readability & Complexity Profile")
        _body(doc, "Readability grade levels represent the years of education required to comprehend the text. "
                   "Flesch Reading Ease is scored from 0-100 (higher score means easier reading), while other indices list grade equivalent benchmarks.")
        
        categories = [c for c in summary_df.columns if c != 'Linguistic Feature']
        read_chart_path = tmp / f"_tmp_read_{now.value}.png"
        if _plot_linguistic_readability(summary_df, categories, read_chart_path):
            created_files.append(read_chart_path)
            _add_figure(doc, read_chart_path, f"Figure {fig_counter} \u2013 Readability indices and Flesch Reading Ease scores.")
            fig_counter += 1
            
        sec_counter += 1
        _add_rule(doc, BORDER_CLR)
        
        # C. SECTION 3: Sentiment & Emotional Intensity Comparison
        _section_head(doc, sec_counter, "Sentiment & Emotional Profiles")
        _body(doc, "Affective content is measured using the NRC Emotion Lexicon. It calculates the frequency with which words "
                   "associated with specific emotions (like trust, fear, joy) occur in the text samples relative to the total word counts.")
        
        emot_chart_path = tmp / f"_tmp_emot_{now.value}.png"
        if _plot_linguistic_emotions(summary_df, categories, emot_chart_path):
            created_files.append(emot_chart_path)
            _add_figure(doc, emot_chart_path, f"Figure {fig_counter} \u2013 Intensity frequencies for standard emotions across categories.")
            fig_counter += 1
            
        sec_counter += 1
        _add_rule(doc, BORDER_CLR)
        
        # D. SECTION 4: Detailed Scores Preview
        _section_head(doc, sec_counter, "Linguistic Dataset Samples")
        _body(doc, "Below is a sample of individual text documents with their primary structural metrics. "
                   "Review this preview to inspect specific texts and their corresponding Word Count, Lexical Diversity, and Reading Ease scores.")
        
        # Select key columns for preview
        preview_cols = ['Category', 'Text Snippet', 'Word Count', 'Lexical Diversity', 'Flesch Reading Ease', 'Sentiment Compound']
        preview_df = detailed_df[preview_cols].copy()
        _build_generic_table(doc, preview_df, max_rows=15)
        
    else:
        # Standard generic multi-sheet excel workbook builder
        for sheet_name, df in sheets_dict.items():
            _section_head(doc, sec_counter, f"Data Analysis: {sheet_name}" if len(sheets_dict) > 1 else "Data Analysis")

            if df.empty or len(df.columns) == 0:
                _body(doc, "This worksheet does not contain active rows or columns.")
                if sec_counter < len(sheets_dict):
                    _add_rule(doc, BORDER_CLR)
                sec_counter += 1
                continue

            # Identify column types
            num_cols = [c for c in df.columns if pd.api.types.is_numeric_dtype(df[c]) and not pd.api.types.is_bool_dtype(df[c])]
            text_cols = [c for c in df.columns if c not in num_cols]
            label_col = text_cols[0] if text_cols else None

            # Add KPI overview
            _add_kpi_cards(doc, len(df), len(num_cols), len(text_cols))

            # Numeric profiling
            if len(num_cols) > 0:
                stats = df[num_cols].describe()
                _sub_head(doc, "Numerical Profile")
                _build_generic_table(doc, stats)

                # Charts
                chart_bar_path = tmp / f"_tmp_bar_{sec_counter}_{now.value}.png"
                if _chart_bar_top_n(df, num_cols, label_col, chart_bar_path):
                    created_files.append(chart_bar_path)
                    _sub_head(doc, "Metrics Comparison")
                    _add_figure(doc, chart_bar_path,
                                f"Figure {fig_counter} \u2013 Distribution comparison for primary numeric columns.")
                    fig_counter += 1

                if len(num_cols) >= 2:
                    chart_dist_path = tmp / f"_tmp_dist_{sec_counter}_{now.value}.png"
                    if _chart_distribution(df, num_cols, chart_dist_path):
                        created_files.append(chart_dist_path)
                        _sub_head(doc, "Frequency Distributions")
                        _add_figure(doc, chart_dist_path,
                                    f"Figure {fig_counter} \u2013 Histograms showing frequency distribution of key variables.")
                        fig_counter += 1

            # Categorical profiling
            if len(text_cols) > 0:
                text_stats = df[text_cols].astype(str).describe()
                _sub_head(doc, "Categorical Attributes")
                _build_generic_table(doc, text_stats)

            if sec_counter < len(sheets_dict):
                _add_rule(doc, BORDER_CLR)

            sec_counter += 1

    # Save and Cleanup
    doc.save(output_file)

    for f in created_files:
        try:
            if f.exists():
                f.unlink()
        except Exception as e:
            print(f"Warning: failed to remove temp chart file {f}: {e}")

def main(inp, out=None):
    inp = Path(inp)
    if not inp.is_file():
        sys.exit(f'File not found: {inp}')
    out = Path(out) if out else inp.with_name(inp.stem + "_report.docx")
    source = inp.name
    print(f"Reading data from: {inp}")
    
    # Read sheets
    sheets = pd.read_excel(inp, engine="openpyxl", sheet_name=None)
    build_report(sheets, out, source)
    print(f"Report compiled successfully: {out}")

if __name__ == '__main__':
    if len(sys.argv) == 3:
        main(sys.argv[1], sys.argv[2])
    elif len(sys.argv) == 2:
        main(sys.argv[1])
    else:
        print("Usage: python report_generator.py <input.xlsx> [output.docx]")
