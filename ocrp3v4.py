import streamlit as st
import pandas as pd
import camelot
import tabula
import pdfplumber
import tempfile
import os
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="PDF to Excel Converter",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed"
)

KPMG_BLUE = "#00338D"
SLATE_DARK = "#1E293B"
SLATE_MEDIUM = "#334155"
ACCENT_TEAL = "#0D9488"
ACCENT_TEAL_HOVER = "#0F766E"
BG_LIGHT = "#F8FAFC"
CARD_WHITE = "#FFFFFF"
TEXT_DARK = "#0F172A"
TEXT_MEDIUM = "#475569"
TEXT_LIGHT = "#94A3B8"
BORDER_COLOR = "#E2E8F0"

st.markdown(f"""
    <style>
        @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&display=swap');
        
        html, body, [class*="css"] {{
            font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
        }}
        
        .stApp {{
            background-color: {BG_LIGHT};
        }}
        
        #MainMenu {{visibility: hidden;}}
        footer {{visibility: hidden;}}
        header[data-testid="stHeader"] {{
            background: transparent;
            height: 0;
        }}
        
        section[data-testid="stSidebar"] {{
            display: none !important;
        }}
        
        .top-header {{
            position: fixed;
            top: 0;
            left: 0;
            right: 0;
            height: 70px;
            background: {CARD_WHITE};
            display: flex;
            align-items: center;
            justify-content: space-between;
            padding: 0 2rem;
            z-index: 999;
            border-bottom: 1px solid {BORDER_COLOR};
            box-shadow: 0 1px 3px rgba(0, 0, 0, 0.05);
        }}
        
        .header-left {{
            display: flex;
            align-items: center;
            gap: 16px;
        }}
        
        .header-icon {{
            width: 40px;
            height: 40px;
            background: linear-gradient(135deg, {KPMG_BLUE} 0%, #1E40AF 100%);
            border-radius: 10px;
            display: flex;
            align-items: center;
            justify-content: center;
            font-size: 1.25rem;
        }}
        
        .header-title {{
            font-size: 1.35rem;
            font-weight: 700;
            color: {TEXT_DARK};
            letter-spacing: -0.5px;
        }}
        
        .header-subtitle {{
            font-size: 0.8rem;
            color: {TEXT_MEDIUM};
            font-weight: 400;
        }}
        
        .header-logo img {{
            height: 40px;
            width: auto;
        }}
        
        .main .block-container {{
            padding-top: 90px !important;
            max-width: 1200px !important;
            padding-left: 2rem !important;
            padding-right: 2rem !important;
            margin: 0 auto;
        }}
        
        .content-card {{
            background: {CARD_WHITE};
            border-radius: 16px;
            padding: 2rem;
            box-shadow: 0 1px 3px rgba(0, 0, 0, 0.05), 0 1px 2px rgba(0, 0, 0, 0.03);
            margin-bottom: 1.5rem;
            border: 1px solid {BORDER_COLOR};
        }}
        
        .content-card h2,
        .content-card h3 {{
            color: {TEXT_DARK} !important;
            font-weight: 600;
            margin-bottom: 0.5rem;
        }}
        
        .content-card p,
        .content-card span,
        .content-card label {{
            color: {TEXT_MEDIUM} !important;
        }}
        
        .section-title {{
            color: {TEXT_DARK};
            font-size: 1.1rem;
            font-weight: 600;
            margin-bottom: 0.25rem;
        }}
        
        .section-subtitle {{
            color: {TEXT_MEDIUM};
            font-size: 0.9rem;
            margin-bottom: 1.25rem;
        }}
        
        .welcome-container {{
            text-align: center;
            padding: 3rem 2rem;
        }}
        
        .welcome-icon {{
            font-size: 3.5rem;
            margin-bottom: 1rem;
        }}
        
        .welcome-title {{
            color: {TEXT_DARK};
            font-size: 1.5rem;
            font-weight: 700;
            margin-bottom: 0.5rem;
        }}
        
        .welcome-text {{
            color: {TEXT_MEDIUM};
            font-size: 0.95rem;
            max-width: 500px;
            margin: 0 auto 1.5rem;
            line-height: 1.6;
        }}
        
        .features-grid {{
            display: flex;
            justify-content: center;
            gap: 2.5rem;
            flex-wrap: wrap;
        }}
        
        .feature-item {{
            display: flex;
            align-items: center;
            gap: 0.5rem;
            color: {TEXT_MEDIUM};
            font-size: 0.9rem;
        }}
        
        .feature-check {{
            color: {ACCENT_TEAL};
            font-weight: bold;
        }}
        
        .stFileUploader > label {{
            display: none;
        }}
        
        .stFileUploader [data-testid="stFileUploaderDropzone"] {{
            background: {BG_LIGHT} !important;
            border: 2px dashed {BORDER_COLOR} !important;
            border-radius: 12px;
            padding: 3rem 2rem;
            transition: all 0.3s ease;
        }}
        
        .stFileUploader [data-testid="stFileUploaderDropzone"]:hover {{
            border-color: {ACCENT_TEAL} !important;
            background: #F0FDFA !important;
        }}
        
        .stFileUploader [data-testid="stFileUploaderDropzone"] span,
        .stFileUploader [data-testid="stFileUploaderDropzone"] p,
        .stFileUploader [data-testid="stFileUploaderDropzone"] div {{
            color: {TEXT_MEDIUM} !important;
        }}
        
        .stFileUploader [data-testid="stFileUploaderDropzone"] small {{
            color: {TEXT_LIGHT} !important;
        }}
        
        .stFileUploader [data-testid="stFileUploaderDropzone"] button,
        .stFileUploader [data-testid="stBaseButton-secondary"] {{
            background: {ACCENT_TEAL} !important;
            color: #FFFFFF !important;
            border: none !important;
            padding: 0.6rem 1.5rem !important;
            font-weight: 600 !important;
            border-radius: 8px !important;
            transition: all 0.2s ease !important;
        }}
        
        .stFileUploader [data-testid="stFileUploaderDropzone"] button:hover,
        .stFileUploader [data-testid="stBaseButton-secondary"]:hover {{
            background: {ACCENT_TEAL_HOVER} !important;
            transform: translateY(-1px);
        }}
        
        .stFileUploader [data-testid="stFileUploaderDropzone"] button span,
        .stFileUploader [data-testid="stFileUploaderDropzone"] button p,
        .stFileUploader [data-testid="stBaseButton-secondary"] span,
        .stFileUploader [data-testid="stBaseButton-secondary"] p {{
            color: #FFFFFF !important;
        }}
        
        .stFileUploader section {{
            background: {BG_LIGHT} !important;
            border-radius: 8px;
            padding: 8px 12px;
            margin-top: 8px;
        }}
        
        .stFileUploader section * {{
            color: {TEXT_DARK} !important;
        }}
        
        [data-testid="stFileUploaderFile"] {{
            background: {BG_LIGHT} !important;
            border-radius: 8px;
        }}
        
        [data-testid="stFileUploaderFile"] * {{
            color: {TEXT_DARK} !important;
        }}
        
        .stButton > button {{
            background: linear-gradient(135deg, {KPMG_BLUE} 0%, #1E40AF 100%);
            color: #FFFFFF !important;
            border: none;
            padding: 0.875rem 2rem;
            font-size: 1rem;
            font-weight: 600;
            border-radius: 10px;
            width: 100%;
            transition: all 0.3s ease;
            box-shadow: 0 4px 14px rgba(0, 51, 141, 0.25);
        }}
        
        .stButton > button:hover {{
            transform: translateY(-2px);
            box-shadow: 0 6px 20px rgba(0, 51, 141, 0.35);
        }}
        
        .stButton > button p,
        .stButton > button span,
        .stButton > button div {{
            color: #FFFFFF !important;
        }}
        
        .stDownloadButton > button {{
            background: linear-gradient(135deg, #059669 0%, #10B981 100%);
            color: #FFFFFF !important;
            border: none;
            padding: 0.875rem 2rem;
            font-size: 1rem;
            font-weight: 600;
            border-radius: 10px;
            width: 100%;
            transition: all 0.3s ease;
            box-shadow: 0 4px 14px rgba(5, 150, 105, 0.25);
        }}
        
        .stDownloadButton > button:hover {{
            transform: translateY(-2px);
            box-shadow: 0 6px 20px rgba(5, 150, 105, 0.35);
        }}
        
        .stDownloadButton > button p,
        .stDownloadButton > button span {{
            color: #FFFFFF !important;
        }}
        
        .stProgress > div > div > div {{
            background: linear-gradient(90deg, {ACCENT_TEAL} 0%, #14B8A6 100%);
            border-radius: 10px;
        }}
        
        .stSuccess {{
            background-color: #ECFDF5;
            border: 1px solid #A7F3D0;
            border-radius: 10px;
        }}
        
        .stWarning {{
            background-color: #FFFBEB;
            border: 1px solid #FDE68A;
            border-radius: 10px;
        }}
        
        .stError {{
            background-color: #FEF2F2;
            border: 1px solid #FECACA;
            border-radius: 10px;
        }}
        
        .stInfo {{
            background-color: #EFF6FF;
            border: 1px solid #BFDBFE;
            border-radius: 10px;
        }}
        
        .metric-card {{
            background: {CARD_WHITE};
            border-radius: 12px;
            padding: 1.5rem;
            text-align: center;
            border: 1px solid {BORDER_COLOR};
            transition: all 0.2s ease;
        }}
        
        .metric-card:hover {{
            box-shadow: 0 4px 12px rgba(0, 0, 0, 0.08);
        }}
        
        .metric-value {{
            font-size: 1.75rem;
            font-weight: 700;
            color: {KPMG_BLUE};
            margin-bottom: 0.25rem;
        }}
        
        .metric-label {{
            font-size: 0.85rem;
            color: {TEXT_MEDIUM};
            font-weight: 500;
        }}
        
        .streamlit-expanderHeader {{
            background: {CARD_WHITE} !important;
            border: 1px solid {BORDER_COLOR} !important;
            border-radius: 8px !important;
            padding: 12px 16px !important;
        }}
        
        .streamlit-expanderHeader:hover {{
            background: {BG_LIGHT} !important;
        }}
        
        .streamlit-expanderHeader p,
        .streamlit-expanderHeader span,
        .streamlit-expanderHeader div {{
            color: {TEXT_DARK} !important;
            font-weight: 600 !important;
        }}
        
        .streamlit-expanderHeader svg {{
            fill: {TEXT_DARK} !important;
        }}
        
        [data-testid="stExpander"] {{
            border: none !important;
            background: transparent !important;
        }}
        
        [data-testid="stExpander"] summary {{
            background: {CARD_WHITE} !important;
            border: 1px solid {BORDER_COLOR} !important;
            border-radius: 8px !important;
        }}
        
        [data-testid="stExpander"] summary:hover {{
            background: {BG_LIGHT} !important;
        }}
        
        [data-testid="stExpander"] summary span,
        [data-testid="stExpander"] summary p {{
            color: {TEXT_DARK} !important;
            font-weight: 600 !important;
        }}
        
        .streamlit-expanderContent {{
            background: {CARD_WHITE};
            border: 1px solid {BORDER_COLOR};
            border-top: none;
            border-radius: 0 0 8px 8px;
            margin-top: -1px;
        }}
        
        .dataframe th {{
            background: {SLATE_DARK} !important;
            color: #FFFFFF !important;
            font-weight: 600 !important;
        }}
        
        .dataframe td {{
            color: {TEXT_DARK} !important;
        }}
        
        .main h1, .main h2, .main h3 {{
            color: {TEXT_DARK} !important;
        }}
        
        .main p {{
            color: {TEXT_MEDIUM} !important;
        }}
        
        [data-testid="stMetricValue"] {{
            color: {KPMG_BLUE} !important;
        }}
        
        [data-testid="stMetricLabel"] {{
            color: {TEXT_MEDIUM} !important;
        }}
        
        .stSlider > div > div > div {{
            background: {ACCENT_TEAL} !important;
        }}
        
        .stSlider label {{
            color: {TEXT_DARK} !important;
        }}
        
        .stSlider p {{
            color: {TEXT_DARK} !important;
        }}
        
        /* Selection option cards */
        .option-card {{
            background: {CARD_WHITE};
            border: 2px solid {BORDER_COLOR};
            border-radius: 12px;
            padding: 1rem;
            text-align: center;
            cursor: pointer;
            transition: all 0.2s ease;
            min-height: 90px;
            display: flex;
            flex-direction: column;
            justify-content: center;
            align-items: center;
        }}
        
        .option-card:hover {{
            border-color: {ACCENT_TEAL};
            box-shadow: 0 4px 12px rgba(13, 148, 136, 0.15);
        }}
        
        .option-card-selected {{
            background: linear-gradient(135deg, rgba(13, 148, 136, 0.12) 0%, rgba(13, 148, 136, 0.06) 100%) !important;
            border: 3px solid {ACCENT_TEAL} !important;
            box-shadow: 0 4px 16px rgba(13, 148, 136, 0.25) !important;
        }}
        
        .option-card-selected-blue {{
            background: linear-gradient(135deg, rgba(0, 51, 141, 0.12) 0%, rgba(0, 51, 141, 0.06) 100%) !important;
            border: 3px solid {KPMG_BLUE} !important;
            box-shadow: 0 4px 16px rgba(0, 51, 141, 0.25) !important;
        }}
        
        .option-icon {{
            font-size: 1.5rem;
            margin-bottom: 0.35rem;
        }}
        
        .option-name {{
            font-weight: 600;
            color: {TEXT_DARK};
            font-size: 0.9rem;
            margin-bottom: 0.15rem;
        }}
        
        .option-desc {{
            font-size: 0.75rem;
            color: {TEXT_MEDIUM};
        }}
        
        .selected-badge {{
            display: inline-block;
            background: {ACCENT_TEAL};
            color: white;
            font-size: 0.65rem;
            font-weight: 600;
            padding: 2px 8px;
            border-radius: 10px;
            margin-top: 6px;
            text-transform: uppercase;
            letter-spacing: 0.5px;
        }}
        
        .selected-badge-blue {{
            background: {KPMG_BLUE};
        }}
        
        /* Hide streamlit button styling for option cards */
        .option-btn > button {{
            background: transparent !important;
            border: none !important;
            box-shadow: none !important;
            padding: 0 !important;
            width: 100% !important;
        }}
        
        .option-btn > button:hover {{
            background: transparent !important;
            transform: none !important;
            box-shadow: none !important;
        }}
        
        .option-btn > button:focus {{
            box-shadow: none !important;
        }}
    </style>
""", unsafe_allow_html=True)

st.markdown(f"""
    <div class="top-header">
        <div class="header-left">
            <div class="header-icon">📊</div>
            <div>
                <div class="header-title">PDF to Excel Converter</div>
                <div class="header-subtitle">Extract tables from PDF documents</div>
            </div>
        </div>
        <div class="header-logo">
            <img src="https://kpmg.com/content/experience-fragments/kpmgpublic/in/en/site/header/master/_jcr_content/root/header/logo.coreimg.svg/1732260814565/logo.svg" alt="KPMG Logo">
        </div>
    </div>
""", unsafe_allow_html=True)

if 'extraction_method' not in st.session_state:
    st.session_state.extraction_method = 'auto'
if 'sheet_mode' not in st.session_state:
    st.session_state.sheet_mode = 'separate'
if 'min_accuracy' not in st.session_state:
    st.session_state.min_accuracy = 60
if 'dedup_threshold' not in st.session_state:
    st.session_state.dedup_threshold = 85


def extract_tables_camelot(pdf_path, page_num):
    tables = []
    try:
        lattice_tables = camelot.read_pdf(pdf_path, pages=str(page_num), flavor='lattice', line_scale=40)
        for table in lattice_tables:
            if table.accuracy > 50 and not table.df.empty:
                tables.append({
                    'method': 'camelot-lattice',
                    'df': table.df.copy(),
                    'accuracy': table.accuracy,
                    'page': page_num
                })
    except Exception:
        pass
    
    if not tables:
        try:
            stream_tables = camelot.read_pdf(pdf_path, pages=str(page_num), flavor='stream')
            for table in stream_tables:
                if table.accuracy > 50 and not table.df.empty:
                    tables.append({
                        'method': 'camelot-stream',
                        'df': table.df.copy(),
                        'accuracy': table.accuracy,
                        'page': page_num
                    })
        except Exception:
            pass
    
    return tables


def extract_tables_tabula(pdf_path, page_num):
    tables = []
    try:
        tabula_tables = tabula.read_pdf(
            pdf_path,
            pages=page_num,
            multiple_tables=True,
            lattice=True,
            guess=False,
            pandas_options={'header': None}
        )
        for df in tabula_tables:
            if not df.empty and len(df.columns) > 0 and len(df) > 0:
                df_clean = df.copy()
                df_clean.columns = [f'Col_{i}' for i in range(len(df_clean.columns))]
                tables.append({
                    'method': 'tabula-lattice',
                    'df': df_clean,
                    'accuracy': 80,
                    'page': page_num
                })
    except Exception:
        pass
    
    if not tables:
        try:
            tabula_tables = tabula.read_pdf(
                pdf_path,
                pages=page_num,
                multiple_tables=True,
                stream=True,
                guess=True,
                pandas_options={'header': None}
            )
            for df in tabula_tables:
                if not df.empty and len(df.columns) > 0 and len(df) > 0:
                    df_clean = df.copy()
                    df_clean.columns = [f'Col_{i}' for i in range(len(df_clean.columns))]
                    tables.append({
                        'method': 'tabula-stream',
                        'df': df_clean,
                        'accuracy': 75,
                        'page': page_num
                    })
        except Exception:
            pass
    
    return tables


def extract_tables_pdfplumber(pdf_path, page_num):
    tables = []
    try:
        with pdfplumber.open(pdf_path) as pdf:
            if page_num <= len(pdf.pages):
                page = pdf.pages[page_num - 1]
                page_tables = page.extract_tables()
                
                for table_data in page_tables:
                    if table_data and len(table_data) > 0:
                        df = pd.DataFrame(table_data)
                        df.columns = [f'Col_{i}' for i in range(len(df.columns))]
                        df = df.dropna(how='all').reset_index(drop=True)
                        df = df.dropna(axis=1, how='all')
                        
                        if not df.empty and len(df) > 0:
                            tables.append({
                                'method': 'pdfplumber',
                                'df': df,
                                'accuracy': 70,
                                'page': page_num
                            })
    except Exception:
        pass
    
    return tables


def extract_tables_from_pdf(pdf_path, page_num, method="auto", min_accuracy=60):
    tables = []
    
    if method == "auto":
        tables = extract_tables_camelot(pdf_path, page_num)
        if not tables:
            tables = extract_tables_tabula(pdf_path, page_num)
        if not tables:
            tables = extract_tables_pdfplumber(pdf_path, page_num)
    elif method == "camelot":
        tables = extract_tables_camelot(pdf_path, page_num)
    elif method == "tabula":
        tables = extract_tables_tabula(pdf_path, page_num)
    elif method == "pdfplumber":
        tables = extract_tables_pdfplumber(pdf_path, page_num)
    
    tables = [t for t in tables if t['accuracy'] >= min_accuracy]
    
    return tables


def clean_table(df):
    df = df.copy()
    df = df.fillna('')
    df = df.astype(str)
    df = df.apply(lambda x: x.str.strip())
    df = df.replace('nan', '')
    df = df.replace('None', '')
    
    empty_rows = df.apply(lambda row: all(cell == '' for cell in row), axis=1)
    df = df[~empty_rows].reset_index(drop=True)
    
    empty_cols = df.apply(lambda col: all(cell == '' for cell in col), axis=0)
    df = df.loc[:, ~empty_cols]
    
    if not df.empty:
        df.columns = [f'Col_{i}' for i in range(len(df.columns))]
    
    return df


def get_table_signature(df):
    if df.empty:
        return ""
    
    content = ' '.join(df.values.flatten().astype(str))
    content = ''.join(content.lower().split())
    return content


def are_tables_similar(df1, df2, threshold=0.85):
    if df1.empty or df2.empty:
        return False
    
    if abs(df1.shape[0] - df2.shape[0]) > 2 or abs(df1.shape[1] - df2.shape[1]) > 2:
        return False
    
    sig1 = get_table_signature(df1)
    sig2 = get_table_signature(df2)
    
    if not sig1 or not sig2:
        return False
    
    len_sim = min(len(sig1), len(sig2)) / max(len(sig1), len(sig2)) if max(len(sig1), len(sig2)) > 0 else 0
    
    if len_sim < 0.5:
        return False
    
    min_len = min(len(sig1), len(sig2))
    sample_size = min(100, min_len)
    
    if sample_size == 0:
        return True
    
    matches = sum(1 for i in range(sample_size) if sig1[i] == sig2[i])
    char_similarity = matches / sample_size
    
    return char_similarity >= threshold


def deduplicate_tables(all_tables, threshold=0.85):
    if not all_tables:
        return []
    
    for table in all_tables:
        table['df'] = clean_table(table['df'])
    
    all_tables = [t for t in all_tables if not t['df'].empty and len(t['df']) > 0]
    
    if not all_tables:
        return []
    
    unique_tables = []
    
    for table in all_tables:
        is_duplicate = False
        
        for idx, existing in enumerate(unique_tables):
            if are_tables_similar(table['df'], existing['df'], threshold):
                is_duplicate = True
                if table['accuracy'] > existing['accuracy']:
                    unique_tables[idx] = table
                break
        
        if not is_duplicate:
            unique_tables.append(table)
    
    return unique_tables


def write_excel_file(tables, output_path, sheet_mode):
    wb = Workbook()
    if wb.active:
        wb.remove(wb.active)
    
    header_fill = PatternFill(start_color="00338D", end_color="00338D", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11, name='Calibri')
    cell_font = Font(color="1A1A1A", size=10, name='Calibri')
    border = Border(
        left=Side(style='thin', color='E2E8F0'),
        right=Side(style='thin', color='E2E8F0'),
        top=Side(style='thin', color='E2E8F0'),
        bottom=Side(style='thin', color='E2E8F0')
    )
    alt_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    
    if sheet_mode == "separate":
        for idx, table_dict in enumerate(tables, 1):
            df = table_dict['df']
            page = table_dict.get('page', '?')
            
            sheet_name = f"Table_{idx}_P{page}"[:31]
            ws = wb.create_sheet(title=sheet_name)
            
            for r_idx, row in enumerate(df.values, 1):
                for c_idx, value in enumerate(row, 1):
                    cell = ws.cell(row=r_idx, column=c_idx)
                    cell.value = value if value and str(value).strip() else ""
                    cell.border = border
                    cell.alignment = Alignment(wrap_text=True, vertical='center', horizontal='left')
                    
                    if r_idx == 1:
                        cell.fill = header_fill
                        cell.font = header_font
                        cell.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
                    else:
                        cell.font = cell_font
                        if r_idx % 2 == 0:
                            cell.fill = alt_fill
            
            for col_idx in range(1, len(df.columns) + 1):
                max_length = 0
                for row_idx in range(1, len(df) + 1):
                    try:
                        cell_value = str(ws.cell(row=row_idx, column=col_idx).value or "")
                        if len(cell_value) > max_length:
                            max_length = len(cell_value)
                    except Exception:
                        pass
                adjusted_width = min(max(max_length + 2, 10), 50)
                ws.column_dimensions[get_column_letter(col_idx)].width = adjusted_width
    
    else:
        ws = wb.create_sheet(title="All_Tables")
        current_row = 1
        
        label_font = Font(bold=True, size=12, color="00338D", name='Calibri')
        meta_font = Font(italic=True, size=9, color="64748B", name='Calibri')
        
        for idx, table_dict in enumerate(tables, 1):
            df = table_dict['df']
            page = table_dict.get('page', '?')
            accuracy = table_dict.get('accuracy', 0)
            
            label_cell = ws.cell(row=current_row, column=1)
            label_cell.value = f"Table {idx}"
            label_cell.font = label_font
            
            meta_cell = ws.cell(row=current_row, column=2)
            meta_cell.value = f"Page {page} | Accuracy: {accuracy:.0f}%"
            meta_cell.font = meta_font
            
            current_row += 1
            
            for r_idx, row in enumerate(df.values):
                for c_idx, value in enumerate(row, 1):
                    cell = ws.cell(row=current_row, column=c_idx)
                    cell.value = value if value and str(value).strip() else ""
                    cell.border = border
                    cell.alignment = Alignment(wrap_text=True, vertical='center', horizontal='left')
                    
                    if r_idx == 0:
                        cell.fill = header_fill
                        cell.font = header_font
                        cell.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
                    else:
                        cell.font = cell_font
                        if r_idx % 2 == 1:
                            cell.fill = alt_fill
                
                current_row += 1
            
            current_row += 2
        
        for col_idx in range(1, ws.max_column + 1):
            max_length = 0
            for row_idx in range(1, ws.max_row + 1):
                try:
                    cell_value = str(ws.cell(row=row_idx, column=col_idx).value or "")
                    if len(cell_value) > max_length:
                        max_length = len(cell_value)
                except Exception:
                    pass
            adjusted_width = min(max(max_length + 2, 10), 50)
            ws.column_dimensions[get_column_letter(col_idx)].width = adjusted_width
    
    wb.save(output_path)


st.markdown(f"""
    <div class="content-card">
        <div class="welcome-container">
            <div class="welcome-icon">📊</div>
            <div class="welcome-title">Welcome to PDF Table Extractor</div>
            <div class="welcome-text">
                Upload a PDF document to automatically extract tables and convert them to a professionally formatted Excel workbook.
            </div>
            <div class="features-grid">
                <div class="feature-item">
                    <span class="feature-check">✓</span>
                    <span>Smart duplicate detection</span>
                </div>
                <div class="feature-item">
                    <span class="feature-check">✓</span>
                    <span>Multiple extraction methods</span>
                </div>
                <div class="feature-item">
                    <span class="feature-check">✓</span>
                    <span>Professional Excel formatting</span>
                </div>
            </div>
        </div>
    </div>
""", unsafe_allow_html=True)

st.markdown('<div class="content-card">', unsafe_allow_html=True)
st.markdown('<p class="section-title">Upload Your PDF</p>', unsafe_allow_html=True)
st.markdown('<p class="section-subtitle">Drag and drop or click to browse for PDF files containing tables</p>', unsafe_allow_html=True)

uploaded_file = st.file_uploader(
    "Upload PDF",
    type=['pdf'],
    label_visibility="collapsed",
    key="pdf_uploader"
)
st.markdown('</div>', unsafe_allow_html=True)

st.markdown('<div class="content-card">', unsafe_allow_html=True)
st.markdown('<p class="section-title">Extraction Method</p>', unsafe_allow_html=True)
st.markdown('<p class="section-subtitle">Choose how to extract tables from your PDF</p>', unsafe_allow_html=True)

methods = [
    {"key": "auto", "icon": "🎯", "name": "Auto", "desc": "Best Quality"},
    {"key": "camelot", "icon": "📐", "name": "Camelot", "desc": "Bordered Tables"},
    {"key": "tabula", "icon": "📊", "name": "Tabula", "desc": "Mixed Tables"},
    {"key": "pdfplumber", "icon": "📝", "name": "PDFPlumber", "desc": "Text-based"}
]

method_cols = st.columns(4)
for i, method in enumerate(methods):
    with method_cols[i]:
        is_selected = st.session_state.extraction_method == method["key"]
        selected_class = "option-card-selected" if is_selected else ""
        badge_html = '<span class="selected-badge">Selected</span>' if is_selected else ""
        
        st.markdown(f"""
            <div class="option-card {selected_class}">
                <div class="option-icon">{method['icon']}</div>
                <div class="option-name">{method['name']}</div>
                <div class="option-desc">{method['desc']}</div>
                {badge_html}
            </div>
        """, unsafe_allow_html=True)
        
        if st.button("Select", key=f"method_{method['key']}", use_container_width=True):
            st.session_state.extraction_method = method["key"]
            st.rerun()

st.markdown('</div>', unsafe_allow_html=True)

st.markdown('<div class="content-card">', unsafe_allow_html=True)
st.markdown('<p class="section-title">Output Format</p>', unsafe_allow_html=True)
st.markdown('<p class="section-subtitle">How should tables be organized in the Excel file?</p>', unsafe_allow_html=True)

formats = [
    {"key": "separate", "icon": "📑", "name": "Separate Sheets", "desc": "One sheet per table"},
    {"key": "single", "icon": "📄", "name": "Single Sheet", "desc": "All tables combined"}
]

format_cols = st.columns(2)
for i, fmt in enumerate(formats):
    with format_cols[i]:
        is_selected = st.session_state.sheet_mode == fmt["key"]
        selected_class = "option-card-selected-blue" if is_selected else ""
        badge_html = '<span class="selected-badge selected-badge-blue">Selected</span>' if is_selected else ""
        
        st.markdown(f"""
            <div class="option-card {selected_class}">
                <div class="option-icon">{fmt['icon']}</div>
                <div class="option-name">{fmt['name']}</div>
                <div class="option-desc">{fmt['desc']}</div>
                {badge_html}
            </div>
        """, unsafe_allow_html=True)
        
        if st.button("Select", key=f"format_{fmt['key']}", use_container_width=True):
            st.session_state.sheet_mode = fmt["key"]
            st.rerun()

st.markdown('</div>', unsafe_allow_html=True)

with st.expander("⚙️ Advanced Settings"):
    settings_col1, settings_col2 = st.columns(2)
    
    with settings_col1:
        st.session_state.min_accuracy = st.slider(
            "Minimum Accuracy (%)",
            min_value=50,
            max_value=95,
            value=st.session_state.min_accuracy,
            step=5,
            help="Tables with accuracy below this threshold will be excluded"
        )
    
    with settings_col2:
        st.session_state.dedup_threshold = st.slider(
            "Duplicate Detection Threshold (%)",
            min_value=70,
            max_value=100,
            value=st.session_state.dedup_threshold,
            step=5,
            help="Higher values = stricter duplicate detection"
        )

if uploaded_file:
    st.markdown('<div class="content-card">', unsafe_allow_html=True)
    st.markdown('<p class="section-title">File Details</p>', unsafe_allow_html=True)
    
    col1, col2, col3 = st.columns(3)
    with col1:
        st.markdown(f"""
            <div class="metric-card">
                <div class="metric-value">📄</div>
                <div class="metric-label">{uploaded_file.name[:25]}{'...' if len(uploaded_file.name) > 25 else ''}</div>
            </div>
        """, unsafe_allow_html=True)
    
    with col2:
        file_size = len(uploaded_file.getvalue()) / 1024
        size_str = f"{file_size:.1f} KB" if file_size < 1024 else f"{file_size/1024:.2f} MB"
        st.markdown(f"""
            <div class="metric-card">
                <div class="metric-value">{size_str}</div>
                <div class="metric-label">File Size</div>
            </div>
        """, unsafe_allow_html=True)
    
    with col3:
        method_display = {'auto': 'Auto', 'camelot': 'Camelot', 'tabula': 'Tabula', 'pdfplumber': 'PDFPlumber'}
        st.markdown(f"""
            <div class="metric-card">
                <div class="metric-value">{method_display[st.session_state.extraction_method]}</div>
                <div class="metric-label">Extraction Mode</div>
            </div>
        """, unsafe_allow_html=True)
    
    st.markdown("<br>", unsafe_allow_html=True)
    
    if st.button("Extract Tables", type="primary", use_container_width=True):
        with st.spinner("Processing PDF..."):
            with tempfile.NamedTemporaryFile(delete=False, suffix='.pdf') as tmp_file:
                tmp_file.write(uploaded_file.getvalue())
                pdf_path = tmp_file.name
            
            try:
                with pdfplumber.open(pdf_path) as pdf:
                    num_pages = len(pdf.pages)
                
                all_tables = []
                progress_bar = st.progress(0)
                status_text = st.empty()
                
                for page_num in range(1, num_pages + 1):
                    status_text.text(f"Scanning page {page_num} of {num_pages}...")
                    page_tables = extract_tables_from_pdf(
                        pdf_path, 
                        page_num, 
                        method=st.session_state.extraction_method,
                        min_accuracy=st.session_state.min_accuracy
                    )
                    all_tables.extend(page_tables)
                    progress_bar.progress(page_num / num_pages)
                
                status_text.text("Removing duplicates...")
                unique_tables = deduplicate_tables(all_tables, threshold=st.session_state.dedup_threshold/100)
                
                progress_bar.empty()
                status_text.empty()
                
                if unique_tables:
                    output_path = tempfile.mktemp(suffix='.xlsx')
                    write_excel_file(unique_tables, output_path, st.session_state.sheet_mode)
                    
                    with open(output_path, 'rb') as f:
                        excel_data = f.read()
                    
                    os.unlink(output_path)
                    os.unlink(pdf_path)
                    
                    st.success(f"Successfully extracted {len(unique_tables)} table(s) from {num_pages} page(s)")
                    
                    col1, col2, col3, col4 = st.columns(4)
                    with col1:
                        st.metric("Tables Found", len(unique_tables))
                    with col2:
                        st.metric("Pages Scanned", num_pages)
                    with col3:
                        avg_accuracy = sum(t['accuracy'] for t in unique_tables) / len(unique_tables)
                        st.metric("Avg Accuracy", f"{avg_accuracy:.0f}%")
                    with col4:
                        st.metric("Duplicates Removed", len(all_tables) - len(unique_tables))
                    
                    st.markdown("<br>", unsafe_allow_html=True)
                    
                    st.download_button(
                        label="Download Excel File",
                        data=excel_data,
                        file_name=f"{uploaded_file.name.replace('.pdf', '')}_tables.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )
                    
                    st.markdown("<br>", unsafe_allow_html=True)
                    st.markdown("### Preview Tables")
                    
                    for idx, table_dict in enumerate(unique_tables, 1):
                        with st.expander(f"Table {idx} - Page {table_dict.get('page', '?')} (Accuracy: {table_dict['accuracy']:.0f}%)"):
                            st.dataframe(
                                table_dict['df'],
                                use_container_width=True,
                                hide_index=True
                            )
                
                else:
                    st.warning("No tables found in the PDF. Try adjusting the settings.")
                    os.unlink(pdf_path)
                
            except Exception as e:
                st.error(f"Error processing PDF: {str(e)}")
                if os.path.exists(pdf_path):
                    os.unlink(pdf_path)
    
    st.markdown('</div>', unsafe_allow_html=True)
