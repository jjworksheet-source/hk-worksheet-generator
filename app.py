import streamlit as st
import pandas as pd
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_JUSTIFY
from reportlab.lib import colors
import io
import os
import re

# ==========================================
# 1. 基礎設定與工具函數 (Infrastructure)
# ==========================================

def register_chinese_font():
    """註冊中文字型"""
    font_path = "Kai.ttf"
    try:
        pdfmetrics.registerFont(TTFont('Kai', font_path))
        return 'Kai'
    except:
        return 'Helvetica'

def clean_text(text):
    """深度清洗文字：移除換行、全形空白、前後空白"""
    if not isinstance(text, str):
        return str(text)
    # 處理專名號
    text = re.sub(r'【】(.*?)【】', r'<u>\1</u>', text)
    # 移除所有換行和控制字元
    text = re.sub(r'[\r\n\t]+', '', text).strip()
    return text

def get_styles(font_name):
    """定義全域樣式"""
    styles = getSampleStyleSheet()
    return {
        'School': ParagraphStyle('School', parent=styles['Normal'], fontName=font_name, fontSize=22, alignment=TA_CENTER, spaceAfter=10*mm),
        'Title': ParagraphStyle('Title', parent=styles['Normal'], fontName=font_name, fontSize=18, alignment=TA_CENTER, spaceAfter=15*mm),
        'Info': ParagraphStyle('Info', parent=styles['Normal'], fontName=font_name, fontSize=12, spaceAfter=10*mm),
        'SectionTitle': ParagraphStyle('SecTitle', parent=styles['Normal'], fontName=font_name, fontSize=15, spaceAfter=5*mm, leading=20),
        'Question': ParagraphStyle('Question', parent=styles['Normal'], fontName=font_name, fontSize=13, leading=20, alignment=TA_LEFT),
        'Word': ParagraphStyle('Word', parent=styles['Normal'], fontName=font_name, fontSize=13, alignment=TA_CENTER),
        'Normal': ParagraphStyle('Normal_Custom', parent=styles['Normal'], fontName=font_name, fontSize=12)
    }

# ==========================================
# 2. 題型生成模組 (Question Modules)
# ==========================================

def generate_fill_in_blanks(elements, df, styles, show_word_bank):
    """生成供詞填充題模組"""
    if df.empty: return

    elements.append(Paragraph("一、供詞填充 (請在橫線上填上適當的詞語)", styles['SectionTitle']))

    # --- 1. 供詞欄 (Word Bank) ---
    if show_word_bank:
        all_words = []
        for words_str in df['Words']:
            if pd.notna(words_str):
                words = str(words_str).replace('，', ',').split(',')
                all_words.extend([w.strip() for w in words if w.strip()])
        unique_words = list(set(all_words))
        
        if unique_words:
            cols_per_row = 5
            table_data = []
            current_row = []
            for word in unique_words:
                current_row.append(Paragraph(word, styles['Word']))
                if len(current_row) == cols_per_row:
                    table_data.append(current_row)
                    current_row = []
            if current_row:
                while len(current_row) < cols_per_row:
                    current_row.append("")
                table_data.append(current_row)
            
            col_width = 180*mm / cols_per_row
            word_table = Table(table_data, colWidths=[col_width]*cols_per_row)
            word_table.setStyle(TableStyle([
                ('BOX', (0,0), (-1,-1), 1, colors.black),
                ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
                ('TOPPADDING', (0,0), (-1,-1), 8),
                ('BOTTOMPADDING', (0,0), (-1,-1), 8),
            ]))
            elements.append(word_table)
            elements.append(Spacer(1, 10*mm))

    # --- 2. 題目列表 (Questions) ---
    for index, row in df.iterrows():
        content = clean_text(row['Content'])
        marks = str(row['Marks']) if pd.notna(row['Marks']) else "2"
        
        # 兩欄表格：[題號, 題目] (未來可加第三欄：分數)
        q_data = [[
            Paragraph(f"{index + 1}.", styles['Question']),
            Paragraph(content, styles['Question']),
            Paragraph(f"({marks}分)", styles['Normal'])
        ]]
        
        q_table = Table(q_data, colWidths=[10*mm, 150*mm, 20*mm])
        q_table.setStyle(TableStyle([
            ('VALIGN', (0,0), (-1,-1), 'TOP'),
            ('BOTTOMPADDING', (0,0), (-1,-1), 5),
            ('ALIGN', (2,0), (2,0), 'RIGHT'), # 分數靠右
        ]))
        elements.append(q_table)
    
    elements.append(Spacer(1, 10*mm))

def generate_rewriting(elements, df, styles):
    """生成改寫句子模組 (Placeholder)"""
    if df.empty: return
    
    elements.append(Paragraph("二、改寫句子", styles['SectionTitle']))
    
    for index, row in df.iterrows():
        question = clean_text(row['Question'])
        marks = str(row['Marks'])
        
        # 題目行
        q_text = f"{index + 1}. {question} ({marks}分)"
        elements.append(Paragraph(q_text, styles['Question']))
        elements.append(Spacer(1, 5*mm))
        
        # 作答橫線 (畫一條底線)
        # 這裡暫時用文字底線模擬，未來可用 Drawing 畫實線
        line = "________________________________________________________________________"
        elements.append(Paragraph(line, styles['Question']))
        elements.append(Spacer(1, 8*mm))

def generate_matching(elements, df, styles):
    """生成配對題模組 (Placeholder)"""
    if df.empty: return
    
    elements.append(Paragraph("三、配對題 (請將左邊與右邊相關的詞語連線)", styles['SectionTitle']))
    elements.append(Paragraph("(此部分功能開發中，將顯示配對內容...)", styles['Normal']))
    elements.append(Spacer(1, 10*mm))

# ==========================================
# 3. 主邏輯控制器 (Main Controller)
# ==========================================

def main_generator(excel_file):
    """讀取 Excel 並指揮生成流程"""
    xls = pd.ExcelFile(excel_file)
    
    # 1. 讀取 Config
    if 'Config' not in xls.sheet_names:
        return None, "找不到 Config 分頁"
    
    config_df = pd.read_excel(xls, 'Config')
    # 將 Config 轉為字典方便存取
    config = dict(zip(config_df['Key'], config_df['Value']))
    
    # 2. 讀取 Schools (暫時只讀取第一個，未來可做選擇)
    school_name = "聖馬可小學" # 預設
    if 'Schools' in xls.sheet_names:
        schools_df = pd.read_excel(xls, 'Schools')
        if not schools_df.empty:
            # 這裡假設 Config 裡有 School_ID，這裡做對應 (簡化版先直接取第一間)
            school_name = schools_df.iloc[0]['School_Name']

    # 3. 初始化 PDF
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, 
                            rightMargin=15*mm, leftMargin=15*mm, 
                            topMargin=15*mm, bottomMargin=15*mm)
    elements = []
    font_name = register_chinese_font()
    styles = get_styles(font_name)
    
    # 4. 畫標頭
    elements.append(Paragraph(school_name, styles['School']))
    elements.append(Paragraph(str(config.get('Paper_Title', '中文試卷')), styles['Title']))
    elements.append(Paragraph(f"姓名：__________   日期：{config.get('Date', '')}   限時：{config.get('Time_Allowed', '')}", styles['Info']))
    
    # 5. 根據 Config 的 Sections 順序生成題目
    sections = str(config.get('Sections', '')).split(',')
    
    for section in sections:
        section = section.strip()
        
        if section == 'FillInBlanks' and 'DB_FillInBlanks' in xls.sheet_names:
            df = pd.read_excel(xls, 'DB_FillInBlanks')
            show_wb = str(config.get('Show_Word_Bank', 'Yes')).lower() == 'yes'
            generate_fill_in_blanks(elements, df, styles, show_wb)
            
        elif section == 'Rewriting' and 'DB_Rewriting' in xls.sheet_names:
            df = pd.read_excel(xls, 'DB_Rewriting')
            generate_rewriting(elements, df, styles)
            
        elif section == 'Matching' and 'DB_Matching' in xls.sheet_names:
            df = pd.read_excel(xls, 'DB_Matching')
            generate_matching(elements, df, styles)

    # 6. 建立 PDF
    doc.build(elements)
    buffer.seek(0)
    return buffer, None

# ==========================================
# 4. Streamlit UI
# ==========================================

st.set_page_config(page_title="HK Worksheet System v4.0")
st.title("🇭🇰 香港小學中文試卷生成系統 (架構版 v4.0)")

if not os.path.exists("Kai.ttf"):
    st.error("⚠️ 系統偵測不到 Kai.ttf 字型檔，請確保它在資料夾中。")

st.info("💡 請上傳符合 v4.0 規範的 Excel 檔案 (包含 Config, Schools, DB_... 分頁)")

uploaded_file = st.sidebar.file_uploader("上傳 Excel 題庫", type=['xlsx'])

if uploaded_file is not None:
    if st.button("🚀 生成全份試卷", type="primary"):
        try:
            pdf_buffer, error = main_generator(uploaded_file)
            
            if error:
                st.error(f"生成失敗：{error}")
            else:
                st.success("✅ 試卷生成成功！")
                st.download_button(
                    label="⬇️ 下載 PDF 試卷",
                    data=pdf_buffer,
                    file_name="generated_paper.pdf",
                    mime="application/pdf"
                )
        except Exception as e:
            st.error(f"發生未預期的錯誤：{e}")
            st.exception(e)
