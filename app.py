import streamlit as st
import pandas as pd
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib import colors
import io
import os
import re
import datetime

# ==========================================
# 1. 基礎設定與工具函數
# ==========================================

def register_chinese_font():
    font_path = "Kai.ttf"
    try:
        pdfmetrics.registerFont(TTFont('Kai', font_path))
        return 'Kai'
    except:
        return 'Helvetica'

def clean_text(text):
    if not isinstance(text, str):
        return str(text)
    text = re.sub(r'【】(.*?)【】', r'<u>\1</u>', text)
    text = re.sub(r'[\r\n\t]+', '', text).strip()
    return text

def format_excel_date(date_value):
    """處理 Excel 日期格式 (例如 46023 -> 2026-01-01)"""
    if isinstance(date_value, (int, float)):
        # Excel base date is usually Dec 30, 1899
        temp_date = datetime.datetime(1899, 12, 30) + datetime.timedelta(days=date_value)
        return temp_date.strftime("%Y年%m月%d日")
    return str(date_value)

def get_styles(font_name):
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
# 2. 題型生成模組
# ==========================================

def generate_fill_in_blanks(elements, df, styles, show_word_bank):
    if df.empty: return
    elements.append(Paragraph("一、供詞填充 (請在橫線上填上適當的詞語)", styles['SectionTitle']))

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

    for index, row in df.iterrows():
        content = clean_text(row['Content'])
        marks = str(row['Marks']) if pd.notna(row['Marks']) else "2"
        q_data = [[
            Paragraph(f"{index + 1}.", styles['Question']),
            Paragraph(content, styles['Question']),
            Paragraph(f"({marks}分)", styles['Normal'])
        ]]
        q_table = Table(q_data, colWidths=[10*mm, 150*mm, 20*mm])
        q_table.setStyle(TableStyle([
            ('VALIGN', (0,0), (-1,-1), 'TOP'),
            ('BOTTOMPADDING', (0,0), (-1,-1), 5),
            ('ALIGN', (2,0), (2,0), 'RIGHT'),
        ]))
        elements.append(q_table)
    elements.append(Spacer(1, 10*mm))

def generate_rewriting(elements, df, styles):
    if df.empty: return
    elements.append(Paragraph("二、改寫句子", styles['SectionTitle']))
    for index, row in df.iterrows():
        question = clean_text(row['Question'])
        marks = str(row['Marks'])
        q_text = f"{index + 1}. {question} ({marks}分)"
        elements.append(Paragraph(q_text, styles['Question']))
        elements.append(Spacer(1, 5*mm))
        line = "________________________________________________________________________"
        elements.append(Paragraph(line, styles['Question']))
        elements.append(Spacer(1, 8*mm))

def generate_matching(elements, df, styles):
    if df.empty: return
    elements.append(Paragraph("三、配對題", styles['SectionTitle']))
    elements.append(Paragraph("(配對題功能開發中...)", styles['Normal']))
    elements.append(Spacer(1, 10*mm))

# ==========================================
# 3. 主邏輯控制器 (含診斷功能)
# ==========================================

def main_generator(excel_file):
    xls = pd.ExcelFile(excel_file)
    
    # --- 診斷報告 ---
    diagnosis = []
    diagnosis.append(f"📂 讀取到的分頁: {xls.sheet_names}")
    
    if 'Config' not in xls.sheet_names:
        return None, "找不到 Config 分頁", diagnosis
    
    config_df = pd.read_excel(xls, 'Config')
    # 確保 Key 和 Value 欄位存在
    if 'Key' not in config_df.columns or 'Value' not in config_df.columns:
         return None, "Config 分頁缺少 'Key' 或 'Value' 欄位標題", diagnosis

    config = dict(zip(config_df['Key'], config_df['Value']))
    diagnosis.append(f"⚙️ Config 設定: {config}")
    
    # 檢查 Sections
    if 'Sections' not in config:
        diagnosis.append("❌ 錯誤: Config 中找不到 'Sections' 這個 Key！")
        sections = []
    else:
        sections_raw = str(config.get('Sections', ''))
        sections = [s.strip() for s in sections_raw.split(',')]
        diagnosis.append(f"📋 預計生成題型 (Sections): {sections}")

    # 讀取學校
    school_name = "聖馬可小學"
    if 'Schools' in xls.sheet_names:
        schools_df = pd.read_excel(xls, 'Schools')
        if not schools_df.empty:
            school_name = schools_df.iloc[0]['School_Name']

    # 初始化 PDF
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, 
                            rightMargin=15*mm, leftMargin=15*mm, 
                            topMargin=15*mm, bottomMargin=15*mm)
    elements = []
    font_name = register_chinese_font()
    styles = get_styles(font_name)
    
    # 畫標頭
    paper_date = format_excel_date(config.get('Date', ''))
    elements.append(Paragraph(school_name, styles['School']))
    elements.append(Paragraph(str(config.get('Paper_Title', '中文試卷')), styles['Title']))
    elements.append(Paragraph(f"姓名：__________   日期：{paper_date}   限時：{config.get('Time_Allowed', '')}", styles['Info']))
    
    # 生成題目
    for section in sections:
        if section == 'FillInBlanks':
            sheet_name = 'DB_FillInBlanks'
            if sheet_name in xls.sheet_names:
                diagnosis.append(f"✅ 正在生成 {section} (找到分頁 {sheet_name})")
                df = pd.read_excel(xls, sheet_name)
                show_wb = str(config.get('Show_Word_Bank', 'Yes')).lower() == 'yes'
                generate_fill_in_blanks(elements, df, styles, show_wb)
            else:
                diagnosis.append(f"⚠️ 跳過 {section}: 找不到分頁 '{sheet_name}'")
                
        elif section == 'Rewriting':
            sheet_name = 'DB_Rewriting'
            if sheet_name in xls.sheet_names:
                diagnosis.append(f"✅ 正在生成 {section} (找到分頁 {sheet_name})")
                df = pd.read_excel(xls, sheet_name)
                generate_rewriting(elements, df, styles)
            else:
                diagnosis.append(f"⚠️ 跳過 {section}: 找不到分頁 '{sheet_name}'")
                
        elif section == 'Matching':
            sheet_name = 'DB_Matching'
            if sheet_name in xls.sheet_names:
                diagnosis.append(f"✅ 正在生成 {section} (找到分頁 {sheet_name})")
                df = pd.read_excel(xls, sheet_name)
                generate_matching(elements, df, styles)
            else:
                diagnosis.append(f"⚠️ 跳過 {section}: 找不到分頁 '{sheet_name}'")
        else:
            diagnosis.append(f"❓ 未知題型: {section}")

    doc.build(elements)
    buffer.seek(0)
    return buffer, None, diagnosis

# ==========================================
# 4. Streamlit UI
# ==========================================

st.set_page_config(page_title="HK Worksheet System v4.1", layout="wide")
st.title("🇭🇰 香港小學中文試卷生成系統 (v4.1 診斷版)")

if not os.path.exists("Kai.ttf"):
    st.error("⚠️ 系統偵測不到 Kai.ttf 字型檔。")

col1, col2 = st.columns([2, 1])

with col1:
    uploaded_file = st.file_uploader("上傳 Excel 題庫", type=['xlsx'])
    if uploaded_file is not None:
        if st.button("🚀 生成試卷", type="primary"):
            pdf_buffer, error, diagnosis = main_generator(uploaded_file)
            
            # 顯示診斷報告
            with col2:
                st.subheader("🔍 系統診斷報告")
                for msg in diagnosis:
                    if "❌" in msg or "⚠️" in msg:
                        st.error(msg)
                    elif "✅" in msg:
                        st.success(msg)
                    else:
                        st.info(msg)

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
