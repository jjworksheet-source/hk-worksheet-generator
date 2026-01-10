import streamlit as st
import pandas as pd
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_JUSTIFY
from reportlab.lib import colors
import io
import os
import re
import math

# --- 1. 字體設定 ---
def register_chinese_font():
    font_path = "Kai.ttf"
    try:
        pdfmetrics.registerFont(TTFont('Kai', font_path))
        return True
    except:
        return False

# --- 2. 文字處理函數 ---
def process_text_format(text):
    if not isinstance(text, str):
        return str(text)
    
    # 處理專名號
    processed_text = re.sub(r'【】(.*?)【】', r'<u>\1</u>', text)
    
    # 清洗所有換行和控制字元
    processed_text = re.sub(r'[\r\n\t]+', '', processed_text).strip()
    
    return processed_text

# --- 3. PDF 生成核心 ---
def pdf_generator(school_name, title, data_dict, show_word_bank):
    buffer = io.BytesIO()
    # 調整邊距，讓試卷看起來更寬敞
    doc = SimpleDocTemplate(buffer, pagesize=A4, 
                            rightMargin=15*mm, leftMargin=15*mm, 
                            topMargin=15*mm, bottomMargin=15*mm)
    
    elements = []
    font_name = 'Kai' if register_chinese_font() else 'Helvetica'
    styles = getSampleStyleSheet()
    
    # 定義樣式
    style_school = ParagraphStyle('School', parent=styles['Normal'], fontName=font_name, fontSize=22, alignment=TA_CENTER, spaceAfter=10*mm)
    style_title = ParagraphStyle('Title', parent=styles['Normal'], fontName=font_name, fontSize=18, alignment=TA_CENTER, spaceAfter=15*mm)
    style_info = ParagraphStyle('Info', parent=styles['Normal'], fontName=font_name, fontSize=12, spaceAfter=10*mm)
    
    # 題目文字樣式 (使用 Justify 讓左右對齊更整齊)
    style_question = ParagraphStyle(
        'Question', 
        parent=styles['Normal'], 
        fontName=font_name, 
        fontSize=13, 
        leading=20, 
        alignment=TA_LEFT
    )
    
    # 供詞欄文字樣式
    style_word = ParagraphStyle(
        'Word', 
        parent=styles['Normal'], 
        fontName=font_name, 
        fontSize=13, 
        alignment=TA_CENTER
    )

    # 加入標頭
    elements.append(Paragraph(school_name, style_school))
    elements.append(Paragraph(title, style_title))
    elements.append(Paragraph("姓名：__________   班別：__________   日期：__________   成績：__________", style_info))
    
    # --- 第一部分：供詞填充 ---
    if 'FillInBlanks' in data_dict and not data_dict['FillInBlanks'].empty:
        df = data_dict['FillInBlanks']
        
        elements.append(Paragraph("一、供詞填充", ParagraphStyle('SecTitle', parent=styles['Normal'], fontName=font_name, fontSize=14, spaceAfter=5*mm)))
        
        if show_word_bank:
            # 收集詞語
            all_words = []
            for words_str in df['Words']:
                if pd.notna(words_str):
                    words = str(words_str).replace('，', ',').split(',')
                    all_words.extend([w.strip() for w in words if w.strip()])
            unique_words = list(set(all_words))
            
            if unique_words:
                # --- 終極供詞欄：網格佈局 (Grid Layout) ---
                # 設定每行放 5 個詞 (您可以依需求調整)
                cols_per_row = 5
                table_data = []
                current_row = []
                
                for word in unique_words:
                    current_row.append(Paragraph(word, style_word))
                    if len(current_row) == cols_per_row:
                        table_data.append(current_row)
                        current_row = []
                
                # 補齊最後一行 (如果不足 5 個，補空字串)
                if current_row:
                    while len(current_row) < cols_per_row:
                        current_row.append("")
                    table_data.append(current_row)
                
                # 計算欄寬 (總寬度 180mm / 5)
                col_width = 180*mm / cols_per_row
                
                # 建立表格
                word_table = Table(table_data, colWidths=[col_width]*cols_per_row)
                word_table.setStyle(TableStyle([
                    ('BOX', (0,0), (-1,-1), 1, colors.black), # 外框
                    ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
                    ('TOPPADDING', (0,0), (-1,-1), 8),
                    ('BOTTOMPADDING', (0,0), (-1,-1), 8),
                ]))
                elements.append(word_table)
                elements.append(Spacer(1, 10*mm))
        
        # --- 終極題目列表：表格佈局 (Table Layout) ---
        for index, row in df.iterrows():
            raw_content = str(row['Content'])
            formatted_content = process_text_format(raw_content)
            
            # 建立兩欄表格：[題號, 題目內容]
            # 題號欄寬 10mm，內容欄寬 170mm
            q_data = [[
                Paragraph(f"{index + 1}.", style_question),
                Paragraph(formatted_content, style_question)
            ]]
            
            q_table = Table(q_data, colWidths=[10*mm, 170*mm])
            q_table.setStyle(TableStyle([
                ('VALIGN', (0,0), (-1,-1), 'TOP'), # 內容靠上對齊
                ('LEFTPADDING', (0,0), (-1,-1), 0),
                ('RIGHTPADDING', (0,0), (-1,-1), 0),
                ('BOTTOMPADDING', (0,0), (-1,-1), 5), # 題與題之間的間距
            ]))
            
            elements.append(q_table)

    doc.build(elements)
    buffer.seek(0)
    return buffer

# --- 4. 網頁介面 ---
st.set_page_config(page_title="HK Worksheet Generator")
st.title("🇭🇰 香港小學中文工作紙生成系統 (v3.0 終極版)")

if not os.path.exists("Kai.ttf"):
    st.error("⚠️ 錯誤：找不到字型檔 (Kai.ttf)！")

st.sidebar.header("1. 試卷設定")
school_input = st.sidebar.text_input("學校名稱", "聖馬可小學")
title_input = st.sidebar.text_input("試卷標題", "中文科單元評估")
level_input = st.sidebar.selectbox("選擇年級", ["P1", "P2", "P3", "P4", "P5", "P6"])
show_word_bank = st.sidebar.checkbox("顯示供詞欄 (學生版)", value=True)

st.sidebar.header("2. 上傳題庫")
uploaded_file = st.sidebar.file_uploader("請上傳 Excel 檔案 (.xlsx)", type=['xlsx'])

if uploaded_file is not None:
    try:
        xls = pd.ExcelFile(uploaded_file)
        data_dict = {}
        
        if 'FillInBlanks' in xls.sheet_names:
            df = pd.read_excel(xls, 'FillInBlanks')
            
            df['Level_Upper'] = df['Level'].astype(str).str.upper()
            filtered_df = df[df['Level_Upper'] == level_input.upper()]
            filtered_df = filtered_df.reset_index(drop=True)
            
            data_dict['FillInBlanks'] = filtered_df
            
            if len(filtered_df) > 0:
                st.success(f"✅ 讀取成功！找到 {len(filtered_df)} 題 {level_input} 題目。")
                
                if st.button("📄 生成 PDF 試卷", type="primary"):
                    pdf_file = pdf_generator(school_input, title_input, data_dict, show_word_bank)
                    st.download_button("⬇️ 下載 PDF", pdf_file, f"{school_input}_{level_input}.pdf", "application/pdf")
            else:
                st.warning(f"⚠️ 警告：在 Excel 中找不到 {level_input} 的題目。")
        else:
            st.error("❌ 錯誤：Excel 中找不到 'FillInBlanks' 分頁。")
            
    except Exception as e:
        st.error(f"讀取 Excel 時發生錯誤：{e}")
