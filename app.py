import streamlit as st
import pandas as pd
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_LEFT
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
    
    # A. 處理【】專名號
    processed_text = re.sub(r'【】(.*?)【】', r'<u>\1</u>', text)
    
    # B. 終極清洗：移除所有換行符號 (\n, \r) 和前後空白
    # 這是解決第 6 題斷行的關鍵
    processed_text = processed_text.replace('\n', '').replace('\r', '').strip()
    
    return processed_text

# --- 3. PDF 生成核心 ---
def pdf_generator(school_name, title, data_dict, show_word_bank):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, 
                            rightMargin=20*mm, leftMargin=20*mm, 
                            topMargin=20*mm, bottomMargin=20*mm)
    
    elements = []
    font_name = 'Kai' if register_chinese_font() else 'Helvetica'
    styles = getSampleStyleSheet()
    
    # 定義樣式
    style_school = ParagraphStyle('School', parent=styles['Normal'], fontName=font_name, fontSize=20, alignment=TA_CENTER, spaceAfter=10*mm)
    style_title = ParagraphStyle('Title', parent=styles['Normal'], fontName=font_name, fontSize=16, alignment=TA_CENTER, spaceAfter=15*mm)
    style_info = ParagraphStyle('Info', parent=styles['Normal'], fontName=font_name, fontSize=12, spaceAfter=10*mm)
    style_question = ParagraphStyle('Question', parent=styles['Normal'], fontName=font_name, fontSize=13, leading=20, spaceAfter=5*mm)
    
    # 供詞欄樣式 (字體加大到 13)
    style_wordbank_text = ParagraphStyle(
        'WordBankText', 
        parent=styles['Normal'], 
        fontName=font_name, 
        fontSize=13,  # <--- 修正：字體加大，與題目一致
        alignment=TA_CENTER,
        leading=18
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
            all_words = []
            for words_str in df['Words']:
                if pd.notna(words_str):
                    words = str(words_str).replace('，', ',').split(',')
                    all_words.extend([w.strip() for w in words if w.strip()])
            
            unique_words = list(set(all_words))
            
            # --- 智慧分行邏輯 (Smart Distribution) ---
            # 假設一行大約能放 8-9 個詞 (視詞語長度而定，這裡保守估計)
            # 如果詞語總數超過 9 個，我們強制分成兩行，讓視覺更平衡
            total_words = len(unique_words)
            words_display = ""
            
            if total_words > 9:
                mid_point = math.ceil(total_words / 2)
                part1 = unique_words[:mid_point]
                part2 = unique_words[mid_point:]
                # 用 <br/> 強制換行
                words_display = "    ".join(part1) + "<br/>" + "    ".join(part2)
            else:
                words_display = "    ".join(unique_words)
            
            if words_display:
                word_content = Paragraph(words_display, style_wordbank_text)
                word_bank_table = Table([[word_content]], colWidths=[160*mm])
                word_bank_table.setStyle(TableStyle([
                    ('BOX', (0,0), (-1,-1), 1, 'BLACK'),
                    ('TOPPADDING', (0,0), (-1,-1), 10),
                    ('BOTTOMPADDING', (0,0), (-1,-1), 10),
                    ('LEFTPADDING', (0,0), (-1,-1), 10),
                    ('RIGHTPADDING', (0,0), (-1,-1), 10),
                    ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
                ]))
                elements.append(word_bank_table)
                elements.append(Spacer(1, 10*mm))
        
        # 列出題目
        for index, row in df.iterrows():
            raw_content = str(row['Content'])
            formatted_content = process_text_format(raw_content)
            
            question_text = f"{index + 1}. {formatted_content}"
            elements.append(Paragraph(question_text, style_question))

    doc.build(elements)
    buffer.seek(0)
    return buffer

# --- 4. 網頁介面 ---
st.set_page_config(page_title="HK Worksheet Generator")
st.title("🇭🇰 香港小學中文工作紙生成系統 (v2.2)")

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
