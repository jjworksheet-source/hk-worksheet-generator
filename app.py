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
    # 將【】轉換為底線
    processed_text = re.sub(r'【】(.*?)【】', r'<u>\1</u>', text)
    return processed_text

# --- 3. PDF 生成核心 ---
def pdf_generator(school_name, title, data_dict):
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
    
    # 定義供詞欄內的文字樣式 (置中、字體大小)
    style_wordbank_text = ParagraphStyle(
        'WordBankText', 
        parent=styles['Normal'], 
        fontName=font_name, 
        fontSize=12, 
        alignment=TA_CENTER,
        leading=16 # 行距
    )

    # 加入標頭
    elements.append(Paragraph(school_name, style_school))
    elements.append(Paragraph(title, style_title))
    elements.append(Paragraph("姓名：__________   班別：__________   日期：__________   成績：__________", style_info))
    
    # --- 第一部分：供詞填充 ---
    if 'FillInBlanks' in data_dict and not data_dict['FillInBlanks'].empty:
        df = data_dict['FillInBlanks']
        
        elements.append(Paragraph("一、供詞填充", ParagraphStyle('SecTitle', parent=styles['Normal'], fontName=font_name, fontSize=14, spaceAfter=5*mm)))
        
        # 步驟 A: 收集所有詞語 (Word Bank)
        all_words = []
        for words_str in df['Words']:
            if pd.notna(words_str):
                words = str(words_str).replace('，', ',').split(',')
                all_words.extend([w.strip() for w in words if w.strip()])
        
        unique_words = list(set(all_words))
        words_display = "   ".join(unique_words)
        
        # --- 修復 1: 供詞欄自動換行 ---
        if words_display:
            # 將文字包裝成 Paragraph，這樣它就會自動換行
            word_content = Paragraph(words_display, style_wordbank_text)
            
            # 建立表格，放入 Paragraph
            word_bank_table = Table([[word_content]], colWidths=[160*mm])
            word_bank_table.setStyle(TableStyle([
                ('BOX', (0,0), (-1,-1), 1, 'BLACK'),
                ('TOPPADDING', (0,0), (-1,-1), 8),
                ('BOTTOMPADDING', (0,0), (-1,-1), 8),
                ('LEFTPADDING', (0,0), (-1,-1), 8),
                ('RIGHTPADDING', (0,0), (-1,-1), 8),
                ('VALIGN', (0,0), (-1,-1), 'MIDDLE'), # 垂直置中
            ]))
            elements.append(word_bank_table)
            elements.append(Spacer(1, 10*mm))
        
        # 步驟 B: 列出所有題目
        for index, row in df.iterrows():
            # --- 修復 2: 資料清洗 (strip) ---
            # .strip() 會刪除字串前後所有的 空白、換行(\n)、Tab
            raw_content = str(row['Content']).strip()
            
            formatted_content = process_text_format(raw_content)
            
            question_text = f"{index + 1}. {formatted_content}"
            elements.append(Paragraph(question_text, style_question))

    doc.build(elements)
    buffer.seek(0)
    return buffer

# --- 4. 網頁介面 ---
st.set_page_config(page_title="HK Worksheet Generator")
st.title("🇭🇰 香港小學中文工作紙生成系統 (排版修復版)")

if not os.path.exists("Kai.ttf"):
    st.error("⚠️ 錯誤：找不到字型檔 (Kai.ttf)！")

st.sidebar.header("1. 試卷設定")
school_input = st.sidebar.text_input("學校名稱", "聖馬可小學")
title_input = st.sidebar.text_input("試卷標題", "中文科單元評估")
level_input = st.sidebar.selectbox("選擇年級", ["P1", "P2", "P3", "P4", "P5", "P6"])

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
                with st.expander("預覽題目資料"):
                    st.dataframe(filtered_df[['Level', 'Words', 'Content']])
                
                if st.button("📄 生成 PDF 試卷", type="primary"):
                    pdf_file = pdf_generator(school_input, title_input, data_dict)
                    st.download_button("⬇️ 下載 PDF", pdf_file, f"{school_input}_{level_input}.pdf", "application/pdf")
            else:
                st.warning(f"⚠️ 警告：在 Excel 中找不到 {level_input} 的題目。")
        else:
            st.error("❌ 錯誤：Excel 中找不到 'FillInBlanks' 分頁。")
            
    except Exception as e:
        st.error(f"讀取 Excel 時發生錯誤：{e}")
