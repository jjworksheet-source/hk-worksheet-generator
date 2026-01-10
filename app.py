import streamlit as st
import pandas as pd
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.units import mm
from reportlab.platypus import Paragraph
from reportlab.lib.styles import ParagraphStyle
import io
import os
import re  # 引入正規表達式工具，用來處理【】

# --- 1. 字體設定 ---
def register_chinese_font():
    font_path = "Kai.ttf"
    try:
        # 註冊字體，並建立一個 'Kai' 的字族
        pdfmetrics.registerFont(TTFont('Kai', font_path))
        return True
    except:
        return False

# --- 2. 文字處理小幫手 ---
def process_text_format(text):
    """
    將 Excel 裡的特殊標記轉換為 PDF 引擎看得懂的格式
    1. 將 【】內容【】 轉換為 <u>內容</u> (底線/專名號)
    2. 將換行符號轉換為 <br/>
    """
    if pd.isna(text):
        return ""
    text = str(text)
    
    # 使用正規表達式替換專名號
    # 尋找一對【】，並將中間的內容加上 <u> 標籤
    text = re.sub(r'【】(.*?)【】', r'<u>\1</u>', text)
    
    return text

# --- 3. PDF 生成核心 ---
def pdf_generator(school_name, title, data_dict):
    buffer = io.BytesIO()
    c = canvas.Canvas(buffer, pagesize=A4)
    width, height = A4
    
    # 確保字體已註冊
    font_name = 'Kai' if register_chinese_font() else 'Helvetica'
    
    # 定義段落樣式 (這是新功能的核心)
    # 這裡設定了字體、大小、以及行距 (leading)
    style_normal = ParagraphStyle(
        name='Normal',
        fontName=font_name,
        fontSize=14,
        leading=24,  # 行距設大一點，適合小學生書寫
        wordWrap='CJK' # 支援中文自動換行
    )
    
    # --- 繪製標頭 (Header) ---
    c.setFont(font_name, 20)
    c.drawCentredString(width / 2, height - 20*mm, school_name)
    c.setFont(font_name, 16)
    c.drawCentredString(width / 2, height - 30*mm, title)
    
    c.setFont(font_name, 12)
    y_pos = height - 45*mm
    c.drawString(20*mm, y_pos, "姓名：__________   班別：__________   日期：__________   成績：__________")
    
    # --- 第一部分：供詞填充 ---
    if 'FillInBlanks' in data_dict and not data_dict['FillInBlanks'].empty:
        y_pos -= 15*mm
        c.setFont(font_name, 14)
        c.drawString(20*mm, y_pos, "一、供詞填充")
        
        # 取得 Excel 資料
        row = data_dict['FillInBlanks'].iloc[0] 
        words = str(row['Words']).replace(',', '   ')
        
        # 繪製詞語框
        y_pos -= 10*mm
        c.rect(20*mm, y_pos - 8*mm, 170*mm, 12*mm)
        c.drawCentredString(width / 2, y_pos - 5*mm, words)
        
        # --- 題目內容 (使用 Paragraph 引擎) ---
        y_pos -= 15*mm # 往下移動一點
        
        # 1. 處理文字 (把【】變成底線)
        raw_content = str(row['Content'])
        formatted_content = process_text_format(raw_content)
        
        # 2. 建立段落物件
        p = Paragraph(formatted_content, style_normal)
        
        # 3. 計算段落需要的空間 (寬度固定 170mm)
        w, h = p.wrap(170*mm, height) # 高度給它無限大去算
        
        # 4. 畫在 PDF 上
        # 注意：Paragraph 是從左下角畫上去的，所以 Y 軸要減去高度
        p.drawOn(c, 20*mm, y_pos - h)
        
        # 更新 Y 軸位置 (為下一題做準備)
        y_pos -= (h + 10*mm)

    c.save()
    buffer.seek(0)
    return buffer

# --- 4. 網頁介面 (UI) ---
st.set_page_config(page_title="HK Worksheet Generator")
st.title("🇭🇰 香港小學中文工作紙生成系統 (專名號版)")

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
            filtered_df = df[df['Level'] == level_input]
            data_dict['FillInBlanks'] = filtered_df
            
            st.success(f"✅ 讀取成功！找到 {len(filtered_df)} 題 {level_input} 題目。")
            
            if st.button("📄 生成 PDF 試卷", type="primary"):
                if len(filtered_df) > 0:
                    pdf_file = pdf_generator(school_input, title_input, data_dict)
                    st.download_button("⬇️ 下載 PDF", pdf_file, f"{school_input}_{level_input}.pdf", "application/pdf")
                else:
                    st.warning("⚠️ 找不到該年級的題目。")
        else:
            st.error("❌ Excel 缺少 'FillInBlanks' 分頁。")
            
    except Exception as e:
        st.error(f"錯誤：{e}")
else:
    st.info("👈 請上傳 Excel 測試專名號功能。")
