import streamlit as st
import pandas as pd
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.units import mm
import io
import os

# --- 1. 字體設定 ---
def register_chinese_font():
    font_path = "Kai.ttf"
    try:
        pdfmetrics.registerFont(TTFont('Kai', font_path))
        return True
    except:
        return False

# --- 2. PDF 生成核心 ---
def pdf_generator(school_name, title, data_dict):
    buffer = io.BytesIO()
    c = canvas.Canvas(buffer, pagesize=A4)
    width, height = A4
    font_name = 'Kai' if register_chinese_font() else 'Helvetica'
    
    # 標頭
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
        
        # 簡單示範：只取 Excel 裡的第一組題目來生成
        # (未來可以改成隨機抽取或全部列出)
        row = data_dict['FillInBlanks'].iloc[0] 
        words = str(row['Words']).replace(',', '   ') # 把逗號換成空格
        
        y_pos -= 10*mm
        c.rect(20*mm, y_pos - 8*mm, 170*mm, 12*mm)
        c.drawCentredString(width / 2, y_pos - 5*mm, words)
        
        y_pos -= 20*mm
        c.setFont(font_name, 13)
        line_height = 10*mm
        
        # 處理題目內容 (簡單分行)
        content_text = str(row['Content'])
        # 這裡做一個簡單的切割，實際應用可能需要更強的文字換行邏輯
        lines = content_text.split('。') 
        
        for line in lines:
            if line.strip():
                c.drawString(20*mm, y_pos, line + '。')
                y_pos -= line_height

    c.save()
    buffer.seek(0)
    return buffer

# --- 3. 網頁介面 (UI) ---
st.set_page_config(page_title="HK Worksheet Generator")
st.title("🇭🇰 香港小學中文工作紙生成系統 (Excel 版)")

# 檢查字體
if not os.path.exists("Kai.ttf"):
    st.error("⚠️ 錯誤：找不到字型檔 (Kai.ttf)！")

# 側邊欄：設定
st.sidebar.header("1. 試卷設定")
school_input = st.sidebar.text_input("學校名稱", "聖馬可小學")
title_input = st.sidebar.text_input("試卷標題", "中文科單元評估")
level_input = st.sidebar.selectbox("選擇年級", ["P1", "P2", "P3", "P4", "P5", "P6"])

# 側邊欄：上傳 Excel
st.sidebar.header("2. 上傳題庫")
uploaded_file = st.sidebar.file_uploader("請上傳 Excel 檔案 (.xlsx)", type=['xlsx'])

if uploaded_file is not None:
    try:
        # 讀取 Excel 的所有分頁
        xls = pd.ExcelFile(uploaded_file)
        
        # 準備資料字典
        data_dict = {}
        
        # 嘗試讀取 FillInBlanks 分頁
        if 'FillInBlanks' in xls.sheet_names:
            df = pd.read_excel(xls, 'FillInBlanks')
            # 篩選年級
            filtered_df = df[df['Level'] == level_input]
            data_dict['FillInBlanks'] = filtered_df
            
            st.success(f"✅ 成功讀取 Excel！在 'FillInBlanks' 找到 {len(filtered_df)} 題 {level_input} 的題目。")
            
            # 預覽資料
            with st.expander("預覽題目資料"):
                st.dataframe(filtered_df)
                
            # 生成按鈕
            if st.button("📄 生成 PDF 試卷", type="primary"):
                if len(filtered_df) > 0:
                    pdf_file = pdf_generator(school_input, title_input, data_dict)
                    st.download_button("⬇️ 下載 PDF", pdf_file, f"{school_input}_{level_input}.pdf", "application/pdf")
                else:
                    st.warning(f"⚠️ 警告：在 Excel 中找不到 {level_input} 的題目，無法生成。")
        else:
            st.error("❌ 錯誤：Excel 中找不到 'FillInBlanks' 分頁。請檢查分頁名稱。")
            
    except Exception as e:
        st.error(f"讀取 Excel 時發生錯誤：{e}")
else:
    st.info("👈 請在左側上傳您的題庫 Excel 檔案以開始使用。")
