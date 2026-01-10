import streamlit as st
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.units import mm
import io
import os

def register_chinese_font():
    font_path = "Kai.ttf"
    try:
        pdfmetrics.registerFont(TTFont('Kai', font_path))
        return True
    except:
        return False

# 修正：函數名稱改為 pdf_generator (中間用底線連接，不能有空格)
def pdf_generator(school_name, title, questions):
    buffer = io.BytesIO()
    c = canvas.Canvas(buffer, pagesize=A4)
    width, height = A4
    font_name = 'Kai' if register_chinese_font() else 'Helvetica'
    
    c.setFont(font_name, 20)
    c.drawCentredString(width / 2, height - 20*mm, school_name)
    c.setFont(font_name, 16)
    c.drawCentredString(width / 2, height - 30*mm, title)
    
    c.setFont(font_name, 12)
    y_pos = height - 45*mm
    c.drawString(20*mm, y_pos, "姓名：__________   班別：__________   日期：__________   成績：__________")
    
    y_pos -= 15*mm
    c.setFont(font_name, 14)
    c.drawString(20*mm, y_pos, "一、供詞填充 (20%)")
    
    y_pos -= 10*mm
    c.rect(20*mm, y_pos - 8*mm, 170*mm, 12*mm)
    words = "   ".join(questions['words'])
    c.drawCentredString(width / 2, y_pos - 5*mm, words)
    
    y_pos -= 20*mm
    c.setFont(font_name, 13)
    line_height = 10*mm
    for line in questions['content']:
        c.drawString(20*mm, y_pos, line)
        y_pos -= line_height
        
    c.save()
    buffer.seek(0)
    return buffer

st.set_page_config(page_title="HK Worksheet Generator")
st.title("🇭🇰 香港小學中文工作紙生成系統")

if not os.path.exists("Kai.ttf"):
    st.error("⚠️ 錯誤：找不到字型檔 (Kai.ttf)！")

st.sidebar.header("試卷設定")
school_input = st.sidebar.text_input("學校名稱", "聖馬可小學")
title_input = st.sidebar.text_input("試卷標題", "中文科單元評估")
level = st.selectbox("選擇年級", ["P3", "P5", "P6"])

mock_db = {
    "P3": {"words": ["興高采烈", "目不轉睛"], "content": ["今天是學校旅行的日子，同學們都 (          ) 地登上旅遊巴。", "到達目的地後，我們看見花園裡開滿了鮮花。"]},
    "P5": {"words": ["猶豫不決", "斬釘截鐵"], "content": ["面對這個艱難的抉擇，他顯得 (          ) 。", "經過深思熟慮後，他終於做出了決定。"]},
    "P6": {"words": ["栩栩如生", "別出心裁"], "content": ["這幅畫作畫得 (          ) ，彷彿真的一樣。", "作者的構思非常獨特。"]}
}

if st.button("📄 生成 PDF 試卷", type="primary"):
    # 修正：呼叫正確的函數名稱 pdf_generator
    pdf_file = pdf_generator(school_input, title_input, mock_db.get(level))
    st.success("生成成功！")
    st.download_button("⬇️ 下載 PDF", pdf_file, f"{school_input}_{level}.pdf", "application/pdf")
