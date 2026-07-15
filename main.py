import streamlit as st
import pandas as pd
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import MSO_AUTO_SIZE  # 텍스트 상자 자동 크기 조절을 위한 모듈 추가
import copy
import os
import math
from io import BytesIO

st.set_page_config(page_title="AI in Education Task Team Portal", layout="centered")

# --- 1. Security System ---
def check_password():
    if "password_correct" not in st.session_state:
        st.text_input("Please enter the team password:", type="password", key="password_input", on_change=verify_password)
        return False
    return st.session_state["password_correct"]

def verify_password():
    if st.session_state["password_input"] == "unesco2026": 
        st.session_state["password_correct"] = True
        st.session_state["password_input"] = "" 
    else:
        st.error("😕 Wrong password. Please try again.")

if not check_password():
    st.stop()

# --- 2. PPT Helper Functions ---
top_general_keys = ['session', 'score', 'id', 'title']

def replace_text_safely(shape, key, value):
    """Safely replaces text placeholders in the top section while maintaining formatting."""
    if not shape.has_text_frame: return
    placeholder = f"{{{{{key}}}}}"
    if placeholder in shape.text_frame.text:
        for para in shape.text_frame.paragraphs:
            if placeholder in para.text:
                new_text = para.text.replace(placeholder, str(value))
                if para.runs:
                    para.runs[0].text = new_text
                    for i in range(1, len(para.runs)):
                        para.runs[i].text = ""

def estimate_text_height(text, font_size_pt, width_emu):
    """(업그레이드) 더 넉넉하고 안전하게 텍스트 상자 높이를 예측합니다."""
    if not text: return Inches(0.01)
    
    width_inches = width_emu / 914400 
    width_pt = width_inches * 72 
    # 글자 너비 추정치를 높여서 줄바꿈이 더 자주 일어난다고 보수적으로 계산
    avg_char_width_pt = font_size_pt * 0.45 
    chars_per_line = max(1, int(width_pt / avg_char_width_pt))
    
    total_lines = 0
    for paragraph in str(text).split('\n'):
        paragraph = paragraph.strip()
        if len(paragraph) == 0:
            total_lines += 1
        else:
            total_lines += math.ceil(len(paragraph) / chars_per_line)
            
    # 줄간격 1.35배 적용 + 기본 여유 버퍼 0.3인치 강제 추가
    height_inches = (total_lines * font_size_pt * 1.35) / 72
    return Inches(height_inches) + Inches(0.3)

def add_formatted_text_box(slide, text, left, top, width, height, font_name='Inter', font_size=8.5):
    """Creates a text box with Auto-Fit and specific formatting."""
    tx_box = slide.shapes.add_textbox(left, top, width, height)
    tf = tx_box.text_frame
    tf.word_wrap = True
    
    # [핵심] 파워포인트 자체 '도형을 텍스트 크기에 맞춤' 기능 활성화
    tf.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT
    
    tf.margin_top = Inches(0)
    tf.margin_bottom = Inches(0)
    tf.margin_left = Inches(0)
    tf.margin_right = Inches(0)
    
    p = tf.paragraphs[0]
    p.text = str(text)
    
    for run in p.runs:
        run.font.name = font_name
        run.font.size = Pt(font_size)
    return tx_box


# --- 3. Main Streamlit Web UI ---
st.title("📊 Training Session PPT Automator")
st.write("Upload your CSV data below. Backgrounds, Inter font, and spacing are fully automated!")

data_file = st.file_uploader("Upload Data File (CSV)", type=['csv'])

if st.button("🚀 Generate PowerPoint"):
    if data_file:
        if not os.path.exists('template.pptx'):
            st.error("❌ System Error: 'template.pptx' not found.")
        else:
            try:
                try:
                    df = pd.read_csv(data_file, encoding='utf-8-sig')
                except Exception:
                    try:
                        data_file.seek(0)
                        df = pd.read_csv(data_file, encoding='cp949', encoding_errors='replace')
                    except Exception:
                        data_file.seek(0)
                        df = pd.read_csv(data_file, encoding='latin-1', encoding_errors='replace')
                df = df.fillna('')
                
                prs = Presentation('template.pptx')
                source_slide = prs.slides[0]
                slide_width = prs.slide_width 
                slide_height = prs.slide_height
                
                # ==========================================
                # 🎨 Design & Layout Configuration
                # ==========================================
                x_margin = Inches(0.05)       # 아이콘과 바로 밑 텍스트 사이 여백
                
                # [수정됨] 아이콘 위에 들어갈 1인치(1.0) 넉넉한 여백
                icon_top_margin = Inches(1.0) 
                
                left_align = Inches(0.5)      
                text_width = slide_width - (left_align * 2)

                presenters_icon_w = Inches(1.1)
                description_icon_w = Inches(1.5)
                review_icon_w = Inches(1.4)

                font_presenters = "Inter"      
                size_presenters = 8.5
                font_description = "Inter"   
                size_description = 8.5
                font_review = "Inter"          
                size_review = 8.5
                # ==========================================

                for index, row in df.iterrows():
                    new_slide = prs.slides.add_slide(prs.slide_layouts[6])

                    for shp in new_slide.shapes:
                        if shp.is_placeholder:
                            sp = shp.element
                            sp.getparent().remove(sp)

                    try:
                        if os.path.exists('background.png'):
                            new_slide.shapes.add_picture('background.png', 0, 0, width=slide_width, height=slide_height)
                        elif os.path.exists('background.jpg'):
                            new_slide.shapes.add_picture('background.jpg', 0, 0, width=slide_width, height=slide_height)
                    except Exception:
                        pass 

                    for shape in source_slide.shapes:
                        new_slide.shapes.element.append(copy.deepcopy(shape.element))

                    for shape in new_slide.shapes:
                        if shape.has_text_frame:
                            for key in top_general_keys:
                                if key in df.columns:
                                    val = str(row[key]).strip()
                                    if (key == 'id' or key == 'score') and val.endswith('.0'):
                                        val = val[:-2]
                                    replace_text_safely(shape, key, val)

                    # ==============================================================
                    # 🚀 Dynamic Layout Generation Flow
                    # ==============================================================
                    current_top = Inches(1.6) 

                    # --- [1] Presenters Session ---
                    presenter_list = []
                    for i in range(1, 6):
                        first, last = str(row.get(f'p{i}_first', '')).strip(), str(row.get(f'p{i}_last', '')).strip()
                        org = str(row.get(f'p{i}_org', '')).strip()
                        country = str(row.get(f'p{i}_country', '')).strip() if i == 1 else ""
                        if first or last:
                            details = [d for d in [org, country] if d]
                            p_str = f"{first} {last} ({', '.join(details)})" if details else f"{first} {last}"
                            presenter_list.append(p_str.strip())
                            
                    final_presenters = ", ".join(presenter_list)

                    if os.path.exists('icon_presenters.png'):
                        pic1 = new_slide.shapes.add_picture('icon_presenters.png', left_align, current_top, width=presenters_icon_w)
                        current_top += pic1.height + x_margin
                    else: 
                        current_top += x_margin

                    est_height_p = estimate_text_height(final_presenters, size_presenters, text_width)
                    add_formatted_text_box(new_slide, final_presenters, left_align, current_top, text_width, est_height_p, font_presenters, size_presenters)
                    
                    # 발표자 텍스트 끝난 후 1인치(icon_top_margin) 띄우기
                    current_top += est_height_p + icon_top_margin


                    # --- [2] Project Description Session ---
                    if os.path.exists('icon_description.png'):
                        pic2 = new_slide.shapes.add_picture('icon_description.png', left_align, current_top, width=description_icon_w)
                        current_top += pic2.height + x_margin
                    else: 
                        current_top += x_margin

                    desc_text = row.get('description', '')
                    est_height_d = estimate_text_height(desc_text, size_description, text_width)
                    add_formatted_text_box(new_slide, desc_text, left_align, current_top, text_width, est_height_d, font_description, size_description)
                    
                    # 프로젝트 설명 끝난 후 1인치(icon_top_margin) 띄우기
                    current_top += est_height_d + icon_top_margin


                    # --- [3] Review Evaluation Session ---
                    if os.path.exists('icon_review.png'):
                        pic3 = new_slide.shapes.add_picture('icon_review.png', left_align, current_top, width=review_icon_w)
                        current_top += pic3.height + x_margin
                    else: 
                        current_top += x_margin

                    review_text = row.get('comments', '')
                    est_height_r = estimate_text_height(review_text, size_review, text_width)
                    add_formatted_text_box(new_slide, review_text, left_align, current_top, text_width, est_height_r, font_review, size_review)

                rId = prs.slides._sldIdLst[0].rId
                prs.part.drop_rel(rId)
                del prs.slides._sldIdLst[0]

                ppt_output = BytesIO()
                prs.save(ppt_output)
                
                st.success("✨ Slides generated! Texts auto-fit, 1-inch gaps added, and custom background applied.")
                st.download_button(label="📥 Download Result PPT", data=ppt_output.getvalue(), file_name="Final_Session_Deck.pptx")
                
            except Exception as e:
                st.error(f"Error during processing: {e}")
    else:
        st.warning("Please upload a CSV file to begin.")
