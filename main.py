import streamlit as st
import pandas as pd
from pptx import Presentation
from pptx.util import Inches, Pt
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
    """상단 고정 텍스트 치환 (템플릿 서식 유지)"""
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
    """(핵심!) 텍스트 길이에 따라 상자 높이를 자동 계산하는 함수"""
    if not text: return Inches(0.1)
    
    width_inches = width_emu / 914400 # EMU 단위를 인치로 변환
    avg_char_width_pt = font_size_pt * 0.5 # 평균 글자 너비 추정
    width_pt = width_inches * 72 # 인치를 포인트로 변환
    
    chars_per_line = max(1, width_pt / avg_char_width_pt)
    
    total_lines = 0
    for paragraph in str(text).split('\n'):
        if len(paragraph) == 0:
            total_lines += 1
        else:
            total_lines += math.ceil(len(paragraph) / chars_per_line)
            
    # 줄 수 * 폰트크기 * 1.3(줄간격)을 포인트로 계산 후 인치로 변환
    height_inches = (total_lines * font_size_pt * 1.3) / 72
    return Inches(height_inches) + Inches(0.1) # 여유 공간 0.1인치 추가

def add_formatted_text_box(slide, text, left, top, width, height, font_name='Arial', font_size=11):
    """강제 폰트 적용이 포함된 텍스트 상자 생성"""
    tx_box = slide.shapes.add_textbox(left, top, width, height)
    tf = tx_box.text_frame
    tf.word_wrap = True
    
    p = tf.paragraphs[0]
    p.text = str(text)
    
    # 테마를 무시하고 모든 글자에 폰트 강제 적용
    for run in p.runs:
        run.font.name = font_name
        run.font.size = Pt(font_size)
    return tx_box


# --- 3. Main Streamlit Web UI ---
st.title("📊 Training Session PPT Automator")
st.write("Upload your CSV data below. Layouts, fonts, and spacing are now fully dynamic!")

data_file = st.file_uploader("Upload Data File (CSV)", type=['csv'])

if st.button("🚀 Generate PowerPoint"):
    if data_file:
        if not os.path.exists('template.pptx'):
            st.error("❌ System Error: 'template.pptx' not found.")
        else:
            try:
                # UTF-8 및 CP949 자동 대응 인코딩
                try:
                    df = pd.read_csv(data_file, encoding='utf-8')
                except UnicodeDecodeError:
                    data_file.seek(0)
                    df = pd.read_csv(data_file, encoding='cp949')
                df = df.fillna('')
                
                prs = Presentation('template.pptx')
                source_slide = prs.slides[0]
                slide_width = prs.slide_width # 슬라이드 전체 가로 길이 자동 측정
                
                # ==========================================
                # 🎨 디자인 및 레이아웃 설정 공간
                # ==========================================
                x_margin = Inches(0.15)       # 기본 여백 (x)
                left_align = Inches(0.5)      # 왼쪽 여백 지정
                
                # (업그레이드 1) 텍스트 가로 길이 자동 계산 (슬라이드 너비 - (왼쪽여백*2)) -> 완벽한 대칭!
                text_width = slide_width - (left_align * 2)

                # 아이콘 가로 크기
                presenters_icon_w = Inches(1.1)
                description_icon_w = Inches(1.5)
                review_icon_w = Inches(1.4)

                # (업그레이드 2) 폰트 및 크기 개별 설정
                font_presenters = "Arial"      # 발표자 폰트
                size_presenters = 10
                font_description = "Calibri"   # 설명 폰트
                size_description = 11
                font_review = "Arial"          # 리뷰 폰트
                size_review = 11
                # ==========================================

                for index, row in df.iterrows():
                    new_slide = prs.slides.add_slide(prs.slide_layouts[6])

                    # 기존 유령 상자 제거
                    for shp in new_slide.shapes:
                        if shp.is_placeholder:
                            sp = shp.element
                            sp.getparent().remove(sp)

                    # 디자인 복제 및 상단 텍스트 치환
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
                    # 🚀 다이내믹 레이아웃 조립 시작
                    # ==============================================================
                    current_top = Inches(1.8) # 상단 고정 요소 아래부터 시작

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

                    # 아이콘 삽입
                    if os.path.exists('icon_presenters.png'):
                        pic1 = new_slide.shapes.add_picture('icon_presenters.png', left_align, current_top, width=presenters_icon_w)
                        current_top += pic1.height + x_margin
                    else: current_top += x_margin

                    # 텍스트 삽입 (높이 자동 계산)
                    est_height_p = estimate_text_height(final_presenters, size_presenters, text_width)
                    add_formatted_text_box(new_slide, final_presenters, left_align, current_top, text_width, est_height_p, font_presenters, size_presenters)
                    
                    # 텍스트 높이만큼 내려간 후 + 4x 여백 추가
                    current_top += est_height_p + (4 * x_margin)


                    # --- [2] Project Description Session ---
                    if os.path.exists('icon_description.png'):
                        pic2 = new_slide.shapes.add_picture('icon_description.png', left_align, current_top, width=description_icon_w)
                        current_top += pic2.height + x_margin
                    else: current_top += x_margin

                    desc_text = row.get('description', '')
                    est_height_d = estimate_text_height(desc_text, size_description, text_width)
                    add_formatted_text_box(new_slide, desc_text, left_align, current_top, text_width, est_height_d, font_description, size_description)
                    
                    current_top += est_height_d + (4 * x_margin)


                    # --- [3] Review Evaluation Session ---
                    if os.path.exists('icon_review.png'):
                        pic3 = new_slide.shapes.add_picture('icon_review.png', left_align, current_top, width=review_icon_w)
                        current_top += pic3.height + x_margin
                    else: current_top += x_margin

                    review_text = row.get('comments', '')
                    est_height_r = estimate_text_height(review_text, size_review, text_width)
                    add_formatted_text_box(new_slide, review_text, left_align, current_top, text_width, est_height_r, font_review, size_review)

                # 원본 삭제 및 저장
                rId = prs.slides._sldIdLst[0].rId
                prs.part.drop_rel(rId)
                del prs.slides._sldIdLst[0]

                ppt_output = BytesIO()
                prs.save(ppt_output)
                
                st.success("✨ Slides generated successfully with perfect margins and fonts!")
                st.download_button(label="📥 Download Result PPT", data=ppt_output.getvalue(), file_name="Final_Session_Deck.pptx")
                
            except Exception as e:
                st.error(f"Error during processing: {e}")
    else:
        st.warning("Please upload a CSV file to begin.")
