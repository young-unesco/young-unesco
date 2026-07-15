import streamlit as st
import pandas as pd
from pptx import Presentation
from pptx.util import Inches, Pt
import copy
import os
from io import BytesIO

st.set_page_config(page_title="AI in Education Task Team Portal", layout="centered")

# --- 1. Security System (Login Screen) ---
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


# --- 2. Helper Functions for PPT Layout ---
top_general_keys = ['session', 'score', 'id', 'title']

def replace_text_safely(shape, key, value):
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

def add_formatted_text_box(slide, text, left, top, width, height, font_size=11):
    tx_box = slide.shapes.add_textbox(left, top, width, height)
    tf = tx_box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = str(text)
    p.font.size = Pt(font_size)
    p.font.name = 'Arial'
    return tx_box


# --- 3. Main Streamlit Web UI ---
st.title("📊 Training Session PPT Automator")
st.write("Upload your CSV data below. The system will automatically map the data into a perfectly structured PowerPoint deck.")

# User uploads the CSV file via the website
data_file = st.file_uploader("Upload Data File (CSV)", type=['csv'])

if st.button("🚀 Generate PowerPoint"):
    if data_file:
        if not os.path.exists('template.pptx'):
            st.error("❌ System Error: 'template.pptx' not found in the repository.")
        else:
            try:
                # Read the CSV uploaded by the user (with smart encoding fallback)
                try:
                    df = pd.read_csv(data_file, encoding='utf-8')
                except UnicodeDecodeError:
                    try:
                        data_file.seek(0) # 파일 읽기 위치 초기화
                        df = pd.read_csv(data_file, encoding='cp949') # 한국어 윈도우 포맷 시도
                    except UnicodeDecodeError:
                        data_file.seek(0)
                        df = pd.read_csv(data_file, encoding='latin-1') # 유럽/기타 포맷 시도
        
                df = df.fillna('')
                
                prs = Presentation('template.pptx')
                source_slide = prs.slides[0]
                
                # --- Global Layout Configuration ---
                x_margin = Inches(0.15)
                left_align = Inches(0.5)
                text_width = Inches(9.0)

                # Icon Width Configuration
                presenters_width = Inches(1.1)
                description_width = Inches(1.5)
                review_width = Inches(1.4)

                for index, row in df.iterrows():
                    new_slide = prs.slides.add_slide(prs.slide_layouts[6])

                    # Remove default system layout placeholders
                    for shp in new_slide.shapes:
                        if shp.is_placeholder:
                            sp = shp.element
                            sp.getparent().remove(sp)

                    # Replicate the master layout design
                    for shape in source_slide.shapes:
                        new_el = copy.deepcopy(shape.element)
                        new_slide.shapes.element.append(new_el)

                    # Map the top static information placeholders
                    for shape in new_slide.shapes:
                        if shape.has_text_frame:
                            for key in top_general_keys:
                                if key in df.columns:
                                    val = str(row[key]).strip()
                                    if (key == 'id' or key == 'score') and val.endswith('.0'):
                                        val = val[:-2]
                                    replace_text_safely(shape, key, val)

                    # ==============================================================
                    # DYNAMIC VERTICAL LAYOUT ENGINE
                    # ==============================================================
                    current_top = Inches(1.8) 

                    # --- PART 1: Presenters Session ---
                    presenter_list = []
                    for i in range(1, 6):
                        first = str(row.get(f'p{i}_first', '')).strip()
                        last = str(row.get(f'p{i}_last', '')).strip()
                        org = str(row.get(f'p{i}_org', '')).strip()
                        country = str(row.get(f'p{i}_country', '')).strip() if i == 1 else ""

                        if first or last:
                            name = f"{first} {last}".strip()
                            details = [d for d in [org, country] if d]
                            p_str = f"{name} ({', '.join(details)})" if details else name
                            presenter_list.append(p_str)
                            
                    final_presenters = ", ".join(presenter_list)

                    if os.path.exists('icon_presenters.png'):
                        pic1 = new_slide.shapes.add_picture('icon_presenters.png', left_align, current_top, width=presenters_width)
                        current_top += pic1.height + x_margin
                    else:
                        current_top += x_margin

                    est_height_p = Inches(0.4)
                    add_formatted_text_box(new_slide, final_presenters, left_align, current_top, text_width, est_height_p, font_size=10)
                    current_top += est_height_p + (4 * x_margin)


                    # --- PART 2: Project Description Session ---
                    if os.path.exists('icon_description.png'):
                        pic2 = new_slide.shapes.add_picture('icon_description.png', left_align, current_top, width=description_width)
                        current_top += pic2.height + x_margin
                    else:
                        current_top += x_margin

                    est_height_d = Inches(2.2)
                    add_formatted_text_box(new_slide, row.get('description', ''), left_align, current_top, text_width, est_height_d, font_size=11)
                    current_top += est_height_d + (4 * x_margin)


                    # --- PART 3: Review Evaluation Session ---
                    if os.path.exists('icon_review.png'):
                        pic3 = new_slide.shapes.add_picture('icon_review.png', left_align, current_top, width=review_width)
                        current_top += pic3.height + x_margin
                    else:
                        current_top += x_margin

                    est_height_r = Inches(1.5)
                    add_formatted_text_box(new_slide, row.get('comments', ''), left_align, current_top, text_width, est_height_r, font_size=11)

                # Remove the master template slide
                rId = prs.slides._sldIdLst[0].rId
                prs.part.drop_rel(rId)
                del prs.slides._sldIdLst[0]

                # Save to browser memory and create download button
                ppt_output = BytesIO()
                prs.save(ppt_output)
                
                st.success("✨ Slides generated successfully!")
                st.download_button(label="📥 Download Result PPT", data=ppt_output.getvalue(), file_name="Final_Session_Deck.pptx")
                
            except Exception as e:
                st.error(f"Error during processing: {e}")
    else:
        st.warning("Please upload a CSV file to begin.")
