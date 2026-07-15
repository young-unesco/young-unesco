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
    """Dynamically estimates the required height for a text box based on character count."""
    if not text: return Inches(0.1)
    
    width_inches = width_emu / 914400 
    avg_char_width_pt = font_size_pt * 0.5 
    width_pt = width_inches * 72 
    
    chars_per_line = max(1, width_pt / avg_char_width_pt)
    
    total_lines = 0
    for paragraph in str(text).split('\n'):
        if len(paragraph) == 0:
            total_lines += 1
        else:
            total_lines += math.ceil(len(paragraph) / chars_per_line)
            
    height_inches = (total_lines * font_size_pt * 1.3) / 72
    return Inches(height_inches) + Inches(0.1) 

def add_formatted_text_box(slide, text, left, top, width, height, font_name='Arial', font_size=11):
    """Creates a text box and forces global font family and size properties."""
    tx_box = slide.shapes.add_textbox(left, top, width, height)
    tf = tx_box.text_frame
    tf.word_wrap = True
    
    p = tf.paragraphs[0]
    p.text = str(text)
    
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
                # Highly robust CSV encoding reader with safety fallbacks
                try:
                    df = pd.read_csv(data_file, encoding='utf-8-sig')
                except Exception:
                    try:
                        data_file.seek(0)
                        # Read with CP949 and replace un-decodable bytes to prevent crash
                        df = pd.read_csv(data_file, encoding='cp949', errors='replace')
                    except Exception:
                        data_file.seek(0)
                        # Read with Latin-1 and replace un-decodable bytes as final fallback
                        df = pd.read_csv(data_file, encoding='latin-1', errors='replace')
                df = df.fillna('')
                
                prs = Presentation('template.pptx')
                source_slide = prs.slides[0]
                slide_width = prs.slide_width 
                
                # ==========================================
                # 🎨 Design & Layout Configuration
                # ==========================================
                x_margin = Inches(0.15)       
                left_align = Inches(0.5)      
                
                # Dynamic width to ensure perfect symmetric margins on both sides
                text_width = slide_width - (left_align * 2)

                # Custom widths for each session icon
                presenters_icon_w = Inches(1.1)
                description_icon_w = Inches(1.5)
                review_icon_w = Inches(1.4)

                # Font family and size settings for each section
                font_presenters = "Arial"      
                size_presenters = 10
                font_description = "Calibri"   
                size_description = 11
                font_review = "Arial"          
                size_review = 11
                # ==========================================

                for index, row in df.iterrows():
                    new_slide = prs.slides.add_slide(prs.slide_layouts[6])

                    # Remove system layout placeholders
                    for shp in new_slide.shapes:
                        if shp.is_placeholder:
                            sp = shp.element
                            sp.getparent().remove(sp)

                    # Replicate master layout slide elements
                    for shape in source_slide.shapes:
                        new_slide.shapes.element.append(copy.deepcopy(shape.element))

                    # Map static header placeholders (Title, Session, Score)
                    for shape in new_slide.shapes:
                        if shape.has_text_frame:
                            for key in top_general_keys:
                                if key in df.columns:
                                    val = str(row[key]).strip()
                                    if (key == 'id' or key == 'score') and val.endswith('.0'):
                                        val = val[:-2]
                                    replace_text_safely(shape, key, val)

                    # Apply custom background image dynamically if available in repository
                    try:
                        if os.path.exists('background.png'):
                            new_slide.background.fill.user_picture('background.png')
                        elif os.path.exists('background.jpg'):
                            new_slide.background.fill.user_picture('background.jpg')
                    except Exception:
                        pass # Ignore background error silently to prevent app crash

                    # ==============================================================
                    # 🚀 Dynamic Layout Generation Flow
                    # ==============================================================
                    current_top = Inches(1.8) 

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
                    current_top += est_height_p + (4 * x_margin)


                    # --- [2] Project Description Session ---
                    if os.path.exists('icon_description.png'):
                        pic2 = new_slide.shapes.add_picture('icon_description.png', left_align, current_top, width=description_icon_w)
                        current_top += pic2.height + x_margin
                    else: 
                        current_top += x_margin

                    desc_text = row.get('description', '')
                    est_height_d = estimate_text_height(desc_text, size_description, text_width)
                    add_formatted_text_box(new_slide, desc_text, left_align, current_top, text_width, est_height_d, font_description, size_description)
                    current_top += est_height_d + (4 * x_margin)


                    # --- [3] Review Evaluation Session ---
                    if os.path.exists('icon_review.png'):
                        pic3 = new_slide.shapes.add_picture('icon_review.png', left_align, current_top, width=review_icon_w)
                        current_top += pic3.height + x_margin
                    else: 
                        current_top += x_margin

                    review_text = row.get('comments', '')
                    est_height_r = estimate_text_height(review_text, size_review, text_width)
                    add_formatted_text_box(new_slide, review_text, left_align, current_top, text_width, est_height_r, font_review, size_review)

                # Remove the original master slide and save the dynamic generation deck
                rId = prs.slides._sldIdLst[0].rId
                prs.part.drop_rel(rId)
                del prs.slides._sldIdLst[0]

                ppt_output = BytesIO()
                prs.save(ppt_output)
                
                st.success("✨ Slides generated successfully with custom background, perfect margins, and dynamic spacing!")
                st.download_button(label="📥 Download Result PPT", data=ppt_output.getvalue(), file_name="Final_Session_Deck.pptx")
                
            except Exception as e:
                st.error(f"Error during processing: {e}")
    else:
        st.warning("Please upload a CSV file to begin.")
