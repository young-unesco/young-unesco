import streamlit as st
import pandas as pd
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import MSO_AUTO_SIZE
import copy
import os
import math
from io import BytesIO

st.set_page_config(page_title="AI in Education Task Team Portal", layout="centered")

# --- 1. Security System ---
def check_password():
    """Authenticates the user before granting access to the tool."""
    if "password_correct" not in st.session_state:
        st.text_input("Please enter the team password:", type="password", key="password_input", on_change=verify_password)
        return False
    return st.session_state["password_correct"]

def verify_password():
    """Validates the inputted password against the system credentials."""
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
    """Safely replaces text placeholders in the top section while maintaining the original formatting."""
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
    """Dynamically estimates the required text box height optimized for Inter 8.5pt with zero buffer."""
    if not text: return Inches(0.01)
    
    width_inches = width_emu / 914400 
    width_pt = width_inches * 72 
    
    # Precision tuning: Average character width ratio for Inter font
    avg_char_width_pt = font_size_pt * 0.48 
    chars_per_line = max(1, int(width_pt / avg_char_width_pt))
    
    total_lines = 0
    for paragraph in str(text).split('\n'):
        paragraph = paragraph.strip()
        if len(paragraph) == 0:
            total_lines += 1
        else:
            total_lines += math.ceil(len(paragraph) / chars_per_line)
            
    # Calculate height using 1.15x line spacing + absolute minimum 0.05 inch safety buffer
    height_inches = (total_lines * font_size_pt * 1.15) / 72
    return Inches(height_inches) + Inches(0.05)

def add_formatted_text_box(slide, text, left, top, width, height, font_name='Inter', font_size=8.5):
    """Creates a text box with Auto-Fit and strict zero internal margins/spacing."""
    tx_box = slide.shapes.add_textbox(left, top, width, height)
    tf = tx_box.text_frame
    tf.word_wrap = True
    
    # Enable native PowerPoint shape-to-fit-text behavior
    tf.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT
    
    # Remove all internal padding from the text box
    tf.margin_top = Inches(0)
    tf.margin_bottom = Inches(0)
    tf.margin_left = Inches(0)
    tf.margin_right = Inches(0)
    
    p = tf.paragraphs[0]
    p.text = str(text)
    
    # Force remove paragraph spacing added natively by PowerPoint
    p.space_after = Pt(0)
    p.space_before = Pt(0)
    
    # Apply global font configurations
    for run in p.runs:
        run.font.name = font_name
        run.font.size = Pt(font_size)
    return tx_box


# --- 3. Main Streamlit Web UI ---
st.title("📊 Training Session PPT Automator")
st.write("Upload your CSV data below. Backgrounds, Inter font, and spacing are fully automated!")

data_file = st.file_uploader("Upload Data File (CSV UTF-8 Recommended)", type=['csv'])

if st.button("🚀 Generate PowerPoint"):
    if data_file:
        if not os.path.exists('template.pptx'):
            st.error("❌ System Error: 'template.pptx' not found in the repository.")
        else:
            try:
                # Upgraded robust CSV encoding reader (handles French/European characters better)
                try:
                    df = pd.read_csv(data_file, encoding='utf-8-sig')
                except Exception:
                    try:
                        data_file.seek(0)
                        df = pd.read_csv(data_file, encoding='utf-8')
                    except Exception:
                        try:
                            data_file.seek(0)
                            # CP1252 handles French/European characters effectively
                            df = pd.read_csv(data_file, encoding='cp1252')
                        except Exception:
                            data_file.seek(0)
                            # Fallback to Korean CP949 and force replace unreadable characters
                            df = pd.read_csv(data_file, encoding='cp949', encoding_errors='replace')
                df = df.fillna('')
                
                prs = Presentation('template.pptx')
                source_slide = prs.slides[0]
                slide_width = prs.slide_width 
                slide_height = prs.slide_height
                
                # ==========================================
                # 🎨 Design & Layout Configuration
                # ==========================================
                x_margin = Inches(0.05)       # Tight margin between icon and text
                icon_top_margin = Inches(0.25) # Exact 0.25 inch margin applied before next sections
                left_align = Inches(0.5)      
                
                text_width = slide_width - (left_align * 2)

                presenters_icon_w = Inches(1.1)
                description_icon_w = Inches(1.5)
                review_icon_w = Inches(1.4)

                # Global Font Settings
                global_font = "Inter"      
                global_size = 8.5
                # ==========================================

                for index, row in df.iterrows():
                    new_slide = prs.slides.add_slide(prs.slide_layouts[6])

                    # Clear default system placeholders
                    for shp in new_slide.shapes:
                        if shp.is_placeholder:
                            sp = shp.element
                            sp.getparent().remove(sp)

                    # Initialize background image layer (if exists in repo)
                    try:
                        if os.path.exists('background.png'):
                            new_slide.shapes.add_picture('background.png', 0, 0, width=slide_width, height=slide_height)
                        elif os.path.exists('background.jpg'):
                            new_slide.shapes.add_picture('background.jpg', 0, 0, width=slide_width, height=slide_height)
                    except Exception:
                        pass 

                    # Replicate master layout slide elements on top of the background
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

                    est_height_p = estimate_text_height(final_presenters, global_size, text_width)
                    add_formatted_text_box(new_slide, final_presenters, left_align, current_top, text_width, est_height_p, global_font, global_size)
                    
                    # Add exactly 0.25 inch margin before the next section
                    current_top += est_height_p + icon_top_margin


                    # --- [2] Project Description Session ---
                    if os.path.exists('icon_description.png'):
                        pic2 = new_slide.shapes.add_picture('icon_description.png', left_align, current_top, width=description_icon_w)
                        current_top += pic2.height + x_margin
                    else: 
                        current_top += x_margin

                    desc_text = row.get('description', '')
                    est_height_d = estimate_text_height(desc_text, global_size, text_width)
                    add_formatted_text_box(new_slide, desc_text, left_align, current_top, text_width, est_height_d, global_font, global_size)
                    
                    # Add exactly 0.25 inch margin before the next section
                    current_top += est_height_d + icon_top_margin


                    # --- [3] Review Evaluation Session ---
                    if os.path.exists('icon_review.png'):
                        pic3 = new_slide.shapes.add_picture('icon_review.png', left_align, current_top, width=review_icon_w)
                        current_top += pic3.height + x_margin
                    else: 
                        current_top += x_margin

                    review_text = row.get('comments', '')
                    est_height_r = estimate_text_height(review_text, global_size, text_width)
                    add_formatted_text_box(new_slide, review_text, left_align, current_top, text_width, est_height_r, global_font, global_size)

                # Remove the original master slide and save the output
                rId = prs.slides._sldIdLst[0].rId
                prs.part.drop_rel(rId)
                del prs.slides._sldIdLst[0]

                ppt_output = BytesIO()
                prs.save(ppt_output)
                
                st.success("✨ Slides generated successfully with perfect margins and dynamic spacing!")
                st.download_button(label="📥 Download Result PPT", data=ppt_output.getvalue(), file_name="Final_Session_Deck.pptx")
                
            except Exception as e:
                st.error(f"Error during processing: {e}")
    else:
        st.warning("Please upload a CSV file to begin.")
