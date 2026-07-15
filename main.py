import streamlit as st
import pandas as pd
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.dml.color import RGBColor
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

def estimate_text_height(text, font_size_pt, width_emu):
    """Dynamically estimates text box height based on font size and line wrapping."""
    if not text: return Inches(0.01)
    width_inches = width_emu / 914400 
    width_pt = width_inches * 72 
    # Buffer for Inter font character width
    avg_char_width_pt = font_size_pt * 0.48 
    chars_per_line = max(1, int(width_pt / avg_char_width_pt))
    total_lines = 0
    for paragraph in str(text).split('\n'):
        paragraph = paragraph.strip()
        if len(paragraph) == 0: total_lines += 1
        else: total_lines += math.ceil(len(paragraph) / chars_per_line)
    # Applying 1.15x line spacing factor for height estimation
    height_inches = (total_lines * font_size_pt * 1.15) / 72
    return Inches(height_inches) + Inches(0.05)

def add_formatted_text_box(slide, text, left, top, width, height, font_name='Inter', font_size=8.5, is_bold=False, color=None, line_spacing=None):
    """Creates a text box with zero padding and explicit font/spacing control."""
    tx_box = slide.shapes.add_textbox(left, top, width, height)
    tf = tx_box.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT
    tf.margin_top = tf.margin_bottom = tf.margin_left = tf.margin_right = Inches(0)
    
    p = tf.paragraphs[0]
    p.text = str(text)
    p.space_after = p.space_before = Pt(0)
    
    # Strictly enforce line spacing (e.g., 1.0)
    if line_spacing is not None:
        p.line_spacing = line_spacing
        
    for run in p.runs:
        run.font.name = font_name
        run.font.size = Pt(font_size)
        run.font.bold = is_bold
        if color:
            run.font.color.rgb = RGBColor(*color)
    return tx_box


# --- 3. Main Streamlit Web UI ---
st.title("📊 Dynamic PPT Automator")
st.write("Layouts are now fully dynamic based on title length.")

data_file = st.file_uploader("Upload Data File (CSV UTF-8 Recommended)", type=['csv'])

if st.button("🚀 Generate PowerPoint"):
    if data_file:
        try:
            # Multi-fallback encoding reader
            try:
                df = pd.read_csv(data_file, encoding='utf-8-sig')
            except Exception:
                try:
                    data_file.seek(0)
                    df = pd.read_csv(data_file, encoding='utf-8')
                except Exception:
                    try:
                        data_file.seek(0)
                        df = pd.read_csv(data_file, encoding='cp1252')
                    except Exception:
                        data_file.seek(0)
                        df = pd.read_csv(data_file, encoding='cp949', encoding_errors='replace')
            df = df.fillna('')
            
            # Create a blank 16:9 presentation
            prs = Presentation()
            prs.slide_width = Inches(10)
            prs.slide_height = Inches(5.625)
            
            # --- Global Layout Configuration (Margins reduced by 1/3) ---
            left_align = Inches(0.22)
            slide_w = prs.slide_width
            slide_h = prs.slide_height
            text_width = slide_w - (left_align * 2)
            
            # Micro-spacing configurations
            x_margin = Inches(0.05)       
            section_gap = Inches(0.1)     
            
            for index, row in df.iterrows():
                slide = prs.slides.add_slide(prs.slide_layouts[6])
                
                # A. DRAW BACKGROUND
                try:
                    if os.path.exists('background.png'):
                        slide.shapes.add_picture('background.png', 0, 0, width=slide_w, height=slide_h)
                    elif os.path.exists('background.jpg'):
                        slide.shapes.add_picture('background.jpg', 0, 0, width=slide_w, height=slide_h)
                except Exception:
                    pass

                # B. STATIC HEADER SECTION
                # Category (Session) & Score (Top margin reduced by 1/3)
                session_str = str(row.get('session', '')).strip()
                score_str = str(row.get('score', '')).strip()
                if score_str.endswith('.0'): score_str = score_str[:-2]
                header_meta = f"{session_str} (★{score_str}.0)" if score_str else session_str
                
                cat_top = Inches(0.23)
                cat_height = Inches(0.2)
                add_formatted_text_box(slide, header_meta, left_align, cat_top, text_width, cat_height, font_name="Inter", font_size=11, color=(80, 80, 80), is_bold=True)
                
                # C. DYNAMIC TITLE SECTION (Line Spacing 1.0)
                id_val = str(row.get('id', '')).strip()
                if id_val.endswith('.0'): id_val = id_val[:-2]
                title_val = str(row.get('title', '')).strip()
                full_title = f"#{id_val} {title_val}" if id_val else title_val
