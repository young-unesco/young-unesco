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

def estimate_text_height(text, font_size_pt, width_emu, line_spacing=1.15, tight=False):
    """
    Estimates text box height. 
    If tight=True, removes all safety buffers for a margin-less fit (used for Title).
    """
    if not text: return Inches(0.01)
    width_inches = width_emu / 914400 
    width_pt = width_inches * 72 
    avg_char_width_pt = font_size_pt * 0.52 
    chars_per_line = max(1, int(width_pt / avg_char_width_pt))
    
    total_lines = 0
    for paragraph in str(text).split('\n'):
        paragraph = paragraph.strip()
        if len(paragraph) == 0:
            total_lines += 1
        else:
            total_lines += math.ceil(len(paragraph) / chars_per_line)
            
    if tight:
        # Absolute zero-margin height for title
        height_inches = (total_lines * font_size_pt * line_spacing) / 72
        return Inches(height_inches)
    else:
        # Safe height for content body to prevent overlapping
        height_inches = (total_lines * font_size_pt * line_spacing * 1.1) / 72
        return Inches(height_inches) + Inches(0.05)

def add_formatted_text_box(slide, text, left, top, width, height, font_name='Inter', font_size=8.5, is_bold=False, color=None, line_spacing=1.15):
    """Creates a text box with zero internal margins."""
    tx_box = slide.shapes.add_textbox(left, top, width, Inches(0.01))
    tf = tx_box.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT
    
    # Strictly remove all internal padding
    tf.margin_top = tf.margin_bottom = tf.margin_left = tf.margin_right = Inches(0)
    
    p = tf.paragraphs[0]
    p.text = str(text)
    p.space_after = p.space_before = Pt(0)
    p.line_spacing = line_spacing 
        
    for run in p.runs:
        run.font.name = font_name
        run.font.size = Pt(font_size)
        run.font.bold = is_bold
        if color:
            run.font.color.rgb = RGBColor(*color)
    return tx_box

# --- 3. Main Streamlit Web UI ---
st.title("📊 Smart PPT Automator")
st.write("Generating precise UNESCO-style decks with zero-margin titles.")

data_file = st.file_uploader("Upload Data File (CSV)", type=['csv'])

if st.button("🚀 Generate PowerPoint"):
    if data_file:
        try:
            try:
                df = pd.read_csv(data_file, encoding='utf-8-sig')
            except Exception:
                try: data_file.seek(0); df = pd.read_csv(data_file, encoding='utf-8')
                except Exception:
                    try: data_file.seek(0); df = pd.read_csv(data_file, encoding='cp1252')
                    except Exception: data_file.seek(0); df = pd.read_csv(data_file, encoding='cp949', encoding_errors='replace')
            df = df.fillna('')
            
            prs = Presentation()
            prs.slide_width, prs.slide_height = Inches(10), Inches(5.625)
            
            # --- Global Layout (Margins reduced by 1/3) ---
            left_align = Inches(0.22)
            slide_w, slide_h = prs.slide_width, prs.slide_height
            text_width = slide_w - (left_align * 2)
            x_margin, section_gap = Inches(0.05), Inches(0.1)     
            
            for index, row in df.iterrows():
                slide = prs.slides.add_slide(prs.slide_layouts[6])
                if os.path.exists('background.png'):
                    slide.shapes.add_picture('background.png', 0, 0, width=slide_w, height=slide_h)

                # A. HEADER
                session_str = str(row.get('session', '')).strip()
                score_str = str(row.get('score', '')).strip()
                if score_str.endswith('.0'): score_str = score_str[:-2]
                header_meta = f"{session_str} (★{score_str}.0)" if score_str else session_str
                
                cat_top, cat_h = Inches(0.23), Inches(0.2)
                add_formatted_text_box(slide, header_meta, left_align, cat_top, text_width, cat_h, font_name="Inter", font_size=11, color=(80, 80, 80), is_bold=True)
                
                # B. TITLE - Optimized for Zero Margin & 1.0 Spacing
                id_val, title_val = str(row.get('id', '')).strip(), str(row.get('title', '')).strip()
                if id_val.endswith('.
