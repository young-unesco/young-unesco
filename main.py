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
        st.error("😕 Wrong password.")

if not check_password():
    st.stop()

# --- 2. PPT Helper Functions ---

def estimate_text_height(text, font_size_pt, width_emu, line_spacing=1.5):
    """
    High-precision height calculator applying the exact aspect ratio (0.47) 
    of the Inter font and PPT's actual line spacing rendering (1.2 multiplier).
    """
    text = str(text).strip()
    if not text: return Inches(0.01)
    
    width_inches = width_emu / 914400 
    width_pt = width_inches * 72 
    
    avg_char_width_pt = font_size_pt * 0.47 
    chars_per_line = max(1, int(width_pt / avg_char_width_pt))
    
    total_lines = 0
    for paragraph in text.split('\n'):
        paragraph = paragraph.strip()
        if len(paragraph) == 0: total_lines += 1
        else: total_lines += math.ceil(len(paragraph) / chars_per_line)
            
    height_inches = (total_lines * font_size_pt * 1.2 * line_spacing) / 72
    return Inches(height_inches)

def add_formatted_text_box(slide, text, left, top, width, height, font_name='Inter', font_size=8.5, is_bold=False, color=None, line_spacing=1.5):
    """Assigns the exact calculated height so the box fits the text perfectly from the start."""
    tx_box = slide.shapes.add_textbox(left, top, width, height)
    tf = tx_box.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT
    tf.margin_top = tf.margin_bottom = tf.margin_left = tf.margin_right = Inches(0)
    
    p = tf.paragraphs[0]
    p.text = str(text).strip()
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
st.write("Ensuring pixel-perfect text boxes and dynamic vertical balancing.")

data_file = st.file_uploader("Upload Data File (CSV)", type=['csv'])

if st.button("🚀 Generate Optimized PowerPoint"):
    if data_file:
        try:
            # Handle encoding issues gracefully
            try:
                df = pd.read_csv(data_file, encoding='utf-8-sig')
            except Exception:
                try: data_file.seek(0); df = pd.read_csv(data_file, encoding='utf-8')
                except Exception:
                    try: data_file.seek(0); df = pd.read_csv(data_file, encoding='cp1252')
                    except Exception: data_file.seek(0); df = pd.read_csv(data_file, encoding='cp949', encoding_errors='replace')
            
            # Fill NaN values with empty strings to prevent errors
            df = df.fillna('')
            
            prs = Presentation()
            prs.slide_width, prs.slide_height = Inches(10), Inches(5.625)
            
            # Global Margins
            left_align = Inches(0.22)
            slide_w, slide_h = prs.slide_width, prs.slide_height
            text_width = slide_w - (left_align * 2)
            x_margin = Inches(0.05)
