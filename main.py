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

def estimate_text_height(text, font_size_pt, width_emu, line_spacing=1.5, tight=False):
    """Conservative height estimator without extra buffers to maximize space usage."""
    if not text: return Inches(0.01)
    width_inches = width_emu / 914400 
    width_pt = width_inches * 72 
    avg_char_width_pt = font_size_pt * 0.51 
    chars_per_line = max(1, int(width_pt / avg_char_width_pt))
    
    total_lines = 0
    for paragraph in str(text).split('\n'):
        paragraph = paragraph.strip()
        if len(paragraph) == 0: total_lines += 1
        else: total_lines += math.ceil(len(paragraph) / chars_per_line)
            
    # Absolute height calculation
    height_inches = (total_lines * font_size_pt * line_spacing) / 72
    return Inches(height_inches)

def add_formatted_text_box(slide, text, left, top, width, height, font_name='Inter', font_size=8.5, is_bold=False, color=None, line_spacing=1.5):
    """Creates a text box with zero padding and precise line spacing."""
    tx_box = slide.shapes.add_textbox(left, top, width, Inches(0.01))
    tf = tx_box.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT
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
st.title("📊 Balanced PPT Automator")
st.write("Dynamic vertical balancing: Redistributes bottom whitespace between sections.")

data_file = st.file_uploader("Upload Data File (CSV)", type=['csv'])

if st.button("🚀 Generate Balanced PowerPoint"):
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
            
            left_align = Inches(0.22)
            slide_w, slide_h = prs.slide_width, prs.slide_height
            text_width = slide_w - (left_align * 2)
            x_margin = Inches(0.05) # Tight gap between Icon and Text
            
            for index, row in df.iterrows():
                slide = prs.slides.add_slide(prs.slide_layouts[6])
                if os.path.exists('background.png'):
                    slide.shapes.add_picture('background.png', 0, 0, width=slide_w, height=slide_h)

                # A. HEADER & TITLE
                session_str, score_str = str(row.get('session', '')).strip(), str(row.get('score', '')).strip()
                if score_str.endswith('.0'): score_str = score_str[:-2]
                header_meta = f"{session_str} (★{score_str}.0)" if score_str else session_str
                cat_top, cat_h = Inches(0.23), Inches(0.2)
                add_formatted_text_box(slide, header_meta, left_align, cat_top, text_width, cat_h, font_name="Inter", font_size=11, color=(80, 80, 80), is_bold=True)
                
                id_val, title_val = str(row.get('id', '')).strip(), str(row.get('title', '')).strip()
                if id_val.endswith('.0'): id_val = id_val[:-2]
                full_title = f"#{id_val} {title_val}" if id_val else title_val
                title_top = cat_top + cat_h 
                h_title_est = estimate_text_height(full_title, 18, text_width, line_spacing=1.0, tight=True)
                add_formatted_text_box(slide, full_title, left_align, title_top, text_width, h_title_est, font_name="Inter", font_size=18, is_bold=True, line_spacing=1.0)

                # ==============================================================
                # 🚀 DYNAMIC BALANCING ENGINE
                # ==============================================================
                start_top = title_top + h_title_est + Inches(0.12)
                available_h = slide_h - start_top - Inches(0.15) # Leave only 0.15" bottom margin
                icon_h = Inches(0.22)
                
                # Prep Content
                presenters = ", ".join([f"{str(row.get(f'p{i}_first',''))} {str(row.get(f'p{i}_last',''))} ({str(row.get(f'p{i}_org',''))})".strip() for i in range(1,6) if str(row.get(f'p{i}_first',''))])
                description = str(row.get('description', ''))
                comments = str(row.get('comments', ''))

                f_size, l_space = 8.5, 1.5 
                
                # Calculate required height for text blocks (sum of all 3)
                h_p = estimate_text_height(presenters, f_size, text_width, l_space)
                h_d = estimate_text_height(description, f_size, text_width, l_space)
                h_r = estimate_text_height(comments, f_size, text_width, l_space)
                
                # Total height with minimum section gaps (0.1")
                min_section_gap = Inches(0.1)
                total_min_h = (icon_h * 3) + (x_margin * 3) + (min_section_gap * 2) + h_p + h_d + h_r
                
                # Redistribute extra space into section gaps
                if total_min_h < available_h:
                    extra_space = available_h - total_min_h
                    # Distribute extra space into the two gaps between sections
                    # Cap the gap at 0.4" to avoid looking too scattered
                    dynamic_section_gap = min_section_gap + (extra_space / 2.5)
                    if dynamic_section_gap > Inches(0.45): dynamic_section_gap = Inches(0.45)
                else:
                    dynamic_section_gap = min_section_gap

                # Smart Compression (only if still overflowing)
                if total_min_h > available_h:
                    f_size = 7.5
                    h_p = estimate_text_height(presenters, f_size, text_width, l_space)
                    h_d = estimate_text_height(description, f_size, text_width, l_space)
                    h_r = estimate_text_height(comments, f_size, text_width, l_space)
                    dynamic_section_gap = min_section_gap # Reset to tight when crowded

                # D. DRAWING PHASE
                current_top = start_top
                # Section 1
                if os.path.exists('icon_presenters.png'):
                    slide.shapes.add_picture('icon_presenters.png', left_align, current_top, width=Inches(0.81), height=icon_h); current_top += icon_h + x_margin
                add_formatted_text_box(slide, presenters, left_align, current_top, text_width, h_p, font_size=f_size, line_spacing=l_space)
                current_top += h_p + dynamic_section_gap # Applied Distributed Gap

                # Section 2
                if os.path.exists('icon_description.png'):
                    slide.shapes.add_picture('icon_description.png', left_align, current_top, width=Inches(1.29), height=icon_h); current_top += icon_h + x_margin
                add_formatted_text_box(slide, description, left_align, current_top, text_width, h_d, font_size=f_size, line_spacing=l_space)
                current_top += h_d + dynamic_section_gap # Applied Distributed Gap

                # Section 3
                if os.path.exists('icon_review.png'):
                    slide.shapes.add_picture('icon_review.png', left_align, current_top, width=Inches(1.17), height=icon_h); current_top += icon_h + x_margin
                add_formatted_text_box(slide, comments, left_align, current_top, text_width, h_r, font_size=f_size, line_spacing=l_space)

            ppt_output = BytesIO()
            prs.save(ppt_output)
            st.success("✨ Balanced PPT generated! Whitespace is now distributed between sections.")
            st.download_button(label="📥 Download Balanced PPT", data=ppt_output.getvalue(), file_name="Balanced_Layout_Deck.pptx")
            
        except Exception as e:
            st.error(f"Error: {e}")
    else:
        st.warning("Please upload a CSV file.")
