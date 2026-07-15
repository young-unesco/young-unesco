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
                if id_val.endswith('.0'): id_val = id_val[:-2]
                full_title = f"#{id_val} {title_val}" if id_val else title_val
                
                title_top = cat_top + cat_h 
                # Calculating height with tight=True to remove extra margins
                h_title_est = estimate_text_height(full_title, 18, text_width, line_spacing=1.0, tight=True)
                add_formatted_text_box(slide, full_title, left_align, title_top, text_width, h_title_est, font_name="Inter", font_size=18, is_bold=True, line_spacing=1.0)

                # C. CONTENT ENGINE
                start_top = title_top + h_title_est + Inches(0.1) # Small gap after tight title
                
                icon_h = Inches(0.22)
                total_fixed_h = (icon_h * 3) + (x_margin * 3) + (section_gap * 2)
                available_h = slide_h - start_top - Inches(0.4) 

                presenters = ", ".join([f"{str(row.get(f'p{i}_first',''))} {str(row.get(f'p{i}_last',''))} ({str(row.get(f'p{i}_org',''))})".strip() for i in range(1,6) if str(row.get(f'p{i}_first',''))])
                description = str(row.get('description', ''))
                comments = str(row.get('comments', ''))

                # Smart Compression Logic
                f_size, l_space = 8.5, 1.15 
                
                current_total_h = estimate_text_height(presenters, f_size, text_width, l_space) + \
                                  estimate_text_height(description, f_size, text_width, l_space) + \
                                  estimate_text_height(comments, f_size, text_width, l_space) + total_fixed_h
                
                if current_total_h > available_h:
                    l_space = 1.0
                    current_total_h = estimate_text_height(presenters, f_size, text_width, l_space) + \
                                      estimate_text_height(description, f_size, text_width, l_space) + \
                                      estimate_text_height(comments, f_size, text_width, l_space) + total_fixed_h
                
                if current_total_h > available_h:
                    f_size = 7.5
                    current_total_h = estimate_text_height(presenters, f_size, text_width, l_space) + \
                                      estimate_text_height(description, f_size, text_width, l_space) + \
                                      estimate_text_height(comments, f_size, text_width, l_space) + total_fixed_h

                # DRAWING
                current_top = start_top
                if os.path.exists('icon_presenters.png'):
                    slide.shapes.add_picture('icon_presenters.png', left_align, current_top, width=Inches(0.81), height=icon_h)
                    current_top += icon_h + x_margin
                h_p_est = estimate_text_height(presenters, f_size, text_width, l_space)
                add_formatted_text_box(slide, presenters, left_align, current_top, text_width, h_p_est, font_size=f_size, line_spacing=l_space)
                current_top += h_p_est + section_gap

                if os.path.exists('icon_description.png'):
                    slide.shapes.add_picture('icon_description.png', left_align, current_top, width=Inches(1.29), height=icon_h)
                    current_top += icon_h + x_margin
                h_d_est = estimate_text_height(description, f_size, text_width, l_space)
                add_formatted_text_box(slide, description, left_align, current_top, text_width, h_d_est, font_size=f_size, line_spacing=l_space)
                current_top += h_d_est + section_gap

                if os.path.exists('icon_review.png'):
                    slide.shapes.add_picture('icon_review.png', left_align, current_top, width=Inches(1.17), height=icon_h)
                    current_top += icon_h + x_margin
                h_r_est = estimate_text_height(comments, f_size, text_width, l_space)
                add_formatted_text_box(slide, comments, left_align, current_top, text_width, h_r_est, font_size=f_size, line_spacing=l_space)

            ppt_output = BytesIO()
            prs.save(ppt_output)
            st.success("✨ PPT generated! Title margins and spacing optimized.")
            st.download_button(label="📥 Download PPT", data=ppt_output.getvalue(), file_name="Smart_Final_Deck.pptx")
            
        except Exception as e:
            st.error(f"Error: {e}")
    else:
        st.warning("Please upload a CSV file.")
