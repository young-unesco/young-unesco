import streamlit as st
import pandas as pd
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.enum.shapes import MSO_SHAPE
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

def estimate_text_height(text, font_size_pt, width_emu):
    """Estimates text box height for Inter 8.5pt with tight layout precision."""
    if not text: return Inches(0.01)
    width_inches = width_emu / 914400 
    width_pt = width_inches * 72 
    avg_char_width_pt = font_size_pt * 0.48 
    chars_per_line = max(1, int(width_pt / avg_char_width_pt))
    total_lines = 0
    for paragraph in str(text).split('\n'):
        paragraph = paragraph.strip()
        if len(paragraph) == 0: total_lines += 1
        else: total_lines += math.ceil(len(paragraph) / chars_per_line)
    height_inches = (total_lines * font_size_pt * 1.15) / 72
    return Inches(height_inches) + Inches(0.05)

def add_formatted_text_box(slide, text, left, top, width, height, font_name='Inter', font_size=8.5, is_bold=False, color=None, line_spacing=None):
    """Creates a text box with zero padding and strictly applied formatting."""
    tx_box = slide.shapes.add_textbox(left, top, width, height)
    tf = tx_box.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT
    tf.margin_top = tf.margin_bottom = tf.margin_left = tf.margin_right = Inches(0)
    
    p = tf.paragraphs[0]
    p.text = str(text)
    p.space_after = p.space_before = Pt(0)
    
    # Force specific line spacing if provided (e.g., 1.0)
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
st.write("Generating professional UNESCO-style decks directly from data. No template file required.")

data_file = st.file_uploader("Upload Data File (CSV UTF-8 Recommended)", type=['csv'])

if st.button("🚀 Generate PowerPoint"):
    if data_file:
        try:
            # Robust CSV encoding reader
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
            
            # Initialize a blank 16:9 presentation from scratch
            prs = Presentation()
            prs.slide_width = Inches(10)
            prs.slide_height = Inches(5.625)
            
            # --- Global Layout Configuration ---
            left_align = Inches(0.5)
            slide_w = prs.slide_width
            slide_h = prs.slide_height
            text_width = slide_w - (left_align * 2)
            
            # Reverting back to the perfectly balanced tight margins
            x_margin = Inches(0.05)       # Tight margin between icon and text
            section_gap = Inches(0.1)     # Minimal gap after text before the next icon
            
            for index, row in df.iterrows():
                # Add a blank slide
                slide = prs.slides.add_slide(prs.slide_layouts[6])
                
                # A. DRAW BACKGROUND
                try:
                    if os.path.exists('background.png'):
                        slide.shapes.add_picture('background.png', 0, 0, width=slide_w, height=slide_h)
                    elif os.path.exists('background.jpg'):
                        slide.shapes.add_picture('background.jpg', 0, 0, width=slide_w, height=slide_h)
                except Exception:
                    pass
                
                # B. DRAW HEADER BAR (Green)
                bar_h = Inches(0.08)
                shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, slide_w, bar_h)
                shape.fill.solid()
                shape.fill.fore_color.rgb = RGBColor(0, 178, 169) # UNESCO Green
                shape.line.fill.background() 

                # C. STATIC HEADER SECTION
                # Category (Session) & Score
                session_str = str(row.get('session', '')).strip()
                score_str = str(row.get('score', '')).strip()
                if score_str.endswith('.0'): score_str = score_str[:-2]
                header_meta = f"{session_str} (★{score_str}.0)" if score_str else session_str
                
                cat_top = Inches(0.35)
                cat_height = Inches(0.2)
                add_formatted_text_box(slide, header_meta, left_align, cat_top, text_width, cat_height, font_name="Arial", font_size=11, color=(80, 80, 80), is_bold=True)
                
                # ID and Title (Zero gap below category, Line spacing 1.0)
                id_val = str(row.get('id', '')).strip()
                if id_val.endswith('.0'): id_val = id_val[:-2]
                title_val = str(row.get('title', '')).strip()
                full_title = f"#{id_val} {title_val}" if id_val else title_val
                
                title_top = cat_top + cat_height # Places it exactly below the category
                add_formatted_text_box(slide, full_title, left_align, title_top, text_width, Inches(0.4), font_name="Arial", font_size=18, is_bold=True, line_spacing=1.0)


                # ==============================================================
                # 🚀 DYNAMIC CONTENT ENGINE (Tight Layout Restored)
                # ==============================================================
                current_top = Inches(1.3) # Start content block optimally below the header

                # --- Section 1: Presenters ---
                presenter_list = []
                for i in range(1, 6):
                    f, l = str(row.get(f'p{i}_first', '')).strip(), str(row.get(f'p{i}_last', '')).strip()
                    org = str(row.get(f'p{i}_org', '')).strip()
                    country = str(row.get(f'p{i}_country', '')).strip() if i == 1 else ""
                    if f or l:
                        details = [d for d in [org, country] if d]
                        p_str = f"{f} {l} ({', '.join(details)})" if details else f"{f} {l}"
                        presenter_list.append(p_str)
                final_presenters = ", ".join(presenter_list)

                if os.path.exists('icon_presenters.png'):
                    pic1 = slide.shapes.add_picture('icon_presenters.png', left_align, current_top, width=Inches(1.1))
                    current_top += pic1.height + x_margin
                else:
                    current_top += x_margin
                
                h_p = estimate_text_height(final_presenters, 8.5, text_width)
                add_formatted_text_box(slide, final_presenters, left_align, current_top, text_width, h_p, font_name="Inter", font_size=8.5)
                current_top += h_p + section_gap

                # --- Section 2: Project Description ---
                if os.path.exists('icon_description.png'):
                    pic2 = slide.shapes.add_picture('icon_description.png', left_align, current_top, width=Inches(1.5))
                    current_top += pic2.height + x_margin
                else:
                    current_top += x_margin
                
                desc_txt = str(row.get('description', ''))
                h_d = estimate_text_height(desc_txt, 8.5, text_width)
                add_formatted_text_box(slide, desc_txt, left_align, current_top, text_width, h_d, font_name="Inter", font_size=8.5)
                current_top += h_d + section_gap

                # --- Section 3: Review Evaluation ---
                if os.path.exists('icon_review.png'):
                    pic3 = slide.shapes.add_picture('icon_review.png', left_align, current_top, width=Inches(1.4))
                    current_top += pic3.height + x_margin
                else:
                    current_top += x_margin
                
                comm_txt = str(row.get('comments', ''))
                h_r = estimate_text_height(comm_txt, 8.5, text_width)
                add_formatted_text_box(slide, comm_txt, left_align, current_top, text_width, h_r, font_name="Inter", font_size=8.5)

            # Output and Download
            ppt_output = BytesIO()
            prs.save(ppt_output)
            st.success("✨ PPT generated completely from scratch with your exact specifications!")
            st.download_button(label="📥 Download Result PPT", data=ppt_output.getvalue(), file_name="Automated_Session_Deck.pptx")
            
        except Exception as e:
            st.error(f"Error: {e}")
    else:
        st.warning("Please upload a CSV file.")
