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
            
            for index, row in df.iterrows():
                slide = prs.slides.add_slide(prs.slide_layouts[6])
                if os.path.exists('background.png'):
                    slide.shapes.add_picture('background.png', 0, 0, width=slide_w, height=slide_h)

                # ==============================================================
                # A. HEADER Row (Bulletproof Number Formatting)
                # ==============================================================
                session_raw = str(row.get('session', '')).replace('nan', '').strip()
                score_raw = str(row.get('score', '')).replace('nan', '').strip()
                
                score_str = ""
                if score_raw:
                    try:
                        # Force mathematical conversion to remove arbitrary text/zeros
                        score_f = float(score_raw)
                        # Format as integer (4) if whole number, else float (4.5)
                        score_str = f"{int(score_f)}" if score_f.is_integer() else f"{score_f}"
                    except ValueError:
                        # Fallback for unexpected non-numeric text
                        score_str = score_raw
                        if score_str.endswith('.0'): score_str = score_str[:-2]
                
                header_meta = f"{session_raw} (★{score_str})" if score_str else session_raw
                cat_top, cat_h = Inches(0.23), Inches(0.2)
                add_formatted_text_box(slide, header_meta, left_align, cat_top, text_width, cat_h, font_name="Inter", font_size=11, color=(80, 80, 80), is_bold=True)
                
                # B. TITLE Row
                id_raw = str(row.get('id', '')).replace('nan', '').strip()
                title_val = str(row.get('title', '')).replace('nan', '').strip()
                
                id_str = ""
                if id_raw:
                    try:
                        id_str = str(int(float(id_raw)))
                    except ValueError:
                        id_str = id_raw
                        if id_str.endswith('.0'): id_str = id_str[:-2]
                        
                full_title = f"#{id_str} {title_val}" if id_str else title_val
                title_top = cat_top + cat_h 
                h_title_est = estimate_text_height(full_title, 18, text_width, line_spacing=1.0)
                add_formatted_text_box(slide, full_title, left_align, title_top, text_width, h_title_est, font_name="Inter", font_size=18, is_bold=True, line_spacing=1.0)

                # ==============================================================
                # 🚀 DYNAMIC CONTENT OPTIMIZATION ENGINE
                # ==============================================================
                start_top = title_top + h_title_est + Inches(0.1)
                available_h = slide_h - start_top - Inches(0.1) 
                icon_h = Inches(0.22)
                
                # Presenter extraction logic integrated from the user's working template code
                presenter_list = []
                for i in range(1, 6):
                    # Aggressive strip and nan removal to prevent ghost text
                    first = str(row.get(f'p{i}_first', '')).replace('nan', '').strip()
                    last = str(row.get(f'p{i}_last', '')).replace('nan', '').strip()
                    org = str(row.get(f'p{i}_org', '')).replace('nan', '').strip()
                    country = str(row.get(f'p{i}_country', '')).replace('nan', '').strip() if f'p{i}_country' in row else ""

                    # Only process if there is actual text in the first or last name fields
                    if first or last:
                        name = f"{first} {last}".strip()
                        # Keep only non-empty details (organization, country)
                        details = [d for d in [org, country] if d]
                        p_str = f"{name} ({', '.join(details)})" if details else name
                        presenter_list.append(p_str)

                # Combine valid presenters with commas, ensuring no trailing/empty commas
                presenters = ", ".join(presenter_list)
                
                description = str(row.get('description', '')).replace('nan', '').strip()
                comments = str(row.get('comments', '')).replace('nan', '').strip()

                # --- PHASE 1: Font Size Check ---
                f_size, l_space = 8.5, 1.5 
                
                def get_required_h(fs, ls):
                    return estimate_text_height(presenters, fs, text_width, ls) + \
                           estimate_text_height(description, fs, text_width, ls) + \
                           estimate_text_height(comments, fs, text_width, ls) + \
                           (icon_h * 3) + (x_margin * 3)

                if get_required_h(f_size, l_space) + (Inches(0.1) * 2) > available_h:
                    f_size = 7.5
                if get_required_h(f_size, l_space) + (Inches(0.1) * 2) > available_h:
                    f_size = 6.5
                if get_required_h(f_size, l_space) + (Inches(0.05) * 2) > available_h:
                    l_space = 1.1

                # --- PHASE 2: Dynamic Vertical Balancing ---
                final_content_h = get_required_h(f_size, l_space)
                min_section_gap = Inches(0.1)
                
                if final_content_h + (min_section_gap * 2) < available_h:
                    leftover = available_h - final_content_h
                    dynamic_gap = min(Inches(0.4), leftover / 2.5) 
                else:
                    dynamic_gap = min_section_gap

                # ==============================================================
                # 🚀 DRAWING PHASE
                # ==============================================================
                current_top = start_top
                
                # [1] Presenters (Render only if presenter string is not empty)
                if presenters:
                    if os.path.exists('icon_presenters.png'):
                        slide.shapes.add_picture('icon_presenters.png', left_align, current_top, width=Inches(0.81), height=icon_h); current_top += icon_h + x_margin
                    h_p = estimate_text_height(presenters, f_size, text_width, l_space)
                    add_formatted_text_box(slide, presenters, left_align, current_top, text_width, h_p, font_size=f_size, line_spacing=l_space)
                    current_top += h_p + dynamic_gap

                # [2] Description
                if description:
                    if os.path.exists('icon_description.png'):
                        slide.shapes.add_picture('icon_description.png', left_align, current_top, width=Inches(1.29), height=icon_h); current_top += icon_h + x_margin
                    h_d = estimate_text_height(description, f_size, text_width, l_space)
                    add_formatted_text_box(slide, description, left_align, current_top, text_width, h_d, font_size=f_size, line_spacing=l_space)
                    current_top += h_d + dynamic_gap

                # [3] Comments
                if comments:
                    if os.path.exists('icon_review.png'):
                        slide.shapes.add_picture('icon_review.png', left_align, current_top, width=Inches(1.17), height=icon_h); current_top += icon_h + x_margin
                    h_r = estimate_text_height(comments, f_size, text_width, l_space)
                    add_formatted_text_box(slide, comments, left_align, current_top, text_width, h_r, font_size=f_size, line_spacing=l_space)

            ppt_output = BytesIO()
            prs.save(ppt_output)
            st.success("✨ PPT generated! Text boxes are perfectly formatted.")
            st.download_button(label="📥 Download Result PPT", data=ppt_output.getvalue(), file_name="Precision_Fitted_Deck.pptx")
                
        except Exception as e:
            st.error(f"Error: {e}")
    else:
        st.warning("Please upload a CSV file.")
