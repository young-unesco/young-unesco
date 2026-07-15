# 1. Install required libraries
!pip install python-pptx pandas

import pandas as pd
from pptx import Presentation
from pptx.util import Inches, Pt
import copy
import os

# 2. Load the data and handle missing values
try:
    df = pd.read_csv('data.csv')
    df = df.fillna('')
    print("✅ CSV data loaded and cleaned successfully.")
except:
    print("❌ Critical Error: 'data.csv' file not found.")

prs = Presentation('template.pptx')
source_slide = prs.slides[0]

# Keys for the static top section of the slide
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

def add_formatted_text_box(slide, text, left, top, width, height, font_size=11):
    """Helper function to dynamically add a text box with proper word wrapping and styling."""
    tx_box = slide.shapes.add_textbox(left, top, width, height)
    tf = tx_box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = str(text)
    p.font.size = Pt(font_size)
    p.font.name = 'Arial'
    return tx_box

# 3. Start the slide generation loop
print("🚀 Launching the dynamic layout generation engine...")

# --- Global Layout Configuration ---
x_margin = Inches(0.15)     # Base margin 'x' (Adjust this to change all spacing proportionally)
left_align = Inches(0.5)    # Left margin alignment for all elements
text_width = Inches(9.0)    # Maximum available width for text content

# --- Icon Size Configuration ---
# Set widths for each icon; height auto-scales proportionally to prevent distortion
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
    
    # Initialize starting Y-coordinate right below the top header section
    current_top = Inches(1.8) 

    # --- PART 1: Presenters Session ---
    # Process and assemble presenter data strings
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

    # Insert Presenters Icon
    if os.path.exists('icon_presenters.png'):
        pic1 = new_slide.shapes.add_picture('icon_presenters.png', left_align, current_top, width=presenters_width)
        current_top += pic1.height + x_margin  # Move down by icon height + 'x' margin
    else:
        current_top += x_margin

    # Insert Presenter Text Box
    est_height_p = Inches(0.4)
    add_formatted_text_box(new_slide, final_presenters, left_align, current_top, text_width, est_height_p, font_size=10)
    current_top += est_height_p + (4 * x_margin)  # Move down by text height + '4x' margin


    # --- PART 2: Project Description Session ---
    # Insert Project Description Icon
    if os.path.exists('icon_description.png'):
        pic2 = new_slide.shapes.add_picture('icon_description.png', left_align, current_top, width=description_width)
        current_top += pic2.height + x_margin  # Move down by icon height + 'x' margin
    else:
        current_top += x_margin

    # Insert Project Description Paragraph Text
    est_height_d = Inches(2.2)  # Generous height allocated for dynamic paragraphs
    add_formatted_text_box(new_slide, row.get('description', ''), left_align, current_top, text_width, est_height_d, font_size=11)
    current_top += est_height_d + (4 * x_margin)  # Move down by text height + '4x' margin


    # --- PART 3: Review Evaluation Session ---
    # Insert Review Evaluation Icon
    if os.path.exists('icon_review.png'):
        pic3 = new_slide.shapes.add_picture('icon_review.png', left_align, current_top, width=review_width)
        current_top += pic3.height + x_margin  # Move down by icon height + 'x' margin
    else:
        current_top += x_margin

    # Insert Review Evaluation Text
    est_height_r = Inches(1.5)
    add_formatted_text_box(new_slide, row.get('comments', ''), left_align, current_top, text_width, est_height_r, font_size=11)

# 4. Remove the first master template slide and save the final file
rId = prs.slides._sldIdLst[0].rId
prs.part.drop_rel(rId)
del prs.slides._sldIdLst[0]

prs.save('final_dynamic_output.pptx')
print("✨ [SUCCESS] Your dynamic presentation file 'final_dynamic_output.pptx' has been created successfully!")