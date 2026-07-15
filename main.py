def estimate_text_height(text, font_size_pt, width_emu):
    """(초정밀 튜닝) 거품 여백을 빼고 Inter 폰트 8.5pt에 맞춰 텍스트 상자 높이를 타이트하게 계산합니다."""
    if not text: return Inches(0.01)
    
    width_inches = width_emu / 914400 
    width_pt = width_inches * 72 
    
    # Inter 폰트의 평균 글자 폭 비율을 정밀하게 조정 (기존 0.45 -> 0.48)
    avg_char_width_pt = font_size_pt * 0.48 
    chars_per_line = max(1, int(width_pt / avg_char_width_pt))
    
    total_lines = 0
    for paragraph in str(text).split('\n'):
        paragraph = paragraph.strip()
        if len(paragraph) == 0:
            total_lines += 1
        else:
            total_lines += math.ceil(len(paragraph) / chars_per_line)
            
    # 줄간격 1.15배 적용 및 기존의 거대한(+0.3인치) 안전 여백 삭제 (0.05로 최소화)
    height_inches = (total_lines * font_size_pt * 1.15) / 72
    return Inches(height_inches) + Inches(0.05) 

def add_formatted_text_box(slide, text, left, top, width, height, font_name='Inter', font_size=8.5):
    """Creates a text box with zero margins and zero paragraph spacing."""
    tx_box = slide.shapes.add_textbox(left, top, width, height)
    tf = tx_box.text_frame
    tf.word_wrap = True
    
    tf.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT
    
    tf.margin_top = Inches(0)
    tf.margin_bottom = Inches(0)
    tf.margin_left = Inches(0)
    tf.margin_right = Inches(0)
    
    p = tf.paragraphs[0]
    p.text = str(text)
    
    # 파워포인트가 몰래 집어넣는 문단 아래쪽 여백(Space After)을 강제로 0으로 삭제
    p.space_after = Pt(0)
    p.space_before = Pt(0)
    
    for run in p.runs:
        run.font.name = font_name
        run.font.size = Pt(font_size)
    return tx_box
