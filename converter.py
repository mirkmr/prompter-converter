import os
from docx import Document
from pptx import Presentation
from pptx.util import Pt, Inches
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

def create_presentation_from_docx(docx_file, output_file):
    """
    Reads a docx file (path or file-like object) and creates a PPTX.
    - Respects manual line breaks in docx.
    - Uses blank lines (empty paragraphs) as slide separators.
    """
    doc = Document(docx_file)
    prs = Presentation()
    blank_slide_layout = prs.slide_layouts[6]
    
    # Constants
    FONT_NAME = '맑은 고딕'
    FONT_SIZE = Pt(20)
    LINE_SPACING = 1.5
    
    slides_content = []
    current_slide_lines = []
    
    for para in doc.paragraphs:
        text = para.text.strip()
        
        if text:
            # Non-empty line: add to current slide
            current_slide_lines.append(text)
        else:
            # Empty line: signals a slide break
            # Only if we have content in the current slide
            if current_slide_lines:
                slides_content.append(current_slide_lines)
                current_slide_lines = []
    
    # Add the last slide if there is content
    if current_slide_lines:
        slides_content.append(current_slide_lines)
        
    # Generate PPTX
    for slide_lines in slides_content:
        slide = prs.slides.add_slide(blank_slide_layout)
        left = Inches(0.5)
        top = Inches(0.5)
        width = Inches(9)
        height = Inches(6.5)
        
        txBox = slide.shapes.add_textbox(left, top, width, height)
        tf = txBox.text_frame
        tf.word_wrap = True
        
        slide_text = "\n".join(slide_lines)
        p = tf.paragraphs[0]
        p.text = slide_text
        p.font.name = FONT_NAME
        p.font.size = FONT_SIZE
        p.font.bold = True 
        p.alignment = PP_ALIGN.CENTER
        p.line_spacing = LINE_SPACING
        
        if p.runs:
            p.runs[0].font.name = FONT_NAME
            p.runs[0].font.size = FONT_SIZE
            p.runs[0].font.bold = True
            
    prs.save(output_file)
    return output_file

if __name__ == "__main__":
    pass
