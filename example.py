
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.util import Pt

original_file_name="Trainee Orientation-Presentation"

def main():
    prs = Presentation(f'{original_file_name}.pptx')
    for slide,slide_number in zip(prs.slides,range(len(prs.slides))):
        print(f"Editing Slide {slide_number}")
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            text_frame = shape.text_frame

            for paragraph,paragraph_number in zip(text_frame.paragraphs,len(text_frame.paragraphs)):
                print(f"* {paragraph.text}")
                paragraph.font.name = 'Bebas Neue Pro'  # Set font name
                paragraph.font.color.rgb=RGBColor(0, 149, 199)
                paragraph.font.size = Pt(24)   # Set font size
                paragraph.font.bold = True     # Set bold
                paragraph.font.italic = False  # Set italic
        print()

    print("Presentation Updated")
    prs.save(f'{original_file_name} Updated.pptx')

if __name__=="__main__":
    main()