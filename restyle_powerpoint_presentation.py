
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.util import Pt
from pptx.util import Inches
from pptx.enum.shapes import MSO_SHAPE

original_file_name="Trainee Orientation-Presentation"

def update_fonts_and_formatting(slide,slide_number):
    changed_to_bebas=False
    print(f"Editing Slide {slide_number} {changed_to_bebas}")

    shapes=slide.shapes
    sorted_shapes=sorted(slide.shapes,key=lambda shape:shape.top)
    
    for shape,shape_number in zip(sorted_shapes,range(len(shapes))):
        if not shape.has_text_frame:
            continue
        text_frame = shape.text_frame

        for paragraph,paragraph_number in zip(text_frame.paragraphs,range(len(text_frame.paragraphs))):
            if len(paragraph.text)>1:
                print(f"* {paragraph.text}")

                #Only change the first place with text in the slide to Bebas
                if not changed_to_bebas:
                    paragraph.font.name = 'Bebas Neue Pro'  # Set font name
                    paragraph.font.color.rgb=RGBColor(0, 149, 199)
                    changed_to_bebas=True
                else:
                    paragraph.font.name='Titillium'

def add_bottom_rectangle(slide):
    shapes = slide.shapes
    # Define position and size in inches
    left = Inches(0)
    top = Inches(7)
    width = Inches(13.33)
    height = Inches(0.5)

    # Add a rounded rectangle shape
    shape = shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(0, 149, 199)


def main():
    prs = Presentation(f'{original_file_name}.pptx')
    for slide,slide_number in zip(prs.slides,range(len(prs.slides))):
        update_fonts_and_formatting(slide,slide_number)
        add_bottom_rectangle(slide)

        
        print()

    print("Presentation Updated")
    prs.save(f'{original_file_name} Updated.pptx')

if __name__=="__main__":
    main()