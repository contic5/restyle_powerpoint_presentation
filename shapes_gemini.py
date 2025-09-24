from pptx import Presentation
from pptx.util import Inches
from pptx.enum.shapes import MSO_SHAPE

# Create a new presentation or open an existing one
prs = Presentation()
slide_layout = prs.slide_layouts[5]  # Choose a blank slide layout
slide = prs.slides.add_slide(slide_layout)

shapes = slide.shapes

# Define position and size in inches
left = Inches(1.0)
top = Inches(1.0)
width = Inches(3.0)
height = Inches(2.0)

# Add a rounded rectangle shape
shape = shapes.add_shape(
    MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height
)

# You can also add text to the shape
text_frame = shape.text_frame
text_frame.text = "Hello, python-pptx!"

# Save the presentation
prs.save("presentation_with_shape.pptx")