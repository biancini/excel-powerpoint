from pptx import Presentation

def inspect_template(filename):
    prs = Presentation(filename)
    slide = prs.slides[0]
    
    print(f"--- Inspecting Slide 0 of {filename} ---")
    
    def inspect_cw_shape(shape, indent=0):
        prefix = "  " * indent
        print(f"{prefix}Shape Type: {shape.shape_type} | Name: {shape.name}")
        
        if shape.has_text_frame:
            for i, p in enumerate(shape.text_frame.paragraphs):
                print(f"{prefix}  P{i}: '{p.text}'")
                for j, r in enumerate(p.runs):
                    print(f"{prefix}    Run {j}: '{r.text}'")
                    
        # Recurse if Group
        if shape.shape_type == 6: # MSO_SHAPE_TYPE.GROUP
            print(f"{prefix}  (Group contains {len(shape.shapes)} shapes)")
            for subshape in shape.shapes:
                inspect_cw_shape(subshape, indent + 1)

    for shape in slide.shapes:
        inspect_cw_shape(shape)

if __name__ == "__main__":
    inspect_template("output_presentation.pptx")
