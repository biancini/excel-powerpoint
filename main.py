import pandas as pd
from pptx import Presentation
from ppt_engine import duplicate_slide
import os
import re
import math

# Configuration
EXCEL_FILE = "partners_data.xlsx"
TEMPLATE_PPTX = "MSL partners budget 2026.pptx"
OUTPUT_PPTX = "output_presentation.pptx"

def format_value(val):
    """Format value: 30000.0 -> '30.000', Text -> Text"""
    if isinstance(val, (int, float)):
        if math.isnan(val):
            return ""
        # Format with thousands separator
        s = "{:,.0f}".format(val)
        # Switch commas to dots (EU style as per template)
        return s.replace(",", ".")
    return str(val).strip()

def main():
    if not os.path.exists(EXCEL_FILE):
        print(f"Error: {EXCEL_FILE} not found. Please run create_sample_excel.py first or provide your own file.")
        return

    
    if not os.path.exists(TEMPLATE_PPTX):
        print(f"Error: {TEMPLATE_PPTX} not found.")
        return

    print("Loading data...")
    df = pd.read_excel(EXCEL_FILE)
    
    # Ensure columns exist (basic validation)
    required_cols = ["Field", "Field.1"]
    if not all(col in df.columns for col in required_cols):
        print(f"Error: Excel file missing one of required columns: {required_cols}")
        return

    print("Loading template...")
    prs = Presentation(TEMPLATE_PPTX)
    
    # We assume the first slide is the template
    template_slide_index = 0
    # template_slide = prs.slides[template_slide_index] # We don't read it directly, duplicate_slide handles it via index

    # Group data by Partner (Column 'Field')
    partners = df.groupby("Field")

    print(f"Found {len(partners)} partners. Generating slides...")

    for partner_name, items in partners:
        print(f"Processing {partner_name}...")
        
    print(f"Found {len(partners)} partners. Generating slides...")

    for partner_name, items in partners:
        print(f"Processing {partner_name}...")
        
        # 1. Duplicate Template Slide (index 0)
        new_slide = duplicate_slide(prs, template_slide_index)
        
        # 2. Build Replacement Data
        # Map: Key (e.g. PE_1) -> Iterator/List of values [Text, Value1, Value2]
        # We use a stateful iterator because we want to replace the 1st occurrence with Text, 2nd with Value1, etc.
        
        replacement_queues = {}
        
        # Add Partner Name (Common replacement)
        # We treat it as a queue that always returns the name? Or just standard replacement.
        # But our new logic uses queues.
        # A simple infinite iterator for single values is equivalent.
        
        for _, row in items.iterrows():
            key = str(row.get("Field.1", "")).strip()
            if not key or key == "nan":
                continue
            
            # Collect available values
            vals = []
            
            # Checks for Text
            txt = row.get("Text")
            if pd.notna(txt):
                vals.append(format_value(txt))
            
            # Value 1
            v1 = row.get("Value 1")
            if pd.notna(v1):
                vals.append(format_value(v1))
                
            # Value 2
            v2 = row.get("Value 2")
            if pd.notna(v2):
                vals.append(format_value(v2))
                
            if vals:
                replacement_queues[key] = iter(vals)

        # 3. Recursive Replacement with Sequential Logic
        
        def process_shape_sequential(shape):
            # Handle Groups
            if shape.shape_type == 6: # GROUP
                for sub in shape.shapes:
                    process_shape_sequential(sub)
                return

            if not shape.has_text_frame:
                return
            
            # Replacement Logic
            # We iterate paragraphs and runs. 
            # We must be careful not to consume a value if replacements fail? 
            # But re.sub consumes.
            
            # First, Handle Title <<Partner>> (Global replace is fine for this)
            if "<<" in shape.text_frame.text:
                 # Naive replace for <<Partner>>
                 for p in shape.text_frame.paragraphs:
                     for r in p.runs:
                         if "<<" in r.text:
                             r.text = re.sub(r"<<.*?>>", partner_name, r.text)

            # Now handle <Key> tags logic (Sequential)
            for p in shape.text_frame.paragraphs:
                # OPTIMIZATION: Check if paragraph has any tags at all
                if "<" not in p.text:
                    continue

                # PASS 1: Try Run-Level Replacement (Preserves Formatting)
                # We iterate runs and replace complete tags found inside them.
                run_level_replaced = False
                for r in p.runs:
                    if "<" in r.text and ">" in r.text:
                         # Potential match
                         def replacer_run(match):
                            full_tag = match.group(0)
                            inner_key = match.group(1)
                            # Peek or consume? We must consume. 
                            # But if we consume here, we can't consume in pass 2.
                            # Standard logic: First come first served.
                            if inner_key in replacement_queues:
                                try:
                                    return next(replacement_queues[inner_key])
                                except StopIteration:
                                    return ""
                            return full_tag

                         new_run_text = re.sub(r"<([^<>]+)>", replacer_run, r.text)
                         if new_run_text != r.text:
                             r.text = new_run_text
                             run_level_replaced = True

                # PASS 2: Split Tags (Paragraph Level)
                # If we still see tags in p.text, they must be split across runs.
                # We must accept potential formatting loss for these edge cases.
                text = p.text
                if re.search(r"<([^<>]+)>", text):
                    
                    def replacer_p(match):
                        full_tag = match.group(0)
                        inner_key = match.group(1)
                        if inner_key in replacement_queues:
                            try:
                                return next(replacement_queues[inner_key])
                            except StopIteration:
                                return ""
                        return full_tag
                    
                    new_text = re.sub(r"<([^<>]+)>", replacer_p, text)
                    if new_text != text:
                        # Warning: This resets runs and formatting!
                        p.text = new_text

        for shape in new_slide.shapes:
            process_shape_sequential(shape)

    # Remove the original template slide (now at index 0)
    xml_slides = prs.slides._sldIdLst
    slides = list(xml_slides)
    xml_slides.remove(slides[0])

    print(f"Saving to {OUTPUT_PPTX}...")
    prs.save(OUTPUT_PPTX)
    print("Done!")

if __name__ == "__main__":
    main()
