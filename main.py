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

            # Step 1: Detect and remove paragraphs with missing data
            paragraphs_to_delete = []
            if hasattr(shape, "text_frame"):
                for p in shape.text_frame.paragraphs:
                    if "<" not in p.text:
                        continue
                        
                    # Check all tags in this paragraph
                    tags_in_p = re.findall(r"<([^<>]+)>", p.text)
                    for inner_key in tags_in_p:
                        # If a tag is missing from our queues, treat line as invalid
                        if inner_key not in replacement_queues:
                            paragraphs_to_delete.append(p)
                            break # Kill the line
            
                # Execute deletion 
                for p in paragraphs_to_delete:
                    p_element = p._element # explicit _element
                    parent = p_element.getparent()
                    if parent is not None:
                        parent.remove(p_element)

            for p in shape.text_frame.paragraphs:
                # OPTIMIZATION: Check if paragraph has any tags
                if "<" not in p.text:
                    continue

                # Build full text and map indices to runs
                # run_map: list of (start_index, end_index, run_object)
                full_text = ""
                run_map = []
                current_idx = 0
                for r in p.runs:
                    r_len = len(r.text)
                    run_map.append((current_idx, current_idx + r_len, r))
                    full_text += r.text
                    current_idx += r_len

                # Find all matches in the consolidated text
                matches = []
                for match in re.finditer(r"<([^<>]+)>", full_text):
                    key = match.group(0)
                    inner_key = match.group(1)
                    
                    if inner_key in replacement_queues:
                        try:
                            val = next(replacement_queues[inner_key])
                        except StopIteration:
                            val = "" # Queue exhausted
                    else:
                        # Change: If key not in Excel, remove the placeholder
                        val = "" 
                    
                    matches.append((match.start(), match.end(), val))

                # Apply replacements in REVERSE order to maintain valid indices
                for start, end, val in reversed(matches):
                    # Find affected runs
                    # We need to distribute 'val' into the runs, 
                    # and remove the original text 'key' from them.
                    
                    # Strategy: Put 'val' in the START run of the match.
                    # Clear the text of the match from subsequent runs.
                    # This preserves the formatting of the START run for the inserted value.
                    
                    processed = False
                    
                    for r_start_idx, r_end_idx, r in run_map:
                        # Check intersection
                        # Match: [start, end)
                        # Run: [r_start_idx, r_end_idx)
                        
                        intersect_start = max(start, r_start_idx)
                        intersect_end = min(end, r_end_idx)
                        
                        if intersect_start < intersect_end:
                            # This run covers part of the match
                            
                            # Calculate local indices within run
                            local_start = intersect_start - r_start_idx
                            local_end = intersect_end - r_start_idx
                            
                            old_text = r.text
                            # If this is the FIRST run of the match (start lies in it), insert val
                            # Actually, we can just replace the intersection part.
                            # But if match spans multiple runs, we only want to insert VAL once.
                            
                            prefix = old_text[:local_start]
                            suffix = old_text[local_end:]
                            
                            if start >= r_start_idx and start < r_end_idx:
                                # This is the start run
                                r.text = prefix + str(val) + suffix
                            else:
                                # This is a subsequent run (middle or end)
                                # Just remove the matched portion
                                r.text = prefix + suffix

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
