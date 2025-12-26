import copy
import re
from pptx.oxml import parse_xml

def duplicate_slide(pres, index):
    """
    Duplicate the slide at the specified index.
    
    Args:
        pres (Presentation): The presentation object.
        index (int): The 0-based index of the slide to duplicate.
        
    Returns:
        Slide: The newly created slide.
    """
    source = pres.slides[index]
    dest = pres.slides.add_slide(source.slide_layout)

    # Remove all default shapes from the new slide (since we'll copy them over)
    for shp in list(dest.shapes):
        dest.shapes._spTree.remove(shp._element)

    # Copy each shape from source to dest
    # This copies the XML elements which define the shapes.
    # These elements still point to the old rIds (e.g. for images).
    for shape in source.shapes:
        new_el = copy.deepcopy(shape._element)
        dest.shapes._spTree.insert_element_before(new_el, 'p:extLst')

    # Copy relationship parts (images, hyperlinks, etc.)
    # identifying mappings from old rId to new rId
    rels_mapping = {}
    
    # The new slide already has a slideLayout relationship (created by add_slide).
    # We must find its rId in the target and map the source's slideLayout rId to it.
    target_layout_rid = None
    if hasattr(dest.part, 'rels'):
        for rel in dest.part.rels.values():
            if "slideLayout" in rel.reltype:
                target_layout_rid = rel.rId
                break
    
    for key, value in source.part.rels.items():
        # Handle slideLayout: Map source rId to existing target rId
        if "slideLayout" in value.reltype:
            if target_layout_rid:
                rels_mapping[value.rId] = target_layout_rid
            continue

        # Skip notesSlide and slideLayout relationships (handled by add_slide)
        if "notesSlide" in value.reltype: # separate check since we handled slideLayout above
            continue
            
        target = value._target
        is_external = value.is_external
        old_rId = value.rId
        
        try:
            # _add_relationship(reltype, target, is_external) returns the new rId
            # We do NOT pass the old rId because the method (likely) doesn't accept it.
            if hasattr(dest.part.rels, '_add_relationship'):
                new_rId = dest.part.rels._add_relationship(value.reltype, target, is_external)
            elif hasattr(dest.part.rels, 'add_relationship'):
                # fallback for older API
                new_rId = dest.part.rels.add_relationship(value.reltype, target, value.rId) # Assumption
            
            # If we couldn't get the new ID or it void, skip
            if new_rId and new_rId != old_rId:
                rels_mapping[old_rId] = new_rId
                
        except (ValueError, TypeError) as e:
            # Logging error but continuing
            print(f"Warning: Failed to copy relationship {old_rId}: {e}")
            pass

    # If we have remapped IDs, we need to update the slide XML
    if rels_mapping:
        xml = dest.shapes._spTree.xml # This is bytes or str depending on lxml version
        if isinstance(xml, bytes):
            xml = xml.decode('utf-8')
            
        for old_id, new_id in rels_mapping.items():
            # Replace rId in attribute values.
            # We use regex to ensure we match full ID inside quotes
            # Pattern: ="old_id"
            # Note: rId could be used in 'id', 'embed', 'link' attributes.
            # We target the value inside quotes.
            pattern = f'="{old_id}"'
            replacement = f'="{new_id}"'
            xml = xml.replace(pattern, replacement)
        
        # Parse back to element
        # We need to replace the whole spTree of the dest or better the whole slide element?
        # dest.shapes._spTree is valid, but let's be careful.
        # The safer way is to replace the element in the slide.
        # But dest.shapes._spTree IS the element <p:spTree>. 
        # So we can just re-parse it.
        new_element = parse_xml(xml)
        
        # Replace the element in the parent or just update content?
        # The easiest is to swap the element object in the python wrapper?
        # No, dest.shapes holds reference to _spTree.
        # We should modify the existing _spTree in place? No.
        # Python-pptx wrapper looks up _element. 
        # If we can swap dest.shapes._spTree with new_element it might work.
        # But `dest` (Slide) has `_element` -> `p:sld` -> `p:cSld` -> `p:spTree`.
        
        # A safer bet: 
        # Update the slide element XML directly.
        slide_xml = dest._element.xml
        if isinstance(slide_xml, bytes):
            slide_xml = slide_xml.decode('utf-8')
            
        for old_id, new_id in rels_mapping.items():
             pattern = f'="{old_id}"'
             replacement = f'="{new_id}"'
             slide_xml = slide_xml.replace(pattern, replacement)
             
        new_slide_element = parse_xml(slide_xml)
        dest._element = new_slide_element

    return dest

def replace_text_in_shape(shape, replacements):
    """
    Replace text in a shape based on the replacements dictionary.
    Handles Groups recursively.
    Handles split runs by falling back to paragraph.text replacement if needed.
    """
    # 1. Handle Groups
    if shape.shape_type == 6: # MSO_SHAPE_TYPE.GROUP
        for subshape in shape.shapes:
            replace_text_in_shape(subshape, replacements)
        return

    # 2. Handle Text Frames
    if not shape.has_text_frame:
        return

    text_frame = shape.text_frame

    for paragraph in text_frame.paragraphs:
        # Check if any replacement key is in the full paragraph text
        # This handles cases where the key is split across runs (e.g. "<<Part" + "ner>>")
        full_text = paragraph.text
        modified = False
        
        # We first check if we can do run-based replacement (preserves formatting better)
        # But if a key is present in full_text and NOT in any single run, we must use paragraph replacement
        
        # Optimization: Apply all replacements to full_text first
        new_full_text = full_text
        for key, value in replacements.items():
            if key in new_full_text:
                new_full_text = new_full_text.replace(key, str(value))
        
        if new_full_text != full_text:
            # Now we decide how to apply it
            # Strategy: Try run replacement first.
            
            run_replaced = False
            for run in paragraph.runs:
                for key, value in replacements.items():
                    if key in run.text:
                        run.text = run.text.replace(key, str(value))
                        run_replaced = True
            
            # Re-check if we missed anything (split runs)
            current_text = "".join(r.text for r in paragraph.runs)
            # If current_text still has keys that should be replaced, or doesn't match new_full_text
            # It means we had split runs.
            
            # Simple check: if paragraph still contains a key, force replace
            needs_force_replace = any(key in current_text for key in replacements)
            
            if needs_force_replace:
                # Force replace: This resets formatting to the paragraph style (or first run style usually)
                # But it's better than not replacing.
                # To preserve SOME formatting, we can keep the first run and clear others?
                # python-pptx `paragraph.text = ...` retains the formatting of the first run for the whole text usually.
                paragraph.text = new_full_text
