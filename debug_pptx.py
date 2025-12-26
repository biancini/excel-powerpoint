import inspect
from pptx.opc.package import _Relationship, Part
# _Relationships might be strictly internal to package instance, let's try finding it dynamically
from pptx import Presentation

def debug():
    prs = Presentation()
    rels = prs.part.rels
    print(f"Rels type: {type(rels)}")
    
    print("Inspecting _add_relationship signature:")
    try:
        # It's an instance method
        sig = inspect.signature(rels._add_relationship)
        print(sig)
    except Exception as e:
        print(f"Error inspecting _add_relationship: {e}")
        # Try finding it on class
        try:
             print(inspect.signature(rels.__class__._add_relationship))
        except:
             pass

    
    print("\nInspecting Relationship target_ref source:")
    try:
        # Create a dummy relationship to check class
        # Accessing the class of a relationship
        if rels:
            rel = list(rels.items())[0][1]
            print(inspect.getsource(rel.__class__.target_ref))
        else:
             # Try to import _Relationship
             from pptx.opc.package import _Relationship
             print(inspect.getsource(_Relationship.target_ref))
    except Exception as e:
        print(e)

if __name__ == "__main__":
    debug()
