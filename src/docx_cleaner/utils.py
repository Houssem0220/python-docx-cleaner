from docx.oxml.ns import qn

def remove_element(element):
    """Safely removes an OXML element from its parent."""
    parent = element.getparent()
    if parent is not None:
        parent.remove(element)

def is_run_empty(run):
    """
    Checks if a run is virtually empty.
    Empty runs have no text, drawing, or break elements.
    """
    if run.text.strip():
        return False
    
    # Check if run contains drawings, pictures, or breaks which mean it's not empty
    # We use XPath on the underlying lxml element
    elements_that_make_run_not_empty = run._element.xpath(
        './w:drawing | ./w:pict | ./w:br | ./w:object',
        namespaces=run._element.nsmap
    )
    
    if len(elements_that_make_run_not_empty) > 0:
        return False
        
    return True

def is_bullet_only_run(run):
    """
    Checks if a run consists only of a single common bullet point character.
    """
    text = run.text.strip()
    bullet_chars = {
        '•', '·', 'o', '', 'v', '-', '>', '*', '–', '—', '●', '○', '■', '□', '►'
    }
    
    # Also ignore runs that might just be a single bullet character
    if len(text) == 1 and text in bullet_chars:
        return True
    return False
