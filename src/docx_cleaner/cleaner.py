from docx.document import Document
from .utils import (
    remove_element,
    is_run_empty,
    is_bullet_only_run
)

class DocxCleaner:
    """
    A utility class to clean and strip unwanted artifacts from a docx.Document object.
    It directly modifies the document's underlying XML to safely remove elements.
    """
    def __init__(self, document: Document):
        self.document = document

    def clean(self):
        """
        Executes the entire cleaning pipeline.
        Returns the modified document.
        """
        self.remove_successive_empty_runs()
        self.remove_runs_without_paragraph()
        self.remove_bullet_point_only_runs()
        self.remove_non_image_shapes()
        self.remove_empty_paragraphs()
        return self.document

    def remove_successive_empty_runs(self):
        """
        Iterates over all paragraphs and removes successive (consecutive) 
        empty runs, leaving at most one empty run if needed, or removing 
        subsequent trailing empty runs entirely.
        """
        for paragraph in self.document.paragraphs:
            previous_was_empty = False
            runs_to_remove = []
            
            for run in paragraph.runs:
                if is_run_empty(run):
                    if previous_was_empty:
                        runs_to_remove.append(run)
                    else:
                        previous_was_empty = True
                else:
                    previous_was_empty = False
                    
            for run_to_remove in runs_to_remove:
                remove_element(run_to_remove._element)

    def remove_runs_without_paragraph(self):
        """
        In standard DOCX, <w:r> must exist inside <w:p>.
        If any raw runs exist directly in the body XML (malformed document),
        this function removes them.
        """
        body = self.document._body._element
        # Find any <w:r> that is a direct child of the <body> and not in a <w:p>
        orphaned_runs = body.xpath('./w:r')
        for orphan in orphaned_runs:
            remove_element(orphan)

    def remove_bullet_point_only_runs(self):
        """
        Removes runs that contain nothing but a single string representing a bullet point.
        """
        for paragraph in self.document.paragraphs:
            runs_to_remove = []
            for run in paragraph.runs:
                # If it's a bullet run and has no other meaningful content (e.g. no drawing inside)
                if is_bullet_only_run(run) and len(run._element.xpath('./w:drawing | ./w:pict')) == 0:
                    runs_to_remove.append(run)
            
            for run_to_remove in runs_to_remove:
                remove_element(run_to_remove._element)

    def remove_non_image_shapes(self):
        """
        Scans the document for drawing/shape elements.
        If a shape lacks an actual picture inside (e.g., text boxes, SmartArt, basic shapes),
        it is removed.
        """
        body = self.document._body._element
        
        # Searching for <w:drawing> (modern shapes) and <w:pict> / <v:shape> (legacy shapes)
        drawings = body.xpath('.//w:drawing | .//w:pict | .//*[local-name()="shape"]')
        
        for drawing in drawings:
            # Check for standard picture formats
            has_pic = len(drawing.xpath('.//*[local-name()="pic"]')) > 0
            has_vml_imagedata = len(drawing.xpath('.//*[local-name()="imagedata"]')) > 0
            
            # If the drawing or shape doesn't contain actual image data, it's a non-image shape
            if not has_pic and not has_vml_imagedata:
                remove_element(drawing)

    def remove_empty_paragraphs(self):
        """
        Removes paragraphs that are entirely empty (e.g. empty line breaks or empty bullet points),
        ensuring we don't accidentally remove paragraphs that contain images/drawings.
        """
        import re
        for paragraph in self.document.paragraphs:
            # Clean up the text of whitespace & non-breaking spaces
            text = paragraph.text.strip(' \t\n\r\x0b\x0c\xa0')
            
            # If there's no textual content and no drawing/pictures, it's safe to drop
            if not text:
                has_drawings = len(paragraph._element.xpath('.//w:drawing | .//w:pict | .//*[local-name()="shape"]')) > 0
                if not has_drawings:
                    remove_element(paragraph._element)

def clean_document_helper(doc: Document) -> Document:
    """
    Helper function to clean a given docx Document instance.
    """
    cleaner = DocxCleaner(doc)
    return cleaner.clean()
