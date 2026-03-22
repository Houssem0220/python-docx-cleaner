import os
import sys
from docx import Document

# Add the src directory to the Python path so we can import docx_cleaner
sys.path.insert(0, os.path.abspath('src'))

from docx_cleaner import clean_document_helper, DocxCleaner

def create_dirty_dummy_doc(filename):
    """
    Creates an example document with artifacts that the cleaner is designed to remove.
    """
    doc = Document()
    doc.add_heading('Example Dirty Document', 0)
    
    p = doc.add_paragraph("Here is a normal paragraph with some runs. ")
    
    # Add consecutive empty runs
    p.add_run("This text is followed by empty runs.")
    p.add_run("") # Empty run 1
    p.add_run(" ") # Empty run 2 (whitespace)
    p.add_run("") # Empty run 3
    
    # Add a bullet-only run
    p.add_run(" And here is a bullet-only run: ")
    p.add_run("•")
    
    doc.save(filename)
    print(f"Created a dummy dirty document: {filename}")

def main():
    input_file = "example_dirty.docx"
    output_file = "example_cleaned.docx"

    # 1. Ensure we have an input file to work with
    if not os.path.exists(input_file):
        create_dirty_dummy_doc(input_file)

    # 2. Load the document
    print(f"Loading '{input_file}'...")
    try:
        doc = Document(input_file)
    except Exception as e:
        print(f"Failed to load document: {e}")
        print("Please ensure you have python-docx installed: pip install python-docx")
        sys.exit(1)

    # 3. Clean the document
    print("Cleaning document artifacts...")
    
    # You can use the helper function:
    clean_document_helper(doc)
    
    # Or explicitly use the class:
    # cleaner = DocxCleaner(doc)
    # cleaner.clean()

    # 4. Save the result
    print(f"Saving cleaned document to '{output_file}'...")
    doc.save(output_file)
    print("Done! You can now comparison the dirty and cleaned documents.")

if __name__ == "__main__":
    main()
