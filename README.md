# Python DOCX Cleaner

`python-docx-cleaner` is a lightweight Python utility that extends the behavior of the excellent [python-docx](https://python-docx.readthedocs.io/) library to help clean up Microsoft Word (`.docx`) documents. Specifically, it focuses on stripping unneeded or unwanted artifacts often left behind by automated modifications or templates.

## Features

- **Remove Successive Empty Runs**: Merges consecutive empty runs (`<w:r>`) leaving only one if needed, or stripping redundant whitespace.
- **Remove Orphaned Runs (No Paragraph)**: Detects and removes runs that exist outside of a paragraph block (`<w:p>`), fixing common malformed document issues.
- **Remove Bullet-Point-Only Runs**: Strips out text runs containing nothing but a single bullet point character (e.g., `•` or `-`).
- **Remove Non-Image Shapes**: Cleans up drawings, text boxes, and legacy vector shapes while preserving actual pictures and images.

## Installation

This is a standalone Python utility. Make sure you have `python-docx` installed first:

```bash
pip install python-docx
```

Then, integrate the `docx_cleaner` module safely in your path.

## Usage

You can use the built-in helper function or explicitly wrap a document with the class.

### 1. Using the Helper Function

```python
import docx
from docx_cleaner import clean_document_helper

# Load your document
doc = docx.Document("path/to/my_document.docx")

# Clean the document
doc = clean_document_helper(doc)

# Save the sanitized version
doc.save("clean_document.docx")
```

### 2. Manual Execution (Object-Oriented)

```python
import docx
from docx_cleaner import DocxCleaner

# Load your document
doc = docx.Document("path/to/my_document.docx")

# Instantiate cleaner
cleaner = DocxCleaner(doc)

# Apply individual steps or run the full pipeline
# cleaner.remove_successive_empty_runs()
# cleaner.remove_runs_without_paragraph()

# Or simply call `.clean()` to run everything
cleaner.clean()

# Save the sanitized version
doc.save("clean_document.docx")
```

## Contributing

Pull requests are welcome. For major changes, please open an issue first to discuss what you would like to change.
