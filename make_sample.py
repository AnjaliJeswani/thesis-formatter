# Helper script to generate a test docx file on disk
import io
from thesis_formatter import create_sample_thesis_document

with open("test_sample.docx", "wb") as f:
    f.write(create_sample_thesis_document())
print("Created test_sample.docx successfully!")
