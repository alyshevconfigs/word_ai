import docx

# Create a new Document
doc = docx.Document()

# Set GOST formatting
# Set margins
section = doc.sections[0]
section.top_margin = docx.shared.Inches(1)
section.bottom_margin = docx.shared.Inches(1)
section.left_margin = docx.shared.Inches(1.5)
section.right_margin = docx.shared.Inches(1.5)

# Set font properties
for paragraph in doc.paragraphs:
    run = paragraph.add_run()
    run.font.name = 'Times New Roman'
    run.font.size = docx.shared.Pt(14)
    run.paragraph_format.line_spacing = docx.shared.Pt(1.5)  # 1.5 line spacing
    run.paragraph_format.paragraph_format.first_line_indent = docx.shared.Inches(0.63)  # First line indent
    run.paragraph_format.paragraph_format.left_indent = docx.shared.Inches(0)  # Left indent

# Save the document
# Note: Do not create any content pages
# You can call this function to save an empty document if needed.
# doc.save('document.docx')