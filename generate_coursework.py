from docx import Document
from docx.shared import Pt, Cm
from docx.oxml import OxmlElement


def create_coursework():
    doc = Document()
    # Set font settings
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Times New Roman'
    font.size = Pt(14)
    # Set line spacing
    style.paragraph_format.line_spacing = 1.5
    # Set margins
    section = doc.sections[0]
    section.left_margin = Cm(3)
    section.right_margin = Cm(1.5)
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)
    # Title page
    title_page(doc)
    # Table of contents
    table_of_contents(doc)
    # Sections
    introduction(doc)
    chapter_one(doc)
    chapter_two(doc)
    conclusion(doc)
    bibliography(doc)
    appendices(doc)
    # Save document
    doc.save('coursework.docx')


def title_page(doc):
    doc.add_paragraph('Title of Coursework', style='Title').alignment = 1  # center
    doc.add_paragraph('Student Name', style='Normal').alignment = 1  # center
    doc.add_paragraph('University Name', style='Normal').alignment = 1  # center
    doc.add_paragraph('Date', style='Normal').alignment = 1  # center
    doc.add_page_break()


def table_of_contents(doc):
    doc.add_paragraph('Table of Contents', style='Heading1').alignment = 1
    # TOC entries would be created here
    doc.add_page_break()


def introduction(doc):
    doc.add_paragraph('Introduction', style='Heading1')
    doc.add_paragraph('Your introduction text goes here.')
    doc.add_page_break()


def chapter_one(doc):
    doc.add_paragraph('Chapter 1', style='Heading1')
    doc.add_paragraph('Content of chapter one goes here.')
    doc.add_page_break()


def chapter_two(doc):
    doc.add_paragraph('Chapter 2', style='Heading1')
    doc.add_paragraph('Content of chapter two goes here.')
    doc.add_page_break()


def conclusion(doc):
    doc.add_paragraph('Conclusion', style='Heading1')
    doc.add_paragraph('Your conclusion text goes here.')
    doc.add_page_break()


def bibliography(doc):
    doc.add_paragraph('Bibliography', style='Heading1')
    doc.add_paragraph('Your bibliography entries go here.')
    doc.add_page_break()


def appendices(doc):
    doc.add_paragraph('Appendices', style='Heading1')
    doc.add_paragraph('Your appendices go here.')


if __name__ == '__main__':
    create_coursework()