"""
HTML Parser for Rich Text Content

Parses HTML content from Tiptap editor and converts it to python-docx formatting.
Supports: bold, italic, headings, numbered lists, bullet lists, quotes.
"""

from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from typing import Optional, List, Dict, Any


class HTMLParser:
    """Parses HTML and adds formatted content to DOCX document."""

    def __init__(self, document: Document, styles: Optional[Dict[str, Any]] = None):
        """
        Initialize HTML parser.

        Args:
            document: python-docx Document object
            styles: Optional dictionary of style configurations
        """
        self.document = document
        self.styles = styles or {}
        self.list_counters = {}  # Track numbered list counters

    def parse_and_add(self, html_content: str, parent_element=None):
        """
        Parse HTML content and add to document.

        Args:
            html_content: HTML string from Tiptap editor
            parent_element: Optional parent element to add to (default: document)

        Returns:
            None
        """
        if not html_content or not html_content.strip():
            return

        # Parse HTML
        soup = BeautifulSoup(html_content, 'html.parser')

        # Process top-level elements
        for element in soup.children:
            if hasattr(element, 'name'):
                self._process_element(element, parent_element)

    def _process_element(self, element, parent_element=None):
        """Process a single HTML element."""
        if element.name == 'p':
            self._process_paragraph(element, parent_element)
        elif element.name in ['h1', 'h2', 'h3', 'h4', 'h5', 'h6']:
            self._process_heading(element, parent_element)
        elif element.name == 'ul':
            self._process_bullet_list(element, parent_element)
        elif element.name == 'ol':
            self._process_numbered_list(element, parent_element)
        elif element.name == 'blockquote':
            self._process_blockquote(element, parent_element)
        elif element.name == 'table':
            self._process_table(element, parent_element)
        elif element.name == 'div':
            # Process div children
            for child in element.children:
                if hasattr(child, 'name'):
                    self._process_element(child, parent_element)
        elif element.name == 'br':
            # Add line break
            paragraph = self.document.add_paragraph()
        else:
            # Handle other elements as plain paragraphs
            text = element.get_text(strip=True)
            if text:
                self.document.add_paragraph(text)

    def _process_paragraph(self, element, parent_element=None):
        """Process a <p> element."""
        paragraph = self.document.add_paragraph()
        self._add_formatted_text(element, paragraph)

        # Apply paragraph-level formatting
        if 'text-align' in element.get('style', ''):
            align = element.get('style').split('text-align:')[1].split(';')[0].strip()
            if align == 'center':
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            elif align == 'right':
                paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    def _process_heading(self, element, parent_element=None):
        """Process heading elements (h1-h6)."""
        level = int(element.name[1])  # Extract number from h1, h2, etc.
        text = element.get_text(strip=True)

        if not text:
            return

        paragraph = self.document.add_paragraph()
        run = paragraph.add_run(text)

        # Apply heading formatting
        if level == 1:
            run.font.size = Pt(16)
            run.bold = True
        elif level == 2:
            run.font.size = Pt(14)
            run.bold = True
        elif level == 3:
            run.font.size = Pt(13)
            run.bold = True
        else:
            run.font.size = Pt(12)
            run.bold = True

        # Add some space after headings
        paragraph.paragraph_format.space_after = Pt(6)
        paragraph.paragraph_format.space_before = Pt(12)

    def _process_bullet_list(self, element, parent_element=None):
        """Process unordered list (bullet points)."""
        for li in element.find_all('li', recursive=False):
            paragraph = self.document.add_paragraph(style='List Bullet')
            self._add_formatted_text(li, paragraph)

    def _process_numbered_list(self, element, parent_element=None):
        """Process ordered list (numbered)."""
        for li in element.find_all('li', recursive=False):
            paragraph = self.document.add_paragraph(style='List Number')
            self._add_formatted_text(li, paragraph)

    def _process_blockquote(self, element, parent_element=None):
        """Process blockquote element."""
        for child in element.children:
            if hasattr(child, 'name') and child.name == 'p':
                paragraph = self.document.add_paragraph()
                self._add_formatted_text(child, paragraph)

                # Style as quote (indented, italic)
                paragraph.paragraph_format.left_indent = Inches(0.5)
                paragraph.paragraph_format.right_indent = Inches(0.5)

                # Make text italic for quotes
                for run in paragraph.runs:
                    run.italic = True
                    run.font.color.rgb = RGBColor(80, 80, 80)

    def _process_table(self, element, parent_element=None):
        """Process HTML table element."""
        # Count rows and columns
        rows = element.find_all('tr')
        if not rows:
            return

        # Get max columns
        max_cols = max(len(row.find_all(['td', 'th'])) for row in rows)

        # Create table in document
        table = self.document.add_table(rows=len(rows), cols=max_cols)
        table.style = 'Light Grid Accent 1'

        # Fill table data
        for i, row in enumerate(rows):
            cells = row.find_all(['td', 'th'])
            for j, cell in enumerate(cells):
                table_cell = table.rows[i].cells[j]
                # Add cell content
                text = cell.get_text(strip=True)
                table_cell.text = text

                # Bold header cells
                if cell.name == 'th':
                    for paragraph in table_cell.paragraphs:
                        for run in paragraph.runs:
                            run.bold = True

    def _add_formatted_text(self, element, paragraph):
        """
        Add text with inline formatting (bold, italic, etc.) to a paragraph.

        Args:
            element: BeautifulSoup element
            paragraph: python-docx paragraph object
        """
        self._process_inline_elements(element, paragraph)

    def _process_inline_elements(self, element, paragraph, bold=False, italic=False, underline=False):
        """
        Recursively process inline elements and apply formatting.

        Args:
            element: BeautifulSoup element
            paragraph: python-docx paragraph object
            bold: Whether parent element is bold
            italic: Whether parent element is italic
            underline: Whether parent element is underlined
        """
        for item in element.children:
            if isinstance(item, str):
                # Direct text content
                text = item
                if text.strip():  # Only add if not just whitespace
                    run = paragraph.add_run(text)
                    if bold:
                        run.bold = True
                    if italic:
                        run.italic = True
                    if underline:
                        run.underline = True
            elif hasattr(item, 'name'):
                # HTML element
                if item.name == 'strong' or item.name == 'b':
                    self._process_inline_elements(item, paragraph, bold=True, italic=italic, underline=underline)
                elif item.name == 'em' or item.name == 'i':
                    self._process_inline_elements(item, paragraph, bold=bold, italic=True, underline=underline)
                elif item.name == 'u':
                    self._process_inline_elements(item, paragraph, bold=bold, italic=italic, underline=True)
                elif item.name == 'a':
                    # Hyperlink - just add the text for now
                    text = item.get_text()
                    run = paragraph.add_run(text)
                    if bold:
                        run.bold = True
                    if italic:
                        run.italic = True
                    run.font.color.rgb = RGBColor(0, 0, 255)
                    run.underline = True
                elif item.name == 'code':
                    # Code formatting
                    text = item.get_text()
                    run = paragraph.add_run(text)
                    run.font.name = 'Courier New'
                    run.font.size = Pt(10)
                elif item.name == 'br':
                    # Line break within paragraph
                    paragraph.add_run('\n')
                else:
                    # Other elements - process children
                    self._process_inline_elements(item, paragraph, bold=bold, italic=italic, underline=underline)
