"""
Document Styling and Formatting

Provides professional styling for treatment plan documents including
colors, fonts, spacing, and layout configurations.
"""

from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from typing import Dict, Any, Optional


class DocumentStyler:
    """Manages document styling and formatting."""

    def __init__(self, document: Document, theme: Optional[Dict[str, str]] = None):
        """
        Initialize document styler.

        Args:
            document: python-docx Document object
            theme: Optional theme configuration with colors
        """
        self.document = document
        self.theme = theme or self._default_theme()

    def _default_theme(self) -> Dict[str, str]:
        """Return default theme configuration."""
        return {
            'primary_color': '#2c3e50',
            'secondary_color': '#34495e',
            'accent_color': '#3498db',
            'header_bg': '#34495e',
            'table_header_bg': '#34495e',
            'table_alt_row_bg': '#f8f9fa'
        }

    def setup_document_settings(self, fonts: Optional[Dict[str, str]] = None):
        """
        Configure document-wide settings.

        Args:
            fonts: Optional font configuration
        """
        # Set up sections
        section = self.document.sections[0]

        # Margins - professional 1 inch margins
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)

        # Default font configuration
        font_config = fonts or {
            'heading': 'Calibri',
            'body': 'Calibri',
            'heading_size': '14pt',
            'body_size': '11pt'
        }

        # Apply default styles to document
        style = self.document.styles['Normal']
        font = style.font
        font.name = font_config.get('body', 'Calibri')
        font.size = self._parse_font_size(font_config.get('body_size', '11pt'))

    def _parse_font_size(self, size_str: str) -> Pt:
        """Parse font size string like '11pt' to Pt object."""
        size = int(size_str.replace('pt', ''))
        return Pt(size)

    def add_title_page(self, title: str, subtitle: str, metadata: Dict[str, Any]):
        """
        Add a professional title page.

        Args:
            title: Document title
            subtitle: Document subtitle
            metadata: Dictionary with plan metadata (client_name, etc.)
        """
        # Title
        title_para = self.document.add_paragraph()
        title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        title_run = title_para.add_run(title)
        title_run.font.size = Pt(20)
        title_run.font.bold = True
        title_run.font.color.rgb = self._hex_to_rgb(self.theme['primary_color'])

        # Subtitle
        subtitle_para = self.document.add_paragraph()
        subtitle_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        subtitle_run = subtitle_para.add_run(subtitle)
        subtitle_run.font.size = Pt(14)
        subtitle_run.font.color.rgb = self._hex_to_rgb(self.theme['secondary_color'])

        # Add spacing
        self.document.add_paragraph()

        # Add metadata in a clean format
        if metadata.get('client_name'):
            self._add_metadata_row('Client Name:', metadata['client_name'])
        if metadata.get('client_dob'):
            self._add_metadata_row('Date of Birth:', metadata['client_dob'])
        if metadata.get('client_id'):
            self._add_metadata_row('Client ID:', metadata['client_id'])
        if metadata.get('insurance_provider'):
            self._add_metadata_row('Insurance Provider:', metadata['insurance_provider'])
        if metadata.get('bcba_provider'):
            self._add_metadata_row('BCBA Provider:', metadata['bcba_provider'])
        if metadata.get('effective_date'):
            self._add_metadata_row('Effective Date:', metadata['effective_date'])
        if metadata.get('expiration_date'):
            self._add_metadata_row('Expiration Date:', metadata['expiration_date'])

        # Add page break after title page
        self.document.add_page_break()

    def _add_metadata_row(self, label: str, value: str):
        """Add a metadata row with label and value."""
        para = self.document.add_paragraph()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER

        label_run = para.add_run(f"{label} ")
        label_run.font.bold = True
        label_run.font.size = Pt(11)

        value_run = para.add_run(value)
        value_run.font.size = Pt(11)

    def add_section_header(self, section_name: str):
        """
        Add a styled section header.

        Args:
            section_name: Name of the section
        """
        # Add some spacing before section
        self.document.add_paragraph()

        para = self.document.add_paragraph()
        run = para.add_run(section_name)

        # Style the section header
        run.font.size = Pt(14)
        run.font.bold = True
        run.font.color.rgb = self._hex_to_rgb(self.theme['primary_color'])

        # Add bottom border to section header
        self._add_paragraph_border(para, bottom=True, color=self.theme['accent_color'])

        # Add spacing after header
        para.paragraph_format.space_after = Pt(6)
        para.paragraph_format.space_before = Pt(12)

    def add_field_label(self, label: str):
        """
        Add a field label.

        Args:
            label: Field label text
        """
        para = self.document.add_paragraph()
        run = para.add_run(label)
        run.font.bold = True
        run.font.size = Pt(11)
        para.paragraph_format.space_before = Pt(6)
        para.paragraph_format.space_after = Pt(2)

    def create_styled_table(self, rows: int, cols: int, has_header: bool = True) -> Any:
        """
        Create a professionally styled table.

        Args:
            rows: Number of rows
            cols: Number of columns
            has_header: Whether first row is a header

        Returns:
            Table object
        """
        table = self.document.add_table(rows=rows, cols=cols)
        table.style = 'Light Grid Accent 1'

        # Apply custom styling to header row
        if has_header and rows > 0:
            header_cells = table.rows[0].cells
            for cell in header_cells:
                # Set background color for header
                self._set_cell_background(cell, self.theme['table_header_bg'])

                # Make header text bold and white
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.font.bold = True
                        run.font.color.rgb = RGBColor(255, 255, 255)

        # Add alternating row colors
        for i, row in enumerate(table.rows):
            if i > 0 and i % 2 == 0:  # Skip header, alternate from row 1
                for cell in row.cells:
                    self._set_cell_background(cell, self.theme['table_alt_row_bg'])

        return table

    def _set_cell_background(self, cell, color_hex: str):
        """Set background color for a table cell."""
        shading_elm = OxmlElement('w:shd')
        shading_elm.set(qn('w:fill'), color_hex.replace('#', ''))
        cell._element.get_or_add_tcPr().append(shading_elm)

    def _add_paragraph_border(self, paragraph, top=False, bottom=False, left=False, right=False, color='#000000'):
        """Add border to paragraph."""
        p = paragraph._element
        pPr = p.get_or_add_pPr()
        pBdr = OxmlElement('w:pBdr')

        def add_border(border_name):
            border = OxmlElement(f'w:{border_name}')
            border.set(qn('w:val'), 'single')
            border.set(qn('w:sz'), '12')  # Border size
            border.set(qn('w:space'), '1')
            border.set(qn('w:color'), color.replace('#', ''))
            pBdr.append(border)

        if top:
            add_border('top')
        if bottom:
            add_border('bottom')
        if left:
            add_border('left')
        if right:
            add_border('right')

        pPr.append(pBdr)

    def _hex_to_rgb(self, hex_color: str) -> RGBColor:
        """
        Convert hex color to RGBColor.

        Args:
            hex_color: Hex color string like '#2c3e50'

        Returns:
            RGBColor object
        """
        hex_color = hex_color.lstrip('#')
        return RGBColor(
            int(hex_color[0:2], 16),
            int(hex_color[2:4], 16),
            int(hex_color[4:6], 16)
        )

    def add_footer(self, text: str):
        """
        Add footer to document.

        Args:
            text: Footer text
        """
        section = self.document.sections[0]
        footer = section.footer
        footer_para = footer.paragraphs[0]
        footer_para.text = text
        footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in footer_para.runs:
            run.font.size = Pt(9)
            run.font.color.rgb = RGBColor(128, 128, 128)
