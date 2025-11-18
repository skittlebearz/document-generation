"""
Treatment Plan Document Generator

Main module for generating professional DOCX documents from treatment plan data.
Handles section iteration, field processing, and document composition.
"""

from docx import Document
from docx.shared import Pt, Inches
from typing import Dict, Any, List, Optional
import json
from datetime import datetime

from .html_parser import HTMLParser
from .styles import DocumentStyler


class TreatmentPlanGenerator:
    """Generates professional DOCX documents from treatment plan data."""

    def __init__(self, request_data: Dict[str, Any]):
        """
        Initialize generator with request data.

        Args:
            request_data: Dictionary containing treatment plan data and config
                Expected keys:
                - plan_name: Name of the treatment plan
                - client_name: Client's full name
                - client_dob: Client's date of birth
                - client_id: Client ID
                - insurance_provider: Insurance provider name
                - bcba_provider: BCBA provider name
                - effective_date: Plan effective date
                - expiration_date: Plan expiration date
                - document_config: Document styling configuration
                - sections: List of sections with content (optional)
                - plan_data: Dictionary of section data keyed by section name (optional)
                - template_structure: Template definition with sections and fields (optional)
        """
        self.request_data = request_data
        self.document = Document()
        self.config = request_data.get('document_config', {})
        self.styler = DocumentStyler(
            self.document,
            theme=self.config.get('theme', {})
        )
        self.html_parser = HTMLParser(self.document)

    def generate(self) -> Document:
        """
        Generate the DOCX document.

        Returns:
            Document object
        """
        # Setup document settings
        self.styler.setup_document_settings(
            fonts=self.config.get('fonts', {})
        )

        # Add title page
        self._add_title_page()

        # Process sections
        self._process_sections()

        # Add footer
        self._add_footer()

        return self.document

    def save(self, filename: str):
        """
        Save document to file.

        Args:
            filename: Output filename
        """
        self.document.save(filename)

    def _add_title_page(self):
        """Add professional title page with metadata."""
        title = self.config.get('title', 'Applied Behavior Analysis Treatment Plan')
        subtitle = self.config.get('subtitle', 'Comprehensive Assessment and Treatment Strategy')

        metadata = {
            'client_name': self.request_data.get('client_name', ''),
            'client_dob': self.request_data.get('client_dob', ''),
            'client_id': self.request_data.get('client_id', ''),
            'insurance_provider': self.request_data.get('insurance_provider', ''),
            'bcba_provider': self.request_data.get('bcba_provider', ''),
            'effective_date': self.request_data.get('effective_date', ''),
            'expiration_date': self.request_data.get('expiration_date', ''),
        }

        self.styler.add_title_page(title, subtitle, metadata)

    def _process_sections(self):
        """Process all sections and add to document."""
        # Check if we have sections array (old format) or plan_data (new format)
        sections = self.request_data.get('sections', [])
        plan_data = self.request_data.get('plan_data', {})
        template_structure = self.request_data.get('template_structure', {})

        if sections:
            # Old format: array of sections with HTMLContent
            self._process_sections_array(sections)
        elif plan_data and template_structure:
            # New format: plan_data with template structure
            self._process_plan_data(plan_data, template_structure)
        else:
            # No sections to process
            pass

    def _process_sections_array(self, sections: List[Dict[str, Any]]):
        """
        Process sections in array format (old format).

        Args:
            sections: List of section dictionaries
        """
        # Sort by Order field if present
        sorted_sections = sorted(sections, key=lambda x: x.get('Order', 0))

        for section in sorted_sections:
            section_name = section.get('SectionName', '')
            html_content = section.get('HTMLContent', '')
            content = section.get('Content', '')

            if not section_name:
                continue

            # Add section header
            self.styler.add_section_header(section_name)

            # Add content
            if html_content:
                self.html_parser.parse_and_add(html_content)
            elif content:
                self.document.add_paragraph(content)

    def _process_plan_data(self, plan_data: Dict[str, Any], template_structure: Dict[str, Any]):
        """
        Process plan data with template structure (new format).

        Args:
            plan_data: Dictionary of section data keyed by section name
            template_structure: Template definition with sections and fields
        """
        sections = template_structure.get('sections', [])

        for section_def in sections:
            section_name = section_def.get('name', '')
            section_data = plan_data.get(section_name, {})

            if not section_data:
                continue

            # Add section header
            self.styler.add_section_header(section_name)

            # Process fields in this section
            fields = section_def.get('fields', [])
            self._process_section_fields(fields, section_data)

    def _process_section_fields(self, fields: List[Dict[str, Any]], section_data: Dict[str, Any]):
        """
        Process fields within a section.

        Args:
            fields: List of field definitions
            section_data: Data for this section
        """
        for field in fields:
            field_label = field.get('label', '')
            field_type = field.get('type', 'text')
            field_value = section_data.get(field_label)

            if field_value is None or field_value == '':
                continue

            # Process based on field type
            if field_type == 'text' or field_type == 'date' or field_type == 'dropdown':
                self._process_simple_field(field_label, field_value)
            elif field_type == 'textarea':
                self._process_textarea_field(field_label, field_value)
            elif field_type == 'repeatable':
                self._process_repeatable_field(field_label, field_value, field)
            elif field_type == 'photo':
                self._process_photo_field(field_label, field_value)

    def _process_simple_field(self, label: str, value: Any):
        """
        Process simple text field.

        Args:
            label: Field label
            value: Field value
        """
        para = self.document.add_paragraph()
        label_run = para.add_run(f"{label}: ")
        label_run.font.bold = True
        label_run.font.size = Pt(11)

        value_run = para.add_run(str(value))
        value_run.font.size = Pt(11)

    def _process_textarea_field(self, label: str, html_content: str):
        """
        Process textarea field with rich text.

        Args:
            label: Field label
            html_content: HTML content from Tiptap editor
        """
        # Add field label
        self.styler.add_field_label(label)

        # Parse and add HTML content
        self.html_parser.parse_and_add(html_content)

        # Add some spacing after
        self.document.add_paragraph()

    def _process_repeatable_field(self, label: str, entries: List[Dict[str, Any]], field_def: Dict[str, Any]):
        """
        Process repeatable field (table).

        Args:
            label: Field label
            entries: List of entry dictionaries
            field_def: Field definition with nested fields
        """
        if not entries or len(entries) == 0:
            return

        # Add field label
        self.styler.add_field_label(label)

        # Get nested fields
        nested_fields = field_def.get('fields', [])
        if not nested_fields:
            return

        # Create table
        rows = len(entries) + 1  # +1 for header
        cols = len(nested_fields)
        table = self.styler.create_styled_table(rows=rows, cols=cols, has_header=True)

        # Add header row
        for i, nested_field in enumerate(nested_fields):
            table.rows[0].cells[i].text = nested_field.get('label', '')

        # Add data rows
        for row_idx, entry in enumerate(entries):
            for col_idx, nested_field in enumerate(nested_fields):
                field_label = nested_field.get('label', '')
                value = entry.get(field_label, '')

                # Convert value to string, handling different types
                if isinstance(value, (list, dict)):
                    value_str = json.dumps(value)
                else:
                    value_str = str(value) if value is not None else ''

                table.rows[row_idx + 1].cells[col_idx].text = value_str

        # Add spacing after table
        self.document.add_paragraph()

    def _process_photo_field(self, label: str, photo_ids: List[str]):
        """
        Process photo field.

        Args:
            label: Field label
            photo_ids: List of photo IDs

        Note: This is a placeholder. Photo handling will be implemented later.
        """
        # For now, just note that photos would be included
        para = self.document.add_paragraph()
        label_run = para.add_run(f"{label}: ")
        label_run.font.bold = True

        note_run = para.add_run(f"[{len(photo_ids)} photo(s) - to be implemented]")
        note_run.font.italic = True
        note_run.font.size = Pt(10)

    def _add_footer(self):
        """Add document footer."""
        footer_text = f"Generated on {datetime.now().strftime('%Y-%m-%d')}"
        self.styler.add_footer(footer_text)


def generate_document_from_json(json_data: str, output_filename: str) -> str:
    """
    Convenience function to generate document from JSON string.

    Args:
        json_data: JSON string with treatment plan data
        output_filename: Output filename for the DOCX

    Returns:
        Path to generated document
    """
    data = json.loads(json_data) if isinstance(json_data, str) else json_data
    generator = TreatmentPlanGenerator(data)
    generator.generate()
    generator.save(output_filename)
    return output_filename


def generate_document_from_dict(data: Dict[str, Any], output_filename: str) -> str:
    """
    Convenience function to generate document from dictionary.

    Args:
        data: Dictionary with treatment plan data
        output_filename: Output filename for the DOCX

    Returns:
        Path to generated document
    """
    generator = TreatmentPlanGenerator(data)
    generator.generate()
    generator.save(output_filename)
    return output_filename
