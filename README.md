# Python DOCX Generator for ABA Treatment Plans

A professional document generation module for ABA treatment plans using python-docx. This module converts structured treatment plan data (JSON/dict format) into beautifully formatted DOCX documents suitable for insurance submission.

## Features

- **Professional Styling**: Clean, insurance-ready document formatting
- **Rich Text Support**: Full support for HTML formatting from Tiptap editor
  - Bold, italic, underline
  - Numbered and bullet lists
  - Headings (H1-H6)
  - Blockquotes
  - Tables
- **Dynamic Section Processing**: Handles multiple field types:
  - Simple text fields
  - Rich text areas (HTML)
  - Repeatable fields (displayed as tables)
  - Photo fields (placeholder for future implementation)
- **Configurable Styling**: Theme colors, fonts, and layout via document_config
- **Title Page**: Professional title page with metadata

## Installation

1. Create a virtual environment (recommended):
```bash
python3 -m venv venv
source venv/bin/activate  # On Windows: venv\Scripts\activate
```

2. Install dependencies:
```bash
pip install -r requirements.txt
```

## Quick Start

### Basic Usage

```python
from generator import TreatmentPlanGenerator

# Load your treatment plan data (from API, file, etc.)
request_data = {
    "plan_name": "Treatment Plan - 2025-11-14",
    "client_name": "Emma Johnson",
    "client_dob": "2018-03-15",
    "client_id": "ASD-2024-001234",
    "insurance_provider": "Blue Cross Blue Shield",
    "bcba_provider": "Dr. Sarah Martinez, BCBA",
    "effective_date": "2025-11-14",
    "expiration_date": "2026-11-14",
    "document_config": {...},  # Styling configuration
    "plan_data": {...},         # Section data
    "template_structure": {...} # Template definition
}

# Generate document
generator = TreatmentPlanGenerator(request_data)
generator.generate()
generator.save('output.docx')
```

### Using Convenience Functions

```python
from generator import generate_document_from_dict

# Generate directly from dictionary
generate_document_from_dict(request_data, 'output.docx')
```

## Testing

Run the test suite to see examples and validate the installation:

```bash
python test_generator.py
```

This will generate several test documents demonstrating different features:
- `output_test_basic.docx` - Basic document generation
- `output_test_repeatable.docx` - Document with tables (repeatable fields)
- `output_test_formatting.docx` - Rich text formatting examples
- `output_test_convenience.docx` - Using convenience functions

## Request Data Structure

The generator expects a dictionary with the following structure:

### Required Fields

```python
{
    "plan_name": str,           # Name of the treatment plan
    "client_name": str,         # Client's full name
    "client_dob": str,          # Date of birth (YYYY-MM-DD)
    "client_id": str,           # Client identifier
    "insurance_provider": str,  # Insurance provider name
    "bcba_provider": str,       # BCBA provider name
    "effective_date": str,      # Plan effective date
    "expiration_date": str,     # Plan expiration date
}
```

### Optional Configuration

```python
{
    "document_config": {
        "title": str,                    # Document title
        "subtitle": str,                 # Document subtitle
        "theme": {
            "primary_color": str,        # Hex color for headers
            "secondary_color": str,      # Hex color for secondary text
            "accent_color": str,         # Hex color for accents
            "table_header_bg": str,      # Table header background
            "table_alt_row_bg": str,     # Alternating row background
        },
        "fonts": {
            "heading": str,              # Font family for headings
            "body": str,                 # Font family for body text
            "heading_size": str,         # Size like "14pt"
            "body_size": str,            # Size like "11pt"
        }
    }
}
```

### Plan Data

Two formats are supported:

#### Format 1: Sections Array (Legacy)
```python
{
    "sections": [
        {
            "SectionName": "Section Name",
            "HTMLContent": "<p>HTML content...</p>",
            "Content": "Plain text fallback",
            "Order": 1
        }
    ]
}
```

#### Format 2: Plan Data + Template Structure (Recommended)
```python
{
    "plan_data": {
        "Section Name": {
            "Field Label": "value",
            "Rich Text Field": "<p>HTML content...</p>",
            "Repeatable Field": [
                {"Column1": "value", "Column2": "value"},
                {"Column1": "value", "Column2": "value"}
            ]
        }
    },
    "template_structure": {
        "sections": [
            {
                "name": "Section Name",
                "fields": [
                    {"label": "Field Label", "type": "text"},
                    {"label": "Rich Text Field", "type": "textarea"},
                    {
                        "label": "Repeatable Field",
                        "type": "repeatable",
                        "fields": [
                            {"label": "Column1", "type": "text"},
                            {"label": "Column2", "type": "text"}
                        ]
                    }
                ]
            }
        ]
    }
}
```

## Field Types

### text
Simple text field displayed as "Label: Value"

### textarea
Rich text field with HTML content. Supports:
- Bold (`<strong>`, `<b>`)
- Italic (`<em>`, `<i>`)
- Underline (`<u>`)
- Headings (`<h1>` - `<h6>`)
- Lists (`<ul>`, `<ol>`)
- Blockquotes (`<blockquote>`)
- Tables (`<table>`)

### repeatable
Array of objects displayed as a table. Each object becomes a row.

### photo
Photo field (placeholder - to be implemented)

### date
Date field displayed as text

### dropdown
Dropdown selection displayed as text

## Customization

### Styling

Modify the theme in `document_config` to match your branding:

```python
"theme": {
    "primary_color": "#2c3e50",      # Dark blue-gray for headers
    "secondary_color": "#34495e",    # Slightly lighter for text
    "accent_color": "#3498db",       # Blue for accents
    "table_header_bg": "#34495e",    # Table header background
    "table_alt_row_bg": "#f8f9fa"    # Light gray for alternating rows
}
```

### Fonts

Configure document fonts:

```python
"fonts": {
    "heading": "Calibri",
    "body": "Calibri",
    "heading_size": "14pt",
    "body_size": "11pt"
}
```

## Module Structure

```
python_docx_generator/
├── __init__.py           # Package initialization
├── generator.py          # Main document generator
├── html_parser.py        # HTML to DOCX conversion
├── styles.py             # Document styling utilities
├── requirements.txt      # Python dependencies
├── test_generator.py     # Test suite
├── test_data.json        # Sample test data
└── README.md            # This file
```

## Integration with FastAPI

To integrate with your FastAPI service:

```python
from fastapi import FastAPI
from python_docx_generator import TreatmentPlanGenerator
import io

app = FastAPI()

@app.post("/generate_document")
async def generate_document(request_data: dict):
    # Generate document
    generator = TreatmentPlanGenerator(request_data)
    generator.generate()

    # Save to BytesIO
    doc_io = io.BytesIO()
    generator.document.save(doc_io)
    doc_io.seek(0)

    # Return as download
    return StreamingResponse(
        doc_io,
        media_type='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        headers={'Content-Disposition': f'attachment; filename={request_data["plan_name"]}.docx'}
    )
```

## Known Limitations

1. **Photos**: Photo fields are not yet implemented. They will show a placeholder.
2. **Complex Tables**: Very complex HTML tables may not render perfectly.
3. **Hyperlinks**: Links are displayed as underlined blue text but are not clickable.

## Future Enhancements

- [ ] Photo/image insertion support
- [ ] Graph/chart generation
- [ ] More complex table layouts
- [ ] Custom page headers/footers
- [ ] PDF export option
- [ ] Digital signatures

## Troubleshooting

### Import Errors
Make sure you've installed all dependencies:
```bash
pip install -r requirements.txt
```

### Document Doesn't Generate
Check that your data structure matches the expected format. Run test_generator.py to validate installation.

### Formatting Issues
Ensure HTML content from Tiptap editor is well-formed. The parser expects valid HTML structure.

## License

Proprietary - Internal use only

## Support

For questions or issues, contact the development team.
