# Quick Start Guide

Get up and running with the Python DOCX Generator in 5 minutes!

## Step 1: Setup

Run the setup script to create a virtual environment and install dependencies:

```bash
cd python_docx_generator
./setup.sh
```

Or manually:

```bash
cd python_docx_generator
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

## Step 2: Run Tests

Validate everything is working:

```bash
python test_generator.py
```

This will generate 4 test documents demonstrating different features.

## Step 3: Try Your Own Data

### Option 1: Modify test_data.json

Edit `test_data.json` with your own treatment plan data and run the tests again.

### Option 2: Use in Your Code

```python
from generator import TreatmentPlanGenerator

# Your treatment plan data
data = {
    "plan_name": "My Treatment Plan",
    "client_name": "John Doe",
    # ... other fields ...
    "plan_data": {
        "Section 1": {
            "Field 1": "Value",
            "Rich Text": "<p>Some <strong>formatted</strong> text</p>"
        }
    },
    "template_structure": {
        "sections": [
            {
                "name": "Section 1",
                "fields": [
                    {"label": "Field 1", "type": "text"},
                    {"label": "Rich Text", "type": "textarea"}
                ]
            }
        ]
    }
}

# Generate
generator = TreatmentPlanGenerator(data)
generator.generate()
generator.save('my_plan.docx')
```

## Understanding the Input Format

### Minimum Required Fields

```python
{
    "plan_name": "Plan Name",
    "client_name": "Client Name",
    "client_dob": "2018-03-15",
    "client_id": "ID-123",
    "insurance_provider": "Blue Cross",
    "bcba_provider": "Dr. Smith",
    "effective_date": "2025-11-14",
    "expiration_date": "2026-11-14",
    "document_config": {
        "title": "Treatment Plan",
        "subtitle": "Subtitle"
    },
    "plan_data": {},
    "template_structure": {"sections": []}
}
```

### Adding Sections

Each section in `plan_data` should have a corresponding entry in `template_structure`:

```python
{
    "plan_data": {
        "My Section": {
            "Simple Field": "text value",
            "Rich Text Field": "<p>HTML content</p>",
            "Table Field": [
                {"Col1": "Row1", "Col2": "Data1"},
                {"Col1": "Row2", "Col2": "Data2"}
            ]
        }
    },
    "template_structure": {
        "sections": [
            {
                "name": "My Section",
                "fields": [
                    {"label": "Simple Field", "type": "text"},
                    {"label": "Rich Text Field", "type": "textarea"},
                    {
                        "label": "Table Field",
                        "type": "repeatable",
                        "fields": [
                            {"label": "Col1", "type": "text"},
                            {"label": "Col2", "type": "text"}
                        ]
                    }
                ]
            }
        ]
    }
}
```

## Common Use Cases

### 1. Simple Text Sections

```python
"plan_data": {
    "Client Information": {
        "Name": "John Doe",
        "Age": "7 years old"
    }
},
"template_structure": {
    "sections": [{
        "name": "Client Information",
        "fields": [
            {"label": "Name", "type": "text"},
            {"label": "Age", "type": "text"}
        ]
    }]
}
```

### 2. Rich Text with Formatting

```python
"plan_data": {
    "Assessment": {
        "Summary": "<p>Client shows <strong>significant progress</strong> in:</p><ul><li>Communication</li><li>Social skills</li></ul>"
    }
},
"template_structure": {
    "sections": [{
        "name": "Assessment",
        "fields": [
            {"label": "Summary", "type": "textarea"}
        ]
    }]
}
```

### 3. Tables (Repeatable Fields)

```python
"plan_data": {
    "Goals": {
        "Treatment Goals": [
            {"Goal": "Increase mands", "Timeline": "3 months", "Status": "In Progress"},
            {"Goal": "Improve tacting", "Timeline": "6 months", "Status": "Not Started"}
        ]
    }
},
"template_structure": {
    "sections": [{
        "name": "Goals",
        "fields": [{
            "label": "Treatment Goals",
            "type": "repeatable",
            "fields": [
                {"label": "Goal", "type": "text"},
                {"label": "Timeline", "type": "text"},
                {"label": "Status", "type": "text"}
            ]
        }]
    }]
}
```

## Customizing Appearance

Edit the `document_config` section:

```python
"document_config": {
    "title": "Your Company Name - Treatment Plan",
    "subtitle": "Behavior Analysis Services",
    "theme": {
        "primary_color": "#1a237e",      # Your brand color
        "secondary_color": "#283593",
        "accent_color": "#3f51b5",
        "table_header_bg": "#283593",
        "table_alt_row_bg": "#e8eaf6"
    },
    "fonts": {
        "heading": "Arial",
        "body": "Arial",
        "heading_size": "14pt",
        "body_size": "11pt"
    }
}
```

## Next Steps

1. **Read README.md** for complete documentation
2. **Review test_data.json** to see a full example
3. **Modify test_data.json** with your own data
4. **Run tests** to see your changes
5. **Integrate** into your FastAPI service

## Troubleshooting

**Q: Import errors when running tests?**
A: Make sure you activated the virtual environment: `source venv/bin/activate`

**Q: No output files generated?**
A: Check for error messages in the console. Ensure your data structure matches the examples.

**Q: Formatting looks wrong?**
A: Verify your HTML content is well-formed. Use simple HTML tags as shown in the examples.

**Q: Tables not showing up?**
A: Make sure repeatable field data is an array of objects, and all objects have the same keys.

## Support

For more details, see:
- `README.md` - Full documentation
- `test_generator.py` - Example usage
- `test_data.json` - Sample data structure
