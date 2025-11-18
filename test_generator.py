#!/usr/bin/env python3
"""
Test script for document generator

This script demonstrates how to use the treatment plan document generator
and allows for quick testing and refinement.
"""

import json
import sys
import os
from pathlib import Path

# Add parent directory to path for imports
sys.path.insert(0, str(Path(__file__).parent))

from generator import TreatmentPlanGenerator, generate_document_from_dict


def load_test_data(filename='test_data.json'):
    """Load test data from JSON file."""
    with open(filename, 'r') as f:
        return json.load(f)


def test_basic_generation():
    """Test basic document generation."""
    print("=" * 60)
    print("TEST 1: Basic Document Generation")
    print("=" * 60)

    # Load test data
    data = load_test_data()

    # Generate document
    output_file = 'output_test_basic.docx'
    print(f"\nGenerating document: {output_file}")

    generator = TreatmentPlanGenerator(data)
    generator.generate()
    generator.save(output_file)

    print(f"✓ Document generated successfully!")
    print(f"  Output: {os.path.abspath(output_file)}")
    print()


def test_with_repeatable_fields():
    """Test document generation with repeatable fields (tables)."""
    print("=" * 60)
    print("TEST 2: Document with Repeatable Fields (Tables)")
    print("=" * 60)

    # Load test data and add repeatable field
    data = load_test_data()

    # Add a section with repeatable fields
    data['plan_data']['Target Behaviors'] = {
        'Behaviors': [
            {
                'Behavior': 'Tantrums',
                'Frequency': 'Daily',
                'Severity': 'High',
                'Function': 'Escape/Avoidance'
            },
            {
                'Behavior': 'Non-compliance',
                'Frequency': 'Multiple times per day',
                'Severity': 'Moderate',
                'Function': 'Access to tangibles'
            },
            {
                'Behavior': 'Hand flapping',
                'Frequency': 'Throughout the day',
                'Severity': 'Low',
                'Function': 'Sensory stimulation'
            }
        ]
    }

    # Add to template structure
    data['template_structure']['sections'].append({
        'name': 'Target Behaviors',
        'fields': [
            {
                'label': 'Behaviors',
                'type': 'repeatable',
                'fields': [
                    {'label': 'Behavior', 'type': 'text'},
                    {'label': 'Frequency', 'type': 'text'},
                    {'label': 'Severity', 'type': 'text'},
                    {'label': 'Function', 'type': 'text'}
                ]
            }
        ]
    })

    # Generate document
    output_file = 'output_test_repeatable.docx'
    print(f"\nGenerating document: {output_file}")

    generator = TreatmentPlanGenerator(data)
    generator.generate()
    generator.save(output_file)

    print(f"✓ Document generated successfully!")
    print(f"  Output: {os.path.abspath(output_file)}")
    print()


def test_rich_text_formatting():
    """Test rich text formatting capabilities."""
    print("=" * 60)
    print("TEST 3: Rich Text Formatting")
    print("=" * 60)

    # Create test data with various formatting
    data = load_test_data()

    # Add section with complex formatting
    data['plan_data']['Formatting Test'] = {
        'Rich Text Examples': """
        <h2>Heading 2 Example</h2>
        <p>This paragraph demonstrates <strong>bold text</strong>, <em>italic text</em>,
        and <strong><em>bold italic text</em></strong>.</p>

        <h3>Lists and Formatting</h3>
        <p>Here's a numbered list:</p>
        <ol>
            <li>First item with <strong>bold</strong></li>
            <li>Second item with <em>italic</em></li>
            <li>Third item with normal text</li>
        </ol>

        <p>And a bullet list:</p>
        <ul>
            <li>Bullet point one</li>
            <li>Bullet point two with <strong>emphasis</strong></li>
            <li>Bullet point three</li>
        </ul>

        <blockquote>
        <p>This is a blockquote to emphasize important information.
        It should be styled differently from regular paragraphs.</p>
        </blockquote>

        <p>Regular paragraph to end the section.</p>
        """
    }

    data['template_structure']['sections'].append({
        'name': 'Formatting Test',
        'fields': [
            {'label': 'Rich Text Examples', 'type': 'textarea'}
        ]
    })

    # Generate document
    output_file = 'output_test_formatting.docx'
    print(f"\nGenerating document: {output_file}")

    generator = TreatmentPlanGenerator(data)
    generator.generate()
    generator.save(output_file)

    print(f"✓ Document generated successfully!")
    print(f"  Output: {os.path.abspath(output_file)}")
    print()


def test_convenience_function():
    """Test convenience function for generation."""
    print("=" * 60)
    print("TEST 4: Convenience Function")
    print("=" * 60)

    data = load_test_data()
    output_file = 'output_test_convenience.docx'

    print(f"\nGenerating document using convenience function: {output_file}")

    result = generate_document_from_dict(data, output_file)

    print(f"✓ Document generated successfully!")
    print(f"  Output: {os.path.abspath(result)}")
    print()


def run_all_tests():
    """Run all tests."""
    print("\n" + "=" * 60)
    print("TREATMENT PLAN DOCUMENT GENERATOR - TEST SUITE")
    print("=" * 60 + "\n")

    try:
        test_basic_generation()
        test_with_repeatable_fields()
        test_rich_text_formatting()
        test_convenience_function()

        print("=" * 60)
        print("ALL TESTS COMPLETED SUCCESSFULLY!")
        print("=" * 60)
        print("\nGenerated files:")
        for filename in [
            'output_test_basic.docx',
            'output_test_repeatable.docx',
            'output_test_formatting.docx',
            'output_test_convenience.docx'
        ]:
            if os.path.exists(filename):
                size = os.path.getsize(filename)
                print(f"  • {filename} ({size:,} bytes)")

    except Exception as e:
        print(f"\n✗ ERROR: {str(e)}")
        import traceback
        traceback.print_exc()
        return 1

    return 0


if __name__ == '__main__':
    sys.exit(run_all_tests())
