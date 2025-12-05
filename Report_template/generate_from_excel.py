#!/usr/bin/env python3
"""
Landvolt Snapshot Report Generator
===================================
This script reads property data from an Excel spreadsheet and generates 
a Word document report card matching the Landvolt Snapshot format.

Usage:
    python generate_from_excel.py input.xlsx output.docx

Requirements:
    pip install openpyxl python-docx
"""

import sys
import json
from openpyxl import load_workbook
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Twips
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def read_excel_data(excel_path):
    """Read property data from Excel template."""
    wb = load_workbook(excel_path)
    ws = wb.active
    
    data = {}
    
    # Create a mapping of field names to row numbers
    # We'll scan column A to find field names and get values from column B
    field_map = {}
    for row in range(1, ws.max_row + 1):
        cell_value = ws[f'A{row}'].value
        if cell_value:
            field_map[cell_value.strip()] = row
    
    def get_value(field_name, default=""):
        row = field_map.get(field_name)
        if row:
            val = ws[f'B{row}'].value
            return val if val else default
        return default
    
    # Property Information
    data['propertyAddress'] = get_value('Property Address')
    data['owner'] = get_value('Owner')
    data['totalAcreage'] = get_value('Total Acreage')
    data['currentLandUse'] = get_value('Current Land Use')
    data['distanceToSubstation'] = get_value('Distance to Substation')
    data['gridOperator'] = get_value('Grid Operator')
    data['fiberConnectivity'] = get_value('Fiber Connectivity')
    
    # Tier Rating
    tier_num = get_value('Tier Number', '3')
    try:
        data['tierNumber'] = int(tier_num)
    except:
        data['tierNumber'] = 3
    data['tierLabel'] = get_value('Tier Label', 'GOOD POTENTIAL')
    
    # Ratings
    data['ratings'] = {}
    rating_fields = [
        ('Parcel Size', 'parcelSize'),
        ('Zoning', 'zoning'),
        ('Flood Plain', 'floodPlain'),
        ('Environmental', 'environmental'),
        ('Substation Distance', 'substationDistance'),
        ('Transmission Access', 'transmissionAccess'),
        ('Gas Infrastructure', 'gasInfrastructure'),
        ('BESS Compatibility', 'bessCompatibility'),
        ('Solar Viability', 'solarViability'),
        ('Tax Incentives', 'taxIncentives'),
        ('Fiber', 'fiber'),
        ('Expansion Potential', 'expansionPotential'),
        ('Existing Structures', 'existingStructures'),
    ]
    
    for display_name, key in rating_fields:
        rating = get_value(f'{display_name} Rating')
        notes = get_value(f'{display_name} Notes')
        if rating:
            data['ratings'][key] = {'rating': rating, 'notes': notes or ''}
    
    # Assessment Summary
    data['assessmentSummary'] = get_value('Assessment Summary')
    
    # Key Strengths
    data['keyStrengths'] = []
    for i in range(1, 6):
        title = get_value(f'Strength {i} Title')
        desc = get_value(f'Strength {i} Description')
        if title:
            data['keyStrengths'].append({'title': title, 'description': desc or ''})
    
    # Areas of Concern
    data['areasOfConcern'] = []
    for i in range(1, 6):
        title = get_value(f'Concern {i} Title')
        desc = get_value(f'Concern {i} Description')
        if title:
            data['areasOfConcern'].append({'title': title, 'description': desc or ''})
    
    # Development Path
    data['primaryPath'] = get_value('Primary Path')
    data['secondaryPath'] = get_value('Secondary Path')
    
    # Fatal Flaw flags
    has_flaw = get_value('Has Fatal Flaw', 'NO').upper()
    data['hasFatalFlaw'] = has_flaw == 'YES'
    data['fatalFlawType'] = get_value('Fatal Flaw Type')
    data['criticalIssueText'] = get_value('Critical Issue Text')
    
    return data


def set_cell_shading(cell, color):
    """Set cell background color."""
    shading = OxmlElement('w:shd')
    shading.set(qn('w:fill'), color)
    cell._tc.get_or_add_tcPr().append(shading)


def get_tier_color(tier_number):
    """Get the color for tier header."""
    colors = {
        1: "8B0000",  # Dark red
        2: "CC6600",  # Orange
        3: "DAA520",  # Goldenrod
        4: "2E7D32",  # Green
        5: "1565C0",  # Blue
    }
    return colors.get(tier_number, "333333")


def get_tier_stars(tier_number):
    """Get star display for tier."""
    filled = "★" * tier_number
    empty = "☆" * (5 - tier_number)
    return filled + empty


def generate_report(data, output_path):
    """Generate the Word document report."""
    doc = Document()
    
    # Set default font
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Arial'
    font.size = Pt(11)
    
    # Page Title
    title = doc.add_heading('PROPERTY REPORT CARD', level=1)
    title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for run in title.runs:
        run.font.size = Pt(18)
        run.font.color.rgb = RGBColor(0x2B, 0x57, 0x97)
    
    # Tier Box
    tier_table = doc.add_table(rows=1, cols=1)
    tier_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    tier_cell = tier_table.rows[0].cells[0]
    tier_text = f"{get_tier_stars(data['tierNumber'])} TIER {data['tierNumber']} - {data['tierLabel']}"
    tier_para = tier_cell.paragraphs[0]
    tier_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = tier_para.add_run(tier_text)
    run.bold = True
    run.font.size = Pt(14)
    run.font.color.rgb = RGBColor(255, 255, 255)
    set_cell_shading(tier_cell, get_tier_color(data['tierNumber']))
    
    doc.add_paragraph()
    
    # Property Information Table
    info_rows = [
        ("Property Address", data['propertyAddress']),
        ("Owner", data['owner']),
        ("Total Acreage", data['totalAcreage']),
        ("Current Land Use", data['currentLandUse']),
        ("Distance to Substation", data['distanceToSubstation']),
        ("Grid Operator", data['gridOperator']),
        ("Fiber Connectivity", data['fiberConnectivity']),
    ]
    
    if data['hasFatalFlaw'] and data['criticalIssueText']:
        info_rows.append(("CRITICAL ISSUE", data['criticalIssueText']))
    
    info_table = doc.add_table(rows=len(info_rows), cols=2)
    info_table.style = 'Table Grid'
    
    for i, (label, value) in enumerate(info_rows):
        row = info_table.rows[i]
        # Label cell
        cell0 = row.cells[0]
        cell0.text = label
        cell0.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell0, "F5F5F5")
        # Value cell
        cell1 = row.cells[1]
        cell1.text = value or ""
        
        if label == "CRITICAL ISSUE":
            cell0.paragraphs[0].runs[0].font.color.rgb = RGBColor(0xCC, 0, 0)
            cell1.paragraphs[0].runs[0].font.color.rgb = RGBColor(0xCC, 0, 0)
            cell1.paragraphs[0].runs[0].bold = True
            set_cell_shading(cell1, "FFEEEE")
    
    doc.add_paragraph()
    
    # Ratings Table
    rating_rows = []
    
    if data['hasFatalFlaw']:
        rating_rows.append({
            'criterion': 'Flood Plain Exposure',
            'rating': 'FATAL',
            'notes': '10-year SFHA',
            'is_fatal': True
        })
    
    rating_labels = [
        ('parcelSize', 'Parcel Size'),
        ('zoning', 'Zoning'),
        ('floodPlain', 'Flood Plain'),
        ('environmental', 'Environmental'),
        ('substationDistance', 'Substation Distance'),
        ('transmissionAccess', 'Transmission Access'),
        ('gasInfrastructure', 'Gas Infrastructure'),
        ('bessCompatibility', 'BESS Compatibility'),
        ('solarViability', 'Solar Viability'),
        ('taxIncentives', 'Tax Incentives'),
        ('fiber', 'Fiber'),
        ('expansionPotential', 'Expansion Potential'),
        ('existingStructures', 'Existing Structures'),
    ]
    
    for key, label in rating_labels:
        if key in data['ratings'] and data['ratings'][key]:
            rating_rows.append({
                'criterion': label,
                'rating': data['ratings'][key]['rating'],
                'notes': data['ratings'][key]['notes'],
                'is_fatal': False
            })
    
    ratings_table = doc.add_table(rows=len(rating_rows) + 1, cols=3)
    ratings_table.style = 'Table Grid'
    
    # Header row
    header = ratings_table.rows[0]
    headers = ['Criterion', 'Rating', 'Notes']
    for i, h in enumerate(headers):
        cell = header.cells[i]
        cell.text = h
        cell.paragraphs[0].runs[0].bold = True
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_cell_shading(cell, "D5E8F0")
    
    # Data rows
    for i, row_data in enumerate(rating_rows):
        row = ratings_table.rows[i + 1]
        row.cells[0].text = row_data['criterion']
        row.cells[1].text = row_data['rating']
        row.cells[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        row.cells[2].text = row_data['notes']
        
        if row_data['is_fatal']:
            for cell in row.cells:
                for run in cell.paragraphs[0].runs:
                    run.bold = True
                    run.font.color.rgb = RGBColor(0xCC, 0, 0)
            set_cell_shading(row.cells[1], "FFEEEE")
    
    doc.add_paragraph()
    
    # Assessment Summary
    doc.add_heading('Assessment Summary', level=2)
    doc.add_paragraph(data['assessmentSummary'])
    
    # Key Strengths
    doc.add_heading('Key Strengths', level=3)
    for item in data['keyStrengths']:
        para = doc.add_paragraph(style='List Bullet')
        run_title = para.add_run(f"{item['title']}: ")
        run_title.bold = True
        para.add_run(item['description'])
    
    # Areas of Concern
    doc.add_heading('Areas of Concern', level=3)
    for item in data['areasOfConcern']:
        para = doc.add_paragraph(style='List Bullet')
        run_title = para.add_run(f"{item['title']}: ")
        run_title.bold = True
        para.add_run(item['description'])
    
    # Recommended Development Path
    doc.add_heading('Recommended Development Path', level=3)
    
    para_primary = doc.add_paragraph()
    run_label = para_primary.add_run("Primary: ")
    run_label.bold = True
    para_primary.add_run(data['primaryPath'])
    
    para_secondary = doc.add_paragraph()
    run_label = para_secondary.add_run("Secondary: ")
    run_label.bold = True
    para_secondary.add_run(data['secondaryPath'])
    
    # Save
    doc.save(output_path)
    print(f"Report saved to: {output_path}")


def main():
    if len(sys.argv) < 2:
        print("Usage: python generate_from_excel.py <input.xlsx> [output.docx]")
        print("\nThis script reads property data from an Excel file and generates")
        print("a Landvolt Snapshot report card in Word format.")
        sys.exit(1)
    
    input_path = sys.argv[1]
    output_path = sys.argv[2] if len(sys.argv) > 2 else "PropertyReportCard.docx"
    
    print(f"Reading data from: {input_path}")
    data = read_excel_data(input_path)
    
    print(f"Generating report...")
    generate_report(data, output_path)


if __name__ == "__main__":
    main()
