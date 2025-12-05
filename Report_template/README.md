# Landvolt Snapshot Report Generator

This package contains tools to generate Landvolt Snapshot Property Report Cards from spreadsheet data.

## Files Included

1. **LandvoltSnapshot_Template.xlsx** - Excel template for entering property data
2. **generate_from_excel.py** - Python script that reads the Excel file and generates a Word report
3. **generate_report.js** - JavaScript/Node.js script for generating reports (alternative method)

## Quick Start (Python Method - Recommended)

### Prerequisites
```bash
pip install openpyxl python-docx
```

### Steps

1. **Open the Excel template** (`LandvoltSnapshot_Template.xlsx`)

2. **Fill in all the yellow cells** with your property data:
   - Property information (address, owner, acreage, etc.)
   - Tier rating (1-5) and label
   - Individual criterion ratings using circles (●●●●● = 5, ●●●○○ = 3, etc.)
   - Assessment summary text
   - Key strengths (up to 4 bullet points with title and description)
   - Areas of concern (up to 3 bullet points with title and description)
   - Primary and secondary development paths

3. **Run the generator**:
```bash
python generate_from_excel.py YourFilledTemplate.xlsx OutputReport.docx
```

4. **Your report is ready!** Open the generated .docx file.

## Excel Template Field Reference

### Property Information Section
| Field | Description | Example |
|-------|-------------|---------|
| Property Address | Full address with county/state | 1607 Coronado Hills, Austin County, TX |
| Owner | Property owner name | Kaci Ellen Myrick |
| Total Acreage | Acreage with optional notes | 184 acres (624 total with adjacent parcels) |
| Current Land Use | Zoning classification | Agricultural Land |
| Distance to Substation | Distance with units | 2.36 miles |
| Grid Operator | ISO/RTO name | ERCOT (Texas Reliability Entity) |
| Fiber Connectivity | Status or provider info | Not Available OR 3 Providers, 10 Gbps max |

### Tier Rating Section
| Field | Description | Valid Values |
|-------|-------------|--------------|
| Tier Number | Numeric tier | 1, 2, 3, 4, or 5 |
| Tier Label | Text description | NOT RECOMMENDED, LIMITED POTENTIAL, GOOD POTENTIAL, EXCELLENT, EXCEPTIONAL |

### Ratings Section
Each criterion has two fields:
- **[Criterion] Rating**: Use filled/empty circles: ●●●●● (5), ●●●●○ (4), ●●●○○ (3), ●●○○○ (2), ●○○○○ (1)
- **[Criterion] Notes**: Brief description

Available criteria:
- Parcel Size
- Zoning
- Flood Plain
- Environmental
- Substation Distance
- Transmission Access
- Gas Infrastructure
- BESS Compatibility
- Solar Viability
- Tax Incentives
- Fiber
- Expansion Potential
- Existing Structures (optional)

### Assessment Content Section
| Field | Description |
|-------|-------------|
| Assessment Summary | 2-3 sentence overview of the property's potential |
| Strength 1-4 Title | Bold title for each strength bullet |
| Strength 1-4 Description | Explanation text following the title |
| Concern 1-3 Title | Bold title for each concern bullet |
| Concern 1-3 Description | Explanation text following the title |
| Primary Path | Primary recommended development approach |
| Secondary Path | Alternative development approach |

### Special Flags (for Tier 1 Properties)
| Field | Description |
|-------|-------------|
| Has Fatal Flaw | YES or NO |
| Fatal Flaw Type | Type of disqualifying issue |
| Critical Issue Text | Full text for critical issue row |

## Alternative: JavaScript Method

If you prefer JavaScript/Node.js, you can edit the `generate_report.js` file directly:

1. Open `generate_report.js` in a text editor
2. Modify the `propertyData` object at the top of the file with your data
3. Run: `node generate_report.js`
4. Output: `PropertyReportCard.docx`

## Rating Circle Reference

Copy and paste these characters for ratings:
- ● (filled circle - U+25CF)
- ○ (empty circle - U+25CB)

Common patterns:
- `●●●●●` = 5/5 (Excellent)
- `●●●●○` = 4/5 (Good)
- `●●●○○` = 3/5 (Average)
- `●●○○○` = 2/5 (Below Average)
- `●○○○○` = 1/5 (Poor)

## Tier Color Coding

The tier header box uses different colors:
- **Tier 5 (EXCEPTIONAL)**: Blue (#1565C0)
- **Tier 4 (EXCELLENT)**: Green (#2E7D32)
- **Tier 3 (GOOD POTENTIAL)**: Goldenrod (#DAA520)
- **Tier 2 (LIMITED POTENTIAL)**: Orange (#CC6600)
- **Tier 1 (NOT RECOMMENDED)**: Dark Red (#8B0000)

## Troubleshooting

### Missing Dependencies
```bash
# Python
pip install openpyxl python-docx

# Node.js
npm install docx
```

### Circle Characters Not Displaying
If the circle characters don't display correctly, make sure your Excel file is saved with UTF-8 encoding and your font supports Unicode characters.

### Report Formatting Issues
The generated report uses Arial font and standard Word styles. If formatting looks different, check that Arial font is installed on your system.

## Support

For questions about the Landvolt Snapshot service, contact: info@landvoltsnapshot.com
