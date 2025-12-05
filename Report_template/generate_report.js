const fs = require('fs');
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, 
        Header, Footer, AlignmentType, PageOrientation, LevelFormat,
        HeadingLevel, BorderStyle, WidthType, ShadingType, PageBreak,
        PageNumber } = require('docx');

// =============================================================================
// CONFIGURATION - EDIT THIS SECTION WITH YOUR DATA
// =============================================================================

const propertyData = {
    // PROPERTY INFORMATION
    propertyAddress: "1607 Coronado Hills, Austin County, TX",
    owner: "Kaci Ellen Myrick",
    totalAcreage: "184 acres (624 total with adjacent parcels under same ownership)",
    currentLandUse: "Agricultural Land",
    distanceToSubstation: "2.36 miles",
    gridOperator: "ERCOT (Texas Reliability Entity)",
    fiberConnectivity: "Not Available",
    
    // TIER RATING
    tierNumber: 4,  // 1-5
    tierLabel: "EXCELLENT",  // NOT RECOMMENDED, LIMITED POTENTIAL, GOOD POTENTIAL, EXCELLENT, EXCEPTIONAL
    
    // RATINGS (use strings like "●●●●●" or "●●●○○")
    ratings: {
        parcelSize: { rating: "●●●●●", notes: "184 acres" },
        zoning: { rating: "●●●○○", notes: "Agricultural Land" },
        floodPlain: { rating: "●●●●○", notes: "Not in flood zone" },
        environmental: { rating: "●●●○○", notes: "Partial wetland" },
        substationDistance: { rating: "●●●○○", notes: "2.36 miles- doable" },
        transmissionAccess: { rating: "●●●●○", notes: "Good access" },
        gasInfrastructure: { rating: "●●●○○", notes: "At substation" },
        bessCompatibility: { rating: "●●●●●", notes: "Excellent" },
        solarViability: { rating: "●●●●●", notes: "Excellent" },
        taxIncentives: { rating: "●●●●●", notes: "Iowa incentives" },
        fiber: { rating: "●●●○○", notes: "No fiber" },
        expansionPotential: { rating: "●●●●●", notes: "440 adjacent acres" },
        // Optional fields - set to null if not applicable
        existingStructures: null,  // or { rating: "●●○○○", notes: "Demolition required" }
    },
    
    // ASSESSMENT SUMMARY
    assessmentSummary: "This is an exceptionally strong property for energy infrastructure development. The combination of substantial acreage, excellent expansion potential (440 adjacent acres under same ownership), and proximity to both a substation and gas pipeline infrastructure makes this site highly attractive for data center, solar, or battery storage development.",
    
    // KEY STRENGTHS (array of {title, description})
    keyStrengths: [
        {
            title: "Exceptional Scale",
            description: "184 acres with 440 adjacent acres available under same ownership provides campus-scale development potential"
        },
        {
            title: "Dual Infrastructure Access",
            description: "Gas pipeline and transmission lines intersect at substation just 2.4 miles away—ideal for hybrid power solutions"
        },
        {
            title: "ERCOT Grid",
            description: "Located in Texas's independent grid with strong renewable energy integration and business-friendly policies"
        },
        {
            title: "Texas Tax Incentives",
            description: "State offers over $1 billion in data center subsidies including sales tax exemptions on equipment and energy"
        }
    ],
    
    // AREAS OF CONCERN (array of {title, description})
    areasOfConcern: [
        {
            title: "Wetland Presence",
            description: "Portion of property contains jurisdictional wetlands requiring environmental assessment and potential mitigation"
        },
        {
            title: "Fiber Gap",
            description: "No existing fiber infrastructure—will require build-out for data center use (less critical for solar/storage)"
        },
        {
            title: "Agricultural Zoning",
            description: "Currently zoned agricultural; rezoning required but typically achievable in Texas within 3-6 months"
        }
    ],
    
    // RECOMMENDED DEVELOPMENT PATH
    primaryPath: "Utility-scale solar farm with battery energy storage system (BESS). The large contiguous acreage, proximity to transmission infrastructure, and available gas backup make this ideal for a 50-100MW solar installation with integrated storage.",
    secondaryPath: "Data center campus development contingent on fiber build-out and wetland mitigation. The expansion potential and gas access position this well for hyperscale consideration.",
    
    // SPECIAL FLAGS (for Tier 1 properties)
    hasFatalFlaw: false,
    fatalFlawType: null,  // e.g., "Located in SFHA (10-Year Flood Plain)"
    criticalIssueText: null,  // e.g., "Located in SFHA (10-Year Flood Plain) — REQUIRES FLOOD INSURANCE"
};

// =============================================================================
// DOCUMENT GENERATION CODE - DO NOT EDIT BELOW THIS LINE
// =============================================================================

function getTierStars(tierNumber) {
    const filled = "★".repeat(tierNumber);
    const empty = "☆".repeat(5 - tierNumber);
    return filled + empty;
}

function getTierHeaderColor(tierNumber) {
    const colors = {
        1: "8B0000",  // Dark red
        2: "CC6600",  // Orange
        3: "DAA520",  // Goldenrod
        4: "2E7D32",  // Green
        5: "1565C0",  // Blue
    };
    return colors[tierNumber] || "333333";
}

function createTierBox(tierNumber, tierLabel) {
    const stars = getTierStars(tierNumber);
    const bgColor = getTierHeaderColor(tierNumber);
    
    return new Table({
        columnWidths: [9360],
        rows: [
            new TableRow({
                children: [
                    new TableCell({
                        width: { size: 9360, type: WidthType.DXA },
                        shading: { fill: bgColor, type: ShadingType.CLEAR },
                        children: [
                            new Paragraph({
                                alignment: AlignmentType.CENTER,
                                spacing: { before: 120, after: 120 },
                                children: [
                                    new TextRun({
                                        text: `${stars} TIER ${tierNumber} - ${tierLabel}`,
                                        bold: true,
                                        color: "FFFFFF",
                                        size: 28,
                                        font: "Arial"
                                    })
                                ]
                            })
                        ]
                    })
                ]
            })
        ]
    });
}

function createPropertyInfoTable(data) {
    const tableBorder = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
    const cellBorders = { top: tableBorder, bottom: tableBorder, left: tableBorder, right: tableBorder };
    
    const rows = [
        ["Property Address", data.propertyAddress],
        ["Owner", data.owner],
        ["Total Acreage", data.totalAcreage],
        ["Current Land Use", data.currentLandUse],
        ["Distance to Substation", data.distanceToSubstation],
        ["Grid Operator", data.gridOperator],
        ["Fiber Connectivity", data.fiberConnectivity],
    ];
    
    // Add critical issue row for Tier 1 properties
    if (data.hasFatalFlaw && data.criticalIssueText) {
        rows.push(["CRITICAL ISSUE", data.criticalIssueText]);
    }
    
    return new Table({
        columnWidths: [3120, 6240],
        rows: rows.map((row, index) => {
            const isCritical = row[0] === "CRITICAL ISSUE";
            return new TableRow({
                children: [
                    new TableCell({
                        width: { size: 3120, type: WidthType.DXA },
                        borders: cellBorders,
                        shading: { fill: "F5F5F5", type: ShadingType.CLEAR },
                        children: [
                            new Paragraph({
                                children: [
                                    new TextRun({
                                        text: row[0],
                                        bold: true,
                                        size: 22,
                                        font: "Arial",
                                        color: isCritical ? "CC0000" : "000000"
                                    })
                                ]
                            })
                        ]
                    }),
                    new TableCell({
                        width: { size: 6240, type: WidthType.DXA },
                        borders: cellBorders,
                        shading: isCritical ? { fill: "FFEEEE", type: ShadingType.CLEAR } : undefined,
                        children: [
                            new Paragraph({
                                children: [
                                    new TextRun({
                                        text: row[1],
                                        size: 22,
                                        font: "Arial",
                                        bold: isCritical,
                                        color: isCritical ? "CC0000" : "000000"
                                    })
                                ]
                            })
                        ]
                    })
                ]
            });
        })
    });
}

function createRatingsTable(ratings, hasFatalFlaw) {
    const tableBorder = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
    const cellBorders = { top: tableBorder, bottom: tableBorder, left: tableBorder, right: tableBorder };
    
    // Build the rows based on available ratings
    const ratingRows = [];
    
    // Add fatal flaw row for Tier 1 if applicable
    if (hasFatalFlaw) {
        ratingRows.push({ criterion: "Flood Plain Exposure", rating: "FATAL", notes: "10-year SFHA", isFatal: true });
    }
    
    const ratingMap = [
        { key: "parcelSize", label: "Parcel Size" },
        { key: "zoning", label: "Zoning" },
        { key: "floodPlain", label: "Flood Plain" },
        { key: "environmental", label: "Environmental" },
        { key: "substationDistance", label: "Substation Distance" },
        { key: "transmissionAccess", label: "Transmission Access" },
        { key: "gasInfrastructure", label: "Gas Infrastructure" },
        { key: "bessCompatibility", label: "BESS Compatibility" },
        { key: "solarViability", label: "Solar Viability" },
        { key: "taxIncentives", label: "Tax Incentives" },
        { key: "fiber", label: "Fiber" },
        { key: "expansionPotential", label: "Expansion Potential" },
        { key: "existingStructures", label: "Existing Structures" },
    ];
    
    for (const item of ratingMap) {
        if (ratings[item.key]) {
            ratingRows.push({
                criterion: item.label,
                rating: ratings[item.key].rating,
                notes: ratings[item.key].notes,
                isFatal: false
            });
        }
    }
    
    // Header row
    const headerRow = new TableRow({
        tableHeader: true,
        children: [
            new TableCell({
                width: { size: 2800, type: WidthType.DXA },
                borders: cellBorders,
                shading: { fill: "D5E8F0", type: ShadingType.CLEAR },
                children: [
                    new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: [new TextRun({ text: "Criterion", bold: true, size: 22, font: "Arial" })]
                    })
                ]
            }),
            new TableCell({
                width: { size: 2000, type: WidthType.DXA },
                borders: cellBorders,
                shading: { fill: "D5E8F0", type: ShadingType.CLEAR },
                children: [
                    new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: [new TextRun({ text: "Rating", bold: true, size: 22, font: "Arial" })]
                    })
                ]
            }),
            new TableCell({
                width: { size: 4560, type: WidthType.DXA },
                borders: cellBorders,
                shading: { fill: "D5E8F0", type: ShadingType.CLEAR },
                children: [
                    new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: [new TextRun({ text: "Notes", bold: true, size: 22, font: "Arial" })]
                    })
                ]
            })
        ]
    });
    
    // Data rows
    const dataRows = ratingRows.map(row => {
        return new TableRow({
            children: [
                new TableCell({
                    width: { size: 2800, type: WidthType.DXA },
                    borders: cellBorders,
                    children: [
                        new Paragraph({
                            children: [
                                new TextRun({
                                    text: row.isFatal ? row.criterion : row.criterion,
                                    bold: row.isFatal,
                                    size: 22,
                                    font: "Arial"
                                })
                            ]
                        })
                    ]
                }),
                new TableCell({
                    width: { size: 2000, type: WidthType.DXA },
                    borders: cellBorders,
                    shading: row.isFatal ? { fill: "FFEEEE", type: ShadingType.CLEAR } : undefined,
                    children: [
                        new Paragraph({
                            alignment: AlignmentType.CENTER,
                            children: [
                                new TextRun({
                                    text: row.rating,
                                    bold: row.isFatal,
                                    color: row.isFatal ? "CC0000" : "000000",
                                    size: 22,
                                    font: "Arial"
                                })
                            ]
                        })
                    ]
                }),
                new TableCell({
                    width: { size: 4560, type: WidthType.DXA },
                    borders: cellBorders,
                    children: [
                        new Paragraph({
                            children: [
                                new TextRun({
                                    text: row.notes,
                                    size: 22,
                                    font: "Arial"
                                })
                            ]
                        })
                    ]
                })
            ]
        });
    });
    
    return new Table({
        columnWidths: [2800, 2000, 4560],
        rows: [headerRow, ...dataRows]
    });
}

function createBulletList(items, reference) {
    return items.flatMap(item => [
        new Paragraph({
            numbering: { reference: reference, level: 0 },
            spacing: { before: 80, after: 80 },
            children: [
                new TextRun({ text: item.title + ": ", bold: true, size: 22, font: "Arial" }),
                new TextRun({ text: item.description, size: 22, font: "Arial" })
            ]
        })
    ]);
}

async function generateReport(data) {
    const doc = new Document({
        numbering: {
            config: [
                {
                    reference: "strengths-list",
                    levels: [{
                        level: 0,
                        format: LevelFormat.BULLET,
                        text: "•",
                        alignment: AlignmentType.LEFT,
                        style: { paragraph: { indent: { left: 720, hanging: 360 } } }
                    }]
                },
                {
                    reference: "concerns-list",
                    levels: [{
                        level: 0,
                        format: LevelFormat.BULLET,
                        text: "•",
                        alignment: AlignmentType.LEFT,
                        style: { paragraph: { indent: { left: 720, hanging: 360 } } }
                    }]
                },
                {
                    reference: "fatal-list",
                    levels: [{
                        level: 0,
                        format: LevelFormat.BULLET,
                        text: "•",
                        alignment: AlignmentType.LEFT,
                        style: { paragraph: { indent: { left: 720, hanging: 360 } } }
                    }]
                }
            ]
        },
        styles: {
            default: {
                document: {
                    run: { font: "Arial", size: 22 }
                }
            },
            paragraphStyles: [
                {
                    id: "Heading1",
                    name: "Heading 1",
                    basedOn: "Normal",
                    next: "Normal",
                    quickFormat: true,
                    run: { size: 32, bold: true, color: "2B5797", font: "Arial" },
                    paragraph: { spacing: { before: 360, after: 120 } }
                },
                {
                    id: "Heading2",
                    name: "Heading 2",
                    basedOn: "Normal",
                    next: "Normal",
                    quickFormat: true,
                    run: { size: 26, bold: true, color: "333333", font: "Arial" },
                    paragraph: { spacing: { before: 240, after: 80 } }
                },
                {
                    id: "Heading3",
                    name: "Heading 3",
                    basedOn: "Normal",
                    next: "Normal",
                    quickFormat: true,
                    run: { size: 24, bold: true, color: "444444", font: "Arial" },
                    paragraph: { spacing: { before: 200, after: 60 } }
                }
            ]
        },
        sections: [{
            properties: {
                page: {
                    margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
                }
            },
            children: [
                // Page Title
                new Paragraph({
                    heading: HeadingLevel.HEADING_1,
                    children: [new TextRun({ text: "PROPERTY REPORT CARD", bold: true, size: 36, font: "Arial" })]
                }),
                
                new Paragraph({ spacing: { after: 200 }, children: [] }),
                
                // Tier Box
                createTierBox(data.tierNumber, data.tierLabel),
                
                new Paragraph({ spacing: { after: 200 }, children: [] }),
                
                // Property Info Table
                createPropertyInfoTable(data),
                
                new Paragraph({ spacing: { after: 300 }, children: [] }),
                
                // Ratings Table
                createRatingsTable(data.ratings, data.hasFatalFlaw),
                
                new Paragraph({ spacing: { after: 300 }, children: [] }),
                
                // Assessment Summary
                new Paragraph({
                    heading: HeadingLevel.HEADING_2,
                    children: [new TextRun({ text: "Assessment Summary", bold: true })]
                }),
                new Paragraph({
                    spacing: { after: 200 },
                    children: [new TextRun({ text: data.assessmentSummary, size: 22, font: "Arial" })]
                }),
                
                // Key Strengths
                new Paragraph({
                    heading: HeadingLevel.HEADING_3,
                    children: [new TextRun({ text: "Key Strengths", bold: true })]
                }),
                ...createBulletList(data.keyStrengths, "strengths-list"),
                
                new Paragraph({ spacing: { after: 100 }, children: [] }),
                
                // Areas of Concern
                new Paragraph({
                    heading: HeadingLevel.HEADING_3,
                    children: [new TextRun({ text: "Areas of Concern", bold: true })]
                }),
                ...createBulletList(data.areasOfConcern, "concerns-list"),
                
                new Paragraph({ spacing: { after: 100 }, children: [] }),
                
                // Recommended Development Path
                new Paragraph({
                    heading: HeadingLevel.HEADING_3,
                    children: [new TextRun({ text: "Recommended Development Path", bold: true })]
                }),
                new Paragraph({
                    spacing: { after: 100 },
                    children: [
                        new TextRun({ text: "Primary: ", bold: true, size: 22, font: "Arial" }),
                        new TextRun({ text: data.primaryPath, size: 22, font: "Arial" })
                    ]
                }),
                new Paragraph({
                    spacing: { after: 200 },
                    children: [
                        new TextRun({ text: "Secondary: ", bold: true, size: 22, font: "Arial" }),
                        new TextRun({ text: data.secondaryPath, size: 22, font: "Arial" })
                    ]
                }),
            ]
        }]
    });
    
    const buffer = await Packer.toBuffer(doc);
    fs.writeFileSync('PropertyReportCard.docx', buffer);
    console.log('Report generated: PropertyReportCard.docx');
}

// Generate the report
generateReport(propertyData);
