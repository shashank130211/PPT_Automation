# Example Configuration for PPT Automation
# This is an example of how to configure PPT_MAPPING
# Copy the examples you need and customize them

EXAMPLE_MAPPING = {
    "text_placeholders": [
        # ─────────────────────────────────────────────────────────
        # Example 1: Update a text box from a single Excel cell
        # ─────────────────────────────────────────────────────────
        # This will set the "Title 1" text box on slide 0
        # to the value from cell B2 in Summary sheet
        {
            "slide_index": 0,
            "shape_name": "Title 1",
            "sheet": "Summary",
            "cell": "B2"
        },
        
        # ─────────────────────────────────────────────────────────
        # Example 2: Update another text box (Subtitle)
        # ─────────────────────────────────────────────────────────
        {
            "slide_index": 0,
            "shape_name": "Subtitle 2",
            "sheet": "Summary",
            "cell": "B3"
        },
        
        # ─────────────────────────────────────────────────────────
        # Example 3: Update text on a different slide
        # ─────────────────────────────────────────────────────────
        # {
        #     "slide_index": 2,
        #     "shape_name": "Report Date",
        #     "sheet": "Summary",
        #     "cell": "D2"
        # },
    ],

    "tables": [
        # ─────────────────────────────────────────────────────────
        # Example 1: Update an entire table from Excel sheet
        # ─────────────────────────────────────────────────────────
        # The entire "Brand_Summary" sheet data will fill the table
        # Headers from Excel become table headers
        # {
        #     "slide_index": 3,
        #     "shape_name": "Brand Table",
        #     "sheet": "Brand_Summary"
        # },
        
        # ─────────────────────────────────────────────────────────
        # Example 2: Another table example
        # ─────────────────────────────────────────────────────────
        # {
        #     "slide_index": 4,
        #     "shape_name": "Sales Table",
        #     "sheet": "Monthly_Sales"
        # },
    ],

    "charts": [
        # ─────────────────────────────────────────────────────────
        # Example 1: Update a chart with categories and values
        # ─────────────────────────────────────────────────────────
        # Category column will be X-axis, value columns will be data series
        # {
        #     "slide_index": 5,
        #     "shape_name": "Compliance Chart",
        #     "sheet": "Compliance",
        #     "category_col": "Brand",
        #     "value_cols": ["Compliance %", "Best Practice %"]
        # },
        
        # ─────────────────────────────────────────────────────────
        # Example 2: Another chart with single value
        # ─────────────────────────────────────────────────────────
        # {
        #     "slide_index": 6,
        #     "shape_name": "Revenue Chart",
        #     "sheet": "Sales_Data",
        #     "category_col": "Month",
        #     "value_cols": ["Revenue"]
        # },
        
        # ─────────────────────────────────────────────────────────
        # Example 3: Chart with multiple values
        # ─────────────────────────────────────────────────────────
        # {
        #     "slide_index": 7,
        #     "shape_name": "Performance Chart",
        #     "sheet": "Performance",
        #     "category_col": "Department",
        #     "value_cols": ["Target", "Actual", "Variance"]
        # },
    ]
}

# ═══════════════════════════════════════════════════════════════
# HOW TO USE THIS FILE:
# ═══════════════════════════════════════════════════════════════
#
# 1. Copy the examples you need
# 2. Paste them into the PPT_MAPPING section in Ppt.py
# 3. Customize:
#    - "slide_index" - which slide (0 = first slide)
#    - "shape_name" - name of the element in your template
#    - "sheet" - name of Excel sheet
#    - "cell" - Excel cell reference (for text only)
#    - "category_col" - X-axis column (for charts)
#    - "value_cols" - data columns (for charts/tables)
#
# ═══════════════════════════════════════════════════════════════

# ═══════════════════════════════════════════════════════════════
# STEP-BY-STEP: Getting Shape Names from Your Template
# ═══════════════════════════════════════════════════════════════
#
# 1. Open template.pptx in PowerPoint
# 2. Click on a shape you want to update (text box, table, chart)
# 3. Right-click → "Format Shape" (or similar menu)
# 4. Look for "Name" field (usually in "Name & Description" tab)
# 5. Copy the exact name
# 6. Paste into "shape_name" in your mapping
#
# Example:
#   Template has a text box named: "Title 1"
#   → Use: "shape_name": "Title 1"
#
# ═══════════════════════════════════════════════════════════════

# ═══════════════════════════════════════════════════════════════
# EXCEL REFERENCE
# ═══════════════════════════════════════════════════════════════
#
# Cell reference format: [Column][Row]
#
# Examples:
#   A1 = First column, first row
#   B2 = Second column, second row
#   C5 = Third column, fifth row
#   Z100 = Last column area, row 100
#
# Note: Row 1 is typically headers, data starts at row 2
#
# ═══════════════════════════════════════════════════════════════

# ═══════════════════════════════════════════════════════════════
# WORKFLOW EXAMPLE
# ═══════════════════════════════════════════════════════════════
#
# File Structure:
#   C:\Users\Your\Path\
#   ├─ Ppt.py                (the script)
#   ├─ template.pptx         (your template)
#   ├─ data.xlsx             (your data)
#   └─ output_updated.pptx   (generated file)
#
# Template.pptx has:
#   Slide 0: Title text box named "Title 1"
#   Slide 0: Subtitle text box named "Subtitle 2"
#   Slide 3: Table named "Brand Table"
#   Slide 5: Chart named "Compliance Chart"
#
# Data.xlsx has:
#   Sheet "Summary": B2="Q4 Report", B3="Brand Performance"
#   Sheet "Brand_Summary": Columns=[Brand, Revenue, Profit]
#   Sheet "Compliance": Columns=[Brand, Compliance %]
#
# Configuration:
#   {
#       "slide_index": 0,
#       "shape_name": "Title 1",
#       "sheet": "Summary",
#       "cell": "B2"
#   }
#
# Result: "Q4 Report" fills the title text box
#
# ═══════════════════════════════════════════════════════════════

# ═══════════════════════════════════════════════════════════════
# RUNNING THE AUTOMATION
# ═══════════════════════════════════════════════════════════════
#
# Generate once:
#   python Ppt.py generate
#   → Reads data.xlsx, updates template.pptx, saves output_updated.pptx
#
# Watch mode (RECOMMENDED):
#   python Ppt.py watch
#   → Watches data.xlsx for changes
#   → Auto-updates output_updated.pptx whenever Excel is saved
#   → Press Ctrl+C to stop
#
# View guide:
#   python Ppt.py guide
#   → Shows helpful setup instructions
#
# ═══════════════════════════════════════════════════════════════
