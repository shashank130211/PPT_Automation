import os
import logging
import pandas as pd
import time
from pathlib import Path
from datetime import datetime
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.util import Pt, Inches
import subprocess
import sys

# --------------------------------------------------
# CONFIG
# --------------------------------------------------

BASE_DIR = os.getcwd()
EXCEL_PATH = os.path.join(BASE_DIR, "data.xlsx")
PPT_TEMPLATE_PATH = os.path.join(BASE_DIR, "template.pptx")
OUTPUT_PPT_PATH = os.path.join(BASE_DIR, "output_updated.pptx")
LOG_PATH = os.path.join(BASE_DIR, "ppt_generator.log")

# ========== DEFINE YOUR MAPPING HERE ==========
# This is where you configure which Excel data goes where in your template

PPT_MAPPING = {
    "text_placeholders": [
        # Example: Update title from Excel
        # NOTE: Uncomment and configure after adding named shapes to your template
        # {
        #     "slide_index": 0,
        #     "shape_name": "Title 1",
        #     "sheet": "Summary",
        #     "cell": "A2"
        # },
        # {
        #     "slide_index": 0,
        #     "shape_name": "Subtitle 2",
        #     "sheet": "Summary",
        #     "cell": "B2"
        # },
    ],

    "tables": [
        # Example: Update table from Excel sheet
        # NOTE: Uncomment and configure after adding named shapes to your template
        # {
        #     "slide_index": 3,
        #     "shape_name": "Brand Table",
        #     "sheet": "Brand_Summary"
        # }
    ],

    "charts": [
        # Example: Update chart from Excel
        # {
        #     "slide_index": 5,
        #     "shape_name": "Compliance Chart",
        #     "sheet": "Compliance",
        #     "category_col": "Brand",
        #     "value_cols": ["Compliance %", "Best Practice %"]
        # }
    ]
}

# --------------------------------------------------
# LOGGING SETUP
# --------------------------------------------------

logging.basicConfig(
    filename=LOG_PATH,
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s"
)
logger = logging.getLogger(__name__)

def log_with_console(message, level="info"):
    """Log to both file and console"""
    if level == "info":
        logger.info(message)
        print(f"ℹ️  {message}")
    elif level == "error":
        logger.error(message)
        print(f"❌ {message}", file=sys.stderr)
    elif level == "success":
        logger.info(message)
        print(f"✅ {message}")

# --------------------------------------------------
# HELPERS
# --------------------------------------------------

def load_excel(path):
    """Load Excel file with error handling"""
    try:
        log_with_console(f"Loading Excel: {path}")
        if not os.path.exists(path):
            raise FileNotFoundError(f"Excel file not found: {path}")
        return pd.ExcelFile(path, engine="openpyxl")
    except Exception as e:
        log_with_console(f"Failed to load Excel: {str(e)}", "error")
        raise

def load_presentation(path):
    """Load PowerPoint template"""
    try:
        log_with_console(f"Loading PPT template: {path}")
        if not os.path.exists(path):
            raise FileNotFoundError(f"PPT template not found: {path}")
        return Presentation(path)
    except Exception as e:
        log_with_console(f"Failed to load PPT: {str(e)}", "error")
        raise

def get_shape_by_name(slide, name):
    """Find shape by name in slide"""
    for shape in slide.shapes:
        if hasattr(shape, "name") and shape.name == name:
            return shape
    raise ValueError(f"Shape '{name}' not found in slide")

def get_file_hash(filepath):
    """Get file modification time as a simple hash"""
    if os.path.exists(filepath):
        return os.path.getmtime(filepath)
    return None

# --------------------------------------------------
# UPDATE TEXT
# --------------------------------------------------

def update_text(prs, excel, config):
    """Update text placeholders from Excel cell values"""
    for item in config:
        try:
            slide = prs.slides[item["slide_index"]]
            shape = get_shape_by_name(slide, item["shape_name"])
            
            df = excel.parse(item["sheet"])
            value = df.at[
                int(item["cell"][1:]) - 1,
                ord(item["cell"][0].upper()) - 65
            ]
            shape.text = str(value)
            log_with_console(f"Updated text: {item['shape_name']} = {value}")
        except Exception as e:
            log_with_console(f"Error updating text {item['shape_name']}: {str(e)}", "error")

# --------------------------------------------------
# UPDATE TABLES
# --------------------------------------------------

def update_table(prs, excel, config):
    """Update table from Excel sheet data"""
    for item in config:
        try:
            slide = prs.slides[item["slide_index"]]
            table_shape = get_shape_by_name(slide, item["shape_name"])
            table = table_shape.table

            df = excel.parse(item["sheet"])

            # Update headers
            for c in range(min(len(df.columns), len(table.columns))):
                table.cell(0, c).text = str(df.columns[c])

            # Update rows
            for r in range(min(len(df), len(table.rows) - 1)):
                for c in range(min(len(df.columns), len(table.columns))):
                    table.cell(r + 1, c).text = str(df.iloc[r, c])
            
            log_with_console(f"Updated table: {item['shape_name']} ({len(df)} rows)")
        except Exception as e:
            log_with_console(f"Error updating table {item['shape_name']}: {str(e)}", "error")

# --------------------------------------------------
# UPDATE CHARTS
# --------------------------------------------------

def update_chart(prs, excel, config):
    """Update chart from Excel sheet data"""
    for item in config:
        try:
            slide = prs.slides[item["slide_index"]]
            chart_shape = get_shape_by_name(slide, item["shape_name"])
            chart = chart_shape.chart

            df = excel.parse(item["sheet"])
            chart_data = CategoryChartData()
            chart_data.categories = df[item["category_col"]].tolist()

            for col in item["value_cols"]:
                chart_data.add_series(col, df[col].tolist())

            chart.replace_data(chart_data)
            log_with_console(f"Updated chart: {item['shape_name']}")
        except Exception as e:
            log_with_console(f"Error updating chart {item['shape_name']}: {str(e)}", "error")

# --------------------------------------------------
# MAIN GENERATION
# --------------------------------------------------

def generate_ppt():
    """Generate/Update PowerPoint from Excel data"""
    try:
        log_with_console(f"Starting PPT generation at {datetime.now()}")
        
        excel = load_excel(EXCEL_PATH)
        prs = load_presentation(PPT_TEMPLATE_PATH)

        # Update all components
        if PPT_MAPPING["text_placeholders"]:
            update_text(prs, excel, PPT_MAPPING["text_placeholders"])
        
        if PPT_MAPPING["tables"]:
            update_table(prs, excel, PPT_MAPPING["tables"])
        
        if PPT_MAPPING["charts"]:
            update_chart(prs, excel, PPT_MAPPING["charts"])

        # Save presentation
        prs.save(OUTPUT_PPT_PATH)
        log_with_console(f"PPT saved to: {OUTPUT_PPT_PATH}", "success")
        return True

    except Exception as e:
        log_with_console(f"Failed to generate PPT: {str(e)}", "error")
        return False

# --------------------------------------------------
# FILE MONITORING
# --------------------------------------------------

def watch_and_update(check_interval=5):
    """
    Monitor Excel file for changes and regenerate PPT
    
    Args:
        check_interval: Seconds between file checks (default: 5 seconds)
    """
    last_hash = None
    regenerations = 0

    print("\n" + "="*60)
    print("📊 DYNAMIC PPT AUTOMATION STARTED")
    print("="*60)
    print(f"📁 Watching: {EXCEL_PATH}")
    print(f"📄 Template: {PPT_TEMPLATE_PATH}")
    print(f"✨ Output: {OUTPUT_PPT_PATH}")
    print(f"⏱️  Check interval: {check_interval} seconds")
    print("Press Ctrl+C to stop...")
    print("="*60 + "\n")

    try:
        while True:
            current_hash = get_file_hash(EXCEL_PATH)
            
            if current_hash != last_hash:
                if last_hash is not None:  # Skip first check
                    regenerations += 1
                    log_with_console(f"\n✨ Excel file changed! (Change #{regenerations})")
                    
                    # Small delay to ensure file is not still being written
                    time.sleep(2)
                    
                    if generate_ppt():
                        log_with_console("Opening PowerPoint...")
                        try:
                            os.startfile(OUTPUT_PPT_PATH)  # Windows only
                        except:
                            pass
                
                last_hash = current_hash

            time.sleep(check_interval)

    except KeyboardInterrupt:
        print("\n" + "="*60)
        print(f"✋ Monitoring stopped. ({regenerations} updates generated)")
        print("="*60)

# --------------------------------------------------
# SETUP GUIDE
# --------------------------------------------------

def print_setup_guide():
    """Print instructions for setting up the automation"""
    guide = """
╔═══════════════════════════════════════════════════════════════╗
║          DYNAMIC PPT AUTOMATION - SETUP GUIDE                 ║
╚═══════════════════════════════════════════════════════════════╝

📋 REQUIRED FILES:
   1. data.xlsx        - Your data file (same folder as this script)
   2. template.pptx    - Your PowerPoint template (same folder)

⚙️  CONFIGURATION STEPS:

   1. CREATE YOUR TEMPLATE:
      - Open PowerPoint and create your presentation template
      - Add PLACEHOLDER SHAPES with specific NAMES for dynamic content
      - Save as: template.pptx (in this folder)

   2. CREATE YOUR DATA FILE:
      - Create an Excel file with your data
      - Organize data in sheets (e.g., "Summary", "Brand_Summary")
      - Save as: data.xlsx (in this folder)

   3. CONFIGURE THE MAPPING:
      - Open this script (Ppt.py)
      - Find the PPT_MAPPING section
      - Define what goes where:

      EXAMPLE - Update text from Excel:
      {
          "slide_index": 0,           # Slide number (0-indexed)
          "shape_name": "Title 1",    # Name of text box in template
          "sheet": "Summary",         # Name of Excel sheet
          "cell": "B2"               # Cell reference (e.g., B2, C5)
      }

      EXAMPLE - Update a table:
      {
          "slide_index": 3,
          "shape_name": "Brand Table",
          "sheet": "Brand_Summary"
      }

      EXAMPLE - Update a chart:
      {
          "slide_index": 5,
          "shape_name": "Compliance Chart",
          "sheet": "Compliance",
          "category_col": "Brand",          # Column for X-axis
          "value_cols": ["Compliance %"]    # Columns for values
      }

   4. GET SHAPE NAMES FROM TEMPLATE:
      - Open template.pptx
      - Right-click shape → Format Shape → Name & Description
      - Copy the exact name to your mapping

🚀 RUNNING THE AUTOMATION:

   ONE-TIME GENERATION:
   → Run: python Ppt.py generate

   CONTINUOUS MONITORING:
   → Run: python Ppt.py watch
   → Edit and save data.xlsx
   → PowerPoint auto-updates!

📝 LOGS:
   Check ppt_generator.log for details and errors.

"""
    print(guide)

# --------------------------------------------------
# RUN / MAIN
# --------------------------------------------------

if __name__ == "__main__":
    import sys
    
    if len(sys.argv) > 1:
        command = sys.argv[1].lower()
        
        if command == "watch":
            watch_and_update(check_interval=5)
        elif command == "generate":
            generate_ppt()
        elif command == "guide":
            print_setup_guide()
        else:
            print(f"Unknown command: {command}")
            print("\nUsage:")
            print("  python Ppt.py generate  → Generate PPT once")
            print("  python Ppt.py watch     → Monitor Excel and auto-update")
            print("  python Ppt.py guide     → Show setup instructions")
    else:
        # Default: Generate PPT once
        print("\n" + "="*60)
        print("Generating PowerPoint presentation...")
        print("="*60)
        if generate_ppt():
            print("\n✅ PPT generated successfully!")
            print(f"📁 Output: {OUTPUT_PPT_PATH}")
            print("\nFor continuous monitoring, run: python Ppt.py watch")
            print("For setup guide, run: python Ppt.py guide")
        else:
            print("\n❌ PPT generation failed. Check logs.")

