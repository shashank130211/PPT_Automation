# Dynamic PowerPoint Automation Guide

## Overview
This system automatically updates your PowerPoint presentations whenever you update your Excel data file. The template stays the same—only the data changes.

---

## 📋 Files You Need

1. **Ppt.py** - The automation script (already configured)
2. **template.pptx** - Your PowerPoint template (you create this)
3. **data.xlsx** - Your Excel data file (you create this)

All three files must be in the same folder.

---

## 🎨 Step 1: Create Your PowerPoint Template

1. Open PowerPoint and design your presentation
2. Add text boxes, tables, and charts that will be updated dynamically
3. **IMPORTANT:** Name each dynamic element with a specific name:
   - Right-click the element → Click "Format Shape" (or "Edit Alternative Text…")
   - Go to "Name & Description" tab
   - Enter a unique name (e.g., "Title 1", "Sales Table", "Compliance Chart")
   - Click OK

4. Save the file as **template.pptx** in your folder

**Example Template Elements:**
- Text box named "Title 1" → will be filled from Excel
- Table named "Brand Table" → will be filled from Excel
- Chart named "Compliance Chart" → will be filled from Excel

---

## 📊 Step 2: Create Your Excel Data File

1. Create an Excel file with your data
2. Organize data in separate sheets (e.g., "Summary", "Brand_Summary", "Compliance")
3. Save as **data.xlsx** in your folder

**Example Structure:**
```
Sheet: Summary
├─ B2: "Q4 2024 Sales Report" (for Title)
├─ B3: "Brand Performance" (for Subtitle)

Sheet: Brand_Summary
├─ Columns: Brand, Revenue, Profit
├─ Row 1: Apple, $1M, $200K
├─ Row 2: Samsung, $800K, $150K

Sheet: Compliance
├─ Columns: Brand, Compliance %
├─ Row 1: Apple, 95%
├─ Row 2: Samsung, 87%
```

---

## ⚙️ Step 3: Configure the Mapping

Open **Ppt.py** and find the `PPT_MAPPING` section. This is where you tell the script what goes where.

### Configuration Examples:

#### Example 1: Update Text from Excel
```python
{
    "slide_index": 0,              # First slide (0-indexed)
    "shape_name": "Title 1",       # Name you gave to text box
    "sheet": "Summary",            # Excel sheet name
    "cell": "B2"                   # Excel cell (B2, C5, etc.)
}
```

#### Example 2: Update Table from Excel
```python
{
    "slide_index": 3,              # Slide number
    "shape_name": "Brand Table",   # Name of table in template
    "sheet": "Brand_Summary"       # Sheet with table data
}
```

#### Example 3: Update Chart from Excel
```python
{
    "slide_index": 5,                              # Slide number
    "shape_name": "Compliance Chart",              # Name of chart
    "sheet": "Compliance",                         # Excel sheet
    "category_col": "Brand",                       # X-axis column
    "value_cols": ["Compliance %", "Profit %"]    # Data columns
}
```

### How to Configure:

1. Open **Ppt.py**
2. Find this section:
   ```python
   PPT_MAPPING = {
       "text_placeholders": [
           # Add your text updates here
       ],
       "tables": [
           # Add your table updates here
       ],
       "charts": [
           # Add your chart updates here
       ]
   }
   ```

3. Uncomment the examples and customize them
4. Save the file

---

## 🚀 Usage

### Option 1: Generate Once
Generate a PowerPoint presentation from current Excel data:
```bash
python Ppt.py generate
```

**What happens:**
- Reads data from data.xlsx
- Updates template.pptx
- Saves as output_updated.pptx

### Option 2: Watch Mode (Recommended)
Continuously monitor Excel file and auto-update PowerPoint:
```bash
python Ppt.py watch
```

**What happens:**
- Watches data.xlsx for changes
- Every time you save Excel changes, PPT updates automatically
- Opens the updated PowerPoint in your default viewer
- Press Ctrl+C to stop watching

**Perfect workflow:**
1. Start: `python Ppt.py watch`
2. Open data.xlsx
3. Update data and save
4. PowerPoint auto-updates instantly! 🎉

### Option 3: View Setup Guide
```bash
python Ppt.py guide
```

---

## 🔍 How to Find Shape Names in Your Template

1. Open your **template.pptx** in PowerPoint
2. For each element you want to update:
   - Right-click the element (text box, table, chart)
   - Select "Edit Name" or "Format Shape"
   - Look for the "Name" field
   - Copy the exact name

3. Use that name in your PPT_MAPPING configuration

---

## 📝 Troubleshooting

### "Shape 'XYZ' not found"
- Check your shape name in template.pptx
- Make sure it exactly matches PPT_MAPPING configuration
- Ensure the shape is on the correct slide

### "Excel file not found"
- Make sure data.xlsx is in the same folder as Ppt.py
- File must be named exactly "data.xlsx"

### "Sheet 'Summary' not found"
- Check your Excel file has the sheet you specified
- Make sure the sheet name matches exactly (case-sensitive)

### PowerPoint doesn't open after update
- The script will try to open it automatically
- If not working, manually open output_updated.pptx

### Check Logs
All activity is logged in **ppt_generator.log**. If something fails, check this file for details.

---

## 💡 Tips & Best Practices

1. **Test First:** Start with a simple template and one text update, then expand
2. **Use Descriptive Names:** Name shapes clearly (not "TextBox1")
3. **Sheet Organization:** Use logical sheet names matching your template sections
4. **Keep Backup:** Back up your template.pptx before making changes
5. **Monitor Mode:** Use watch mode for iterative updates
6. **Check Logs:** If errors occur, check ppt_generator.log

---

## 📚 Example Full Configuration

Here's a complete example:

```python
PPT_MAPPING = {
    "text_placeholders": [
        {
            "slide_index": 0,
            "shape_name": "Title 1",
            "sheet": "Summary",
            "cell": "B2"
        },
        {
            "slide_index": 0,
            "shape_name": "Subtitle 2",
            "sheet": "Summary",
            "cell": "B3"
        }
    ],
    
    "tables": [
        {
            "slide_index": 3,
            "shape_name": "Brand Table",
            "sheet": "Brand_Summary"
        }
    ],
    
    "charts": [
        {
            "slide_index": 5,
            "shape_name": "Compliance Chart",
            "sheet": "Compliance",
            "category_col": "Brand",
            "value_cols": ["Compliance %", "Best Practice %"]
        }
    ]
}
```

---

## 🎯 Quick Start Checklist

- [ ] Created template.pptx with named elements
- [ ] Created data.xlsx with your data
- [ ] Configured PPT_MAPPING in Ppt.py
- [ ] Tested with `python Ppt.py generate`
- [ ] Checked output_updated.pptx looks correct
- [ ] Ready to use `python Ppt.py watch` for automation

---

## Support

Check **ppt_generator.log** for detailed error messages if something doesn't work.

Happy automating! 🚀
