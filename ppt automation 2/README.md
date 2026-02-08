# Dynamic PowerPoint Automation

Automatically update PowerPoint presentations from Excel data. Keep your template unchanged—only the data updates!

## 🚀 Quick Start

### 1. Install Dependencies
```bash
pip install pandas python-pptx
```

### 2. Check Setup
```bash
python check_setup.py
```

### 3. Configure
- Create `template.pptx` - Your PowerPoint template with named shapes
- Create `data.xlsx` - Your data file
- Edit `Ppt.py` and configure `PPT_MAPPING`

### 4. Run
```bash
# Generate once
python Ppt.py generate

# Watch mode (auto-update when Excel changes)
python Ppt.py watch

# View setup guide
python Ppt.py guide
```

## 📁 Files Included

| File | Purpose |
|------|---------|
| `Ppt.py` | Main automation script |
| `template.pptx` | Your PowerPoint template (you create) |
| `data.xlsx` | Excel data source (you create) |
| `output_updated.pptx` | Generated presentation (auto-created) |
| `SETUP_GUIDE.md` | Detailed setup instructions |
| `CONFIGURATION_EXAMPLES.py` | Example configurations |
| `check_setup.py` | Verify your setup is correct |
| `ppt_generator.log` | Log file with details |

## 💡 How It Works

1. **Create Template**: Design your PPT and name each dynamic element
2. **Prepare Data**: Put data in Excel sheets
3. **Configure Mapping**: Tell the script what goes where
4. **Run Watch Mode**: Get real-time updates!

Every time you save your Excel file, the PowerPoint updates automatically.

## 🎯 Example Configuration

```python
PPT_MAPPING = {
    "text_placeholders": [
        {
            "slide_index": 0,
            "shape_name": "Title 1",
            "sheet": "Summary",
            "cell": "B2"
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
            "shape_name": "Chart 1",
            "sheet": "Data",
            "category_col": "Month",
            "value_cols": ["Sales", "Profit"]
        }
    ]
}
```

## 📚 Documentation

- **SETUP_GUIDE.md** - Complete setup instructions
- **CONFIGURATION_EXAMPLES.py** - Configuration templates
- **check_setup.py** - Verify everything is ready

## 🆘 Troubleshooting

### Missing files?
Run: `python check_setup.py`

### Setup help?
Run: `python Ppt.py guide`

### Something not working?
Check: `ppt_generator.log`

## ✨ Features

✅ **Dynamic Updates** - Change Excel, PPT updates instantly  
✅ **Template Preservation** - Your design stays the same  
✅ **Real-time Monitoring** - Watch mode auto-updates on file change  
✅ **Multiple Content Types** - Text, tables, charts  
✅ **Error Handling** - Detailed logging for troubleshooting  
✅ **Easy Configuration** - Simple Python dict-based mapping  
✅ **No Manual Steps** - Fully automated workflow  

## 🔧 Commands

```bash
python Ppt.py generate    # Generate PPT once
python Ppt.py watch       # Continuous monitoring
python Ppt.py guide       # Setup instructions
python check_setup.py     # Verify configuration
```

## 📞 Support

1. Check **ppt_generator.log** for errors
2. Run **python Ppt.py guide** for help
3. Review **SETUP_GUIDE.md** for details

---

**Ready to automate?** Start with `python Ppt.py guide` 🎉
