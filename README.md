# 🚀 Unified Band Automation - 700 & 850 MHz Report Generator

## Overview
This unified automation system generates both 700 MHz and 850 MHz band reports for telecommunications sites with a single input. No more running separate scripts for each band!

## ✨ Key Features
- **Single Input**: Enter IP ID once, get both band reports automatically
- **Unified Processing**: Both 700 MHz and 850 MHz reports generated in sequence
- **Smart Configuration**: Band-specific settings automatically applied
- **Progress Tracking**: Clear progress indicators and success/failure reporting
- **Organized Output**: Reports saved in structured folders by site

## 🛠️ Requirements & Setup

### Quick Setup
Run the setup script to automatically prepare everything:
```bash
python setup.py
```

### Manual Setup
1. **Install Python packages:**
   ```bash
   pip install -r unified_requirements.txt
   ```

2. **Create folder structure:**
   ```
   Data_Auto_Optimized/
   ├── Input/
   │   ├── NEWSHEET.xlsx
   │   ├── 700/
   │   │   ├── input_templete_normal.docx
   │   │   └── input_templete_saturation.docx
   │   ├── 850/
   │   │   ├── input_templete_normal.docx
   │   │   └── input_templete_saturation.docx
   │   └── cluster/ (commented out as per original)
   └── output/
   ```

3. **Copy files:**
   - Copy `NEWSHEET.xlsx` from `700/Input/` or `850/Input/` to `Input/`
   - Copy **700 MHz templates** from `700/Input/normal/` to `Input/700/`
   - Copy **850 MHz templates** from `850/Input/normal/` to `Input/850/`
   - **Note:** Template names are same but content is different for each band!

## 📁 File Structure
```
Data_Auto_Optimized/
├── unified_automation.py          # Main unified automation script
├── unified_requirements.txt       # Python dependencies
├── README_Unified_Automation.md  # This file
├── Input/                         # Input files and templates
│   ├── NEWSHEET.xlsx             # Main data source
│   ├── 700/                      # 700 MHz band templates
│   │   ├── input_templete_normal.docx
│   │   └── input_templete_saturation.docx
│   ├── 850/                      # 850 MHz band templates
│   │   ├── input_templete_normal.docx
│   │   └── input_templete_saturation.docx
│   └── cluster/                  # Cluster templates (commented out as per original)
└── 700/ & 850/                   # Original separate scripts (kept for reference)
```

**Important:** Template names are identical but **content is different** for each band!

## 🚀 How to Use

### 1. Basic Usage
```bash
python unified_automation.py
```

### 2. Follow the Prompts
```
🚀 Unified Band Automation - 700 & 850 MHz Report Generator
============================================================

📋 Template Selection:
1. Normal templates (band-specific)
2. Cluster templates
Choose template type (1 or 2): 1

🎯 Using templates: normal (band-specific)

Enter number of sites to process: 2

--- Processing Site 1/2 ---
Enter IP ID for site 1: SITE001

============================================================
Processing Site IP ID: SITE001
============================================================
Output folder: E:\...\unified_output\SITE001
  Generating 700 MHz band report...
    Project type: NORMAL | Template: Input/normal/input_templete_normal.docx
    ✓ 700 MHz report saved: 700.docx
  Generating 850 MHz band report...
    Project type: NORMAL | Template: Input/normal/input_templete_normal.docx
    ✓ 850 MHz report saved: 850.docx

✓ Successfully generated both band reports for site SITE001
  Location: E:\...\unified_output\SITE001

--- Processing Site 2/2 ---
Enter IP ID for site 2: SITE002
...
```

### 3. Output Structure
```
unified_output/
├── SITE001/
│   ├── 700.docx          # 700 MHz band report
│   └── 850.docx          # 850 MHz band report
├── SITE002/
│   ├── 700.docx
│   └── 850.docx
└── ...
```

## 🔧 Configuration

### Band-Specific Settings
The system automatically applies the correct settings for each band:

| Setting | 700 MHz | 850 MHz |
|---------|---------|---------|
| Bandwidth | 10 MHz | 5 MHz |
| RSP ID | 18.2 | 21.2 |
| DLAT Range | 15.11-25.11 | 8.11-15.11 |
| ULAT Range | 5.00-12.00 | 5.11-12.00 |

### Template Selection
- **Normal Projects**: Uses `input_templete_normal.docx` from the respective band folder
- **Saturation Projects**: Uses `input_templete_saturation.docx` from the respective band folder
- **Band-Specific**: Each band uses its own templates (content differs even though names are same)
- **Cluster Templates**: Optional cluster templates available for special project types

### Template Mode Toggle
The system now supports **two template modes**:
1. **Normal Mode** (default): Uses band-specific templates from `Input/700/` and `Input/850/`
2. **Cluster Mode**: Uses cluster templates from `Input/cluster/`

You can choose the mode when running the automation!

## 📊 What Gets Generated

### 700 MHz Report
- Site configuration data from `Site ID_L700` columns
- ENB ID from `ENB Id_L700`
- EARFCN values from `EARFCN DL_L700` and `EARFCN UL_L700`
- Application ID from `Aplication ID-700`

### 850 MHz Report
- Site configuration data from `Site ID_L850` columns
- ENB ID from `ENB Id_L850`
- EARFCN values from `EARFCN DL_L850` and `EARFCN UL_L850`
- Application ID from `Aplication ID`

## 🎯 Benefits Over Separate Scripts

| Feature | Old Way | New Unified Way |
|---------|---------|-----------------|
| **Input Required** | 2 separate runs | 1 input, 2 reports |
| **Time** | ~2x longer | ~50% faster |
| **Maintenance** | Update 2 scripts | Update 1 script |
| **Error Handling** | Separate for each | Unified tracking |
| **Output Organization** | Scattered folders | Single site folder |

## 🚨 Troubleshooting

### Setup Issues

1. **"NEWSHEET.xlsx not found"**
   - Run `python setup.py` first
   - Copy `NEWSHEET.xlsx` from `700/Input/` or `850/Input/` to `Input/`

2. **"Input folder not found"**
   - Run `python setup.py` to create folder structure
   - Ensure you're in the correct directory

3. **Missing template files**
   - Run `python setup.py` to copy templates
   - Check `Input/normal/` folder contains required .docx files

### Runtime Issues

1. **File Not Found Errors**
   - Ensure `Input/NEWSHEET.xlsx` exists
   - Check template files are in correct locations

2. **Permission Errors**
   - Ensure output folder path is writable
   - Close any open Word documents

3. **Data Missing**
   - Verify IP ID exists in Excel sheets
   - Check all required columns are present

### Error Messages
- **✓**: Success
- **✗**: Error occurred
- **⚠**: Warning/partial success

## 🔄 Migration from Old Scripts

### If you want to keep using separate scripts:
- Keep the `700/` and `850/` folders
- Run them individually as before

### If you want to switch to unified:
- Use `unified_automation.py` for new reports
- Gradually migrate existing workflows

## 📝 Customization

### Changing Output Path
Edit this line in `unified_automation.py`:
```python
base_output_folder = r"E:\Part Time job\Report Gen Soft\Data_Automation\Outputs\unified_output"
```

### Adding New Bands
Add configuration to `band_configs` dictionary:
```python
'900': {
    'bandwidth': '20',
    'rsp_id': '25.0',
    # ... other settings
}
```

## 🤝 Support

For issues or questions:
1. Check the troubleshooting section above
2. Verify all input files are present
3. Ensure correct file paths and permissions

---

**Happy Automation! 🎉**
Generate both band reports with a single command!
