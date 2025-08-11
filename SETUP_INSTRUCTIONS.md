# Quick Setup Guide

## 🚀 Get Started in 3 Steps

### 1. Install Dependencies
```bash
pip install -r requirements.txt
```

### 2. Start the Web Application

**On macOS/Linux:**
```bash
./start.sh
```

**On Windows:**
```bash
start.bat
```

**Or manually:**
```bash
python app.py
```

### 3. Open Your Browser
Go to: **http://localhost:5001**

## 📁 What You Get

- **Web Interface**: Beautiful, modern UI with drag-and-drop file upload
- **Command Line Tool**: Direct conversion with `python excel_to_pptx.py input.xlsx output.pptx`
- **Sample Data**: Test with `sample_org_chart.xlsx`

## 🎯 Features

✅ **Drag & Drop Upload** - Just drop your Excel file  
✅ **Real-time Preview** - See your data before conversion  
✅ **Automatic Detection** - Smart hierarchy detection  
✅ **Professional Output** - Clean PowerPoint presentations  
✅ **Instant Download** - Get your file immediately  

## 📊 Excel Format

Your Excel file should have organizational hierarchy data like this:

| Level 1 | Level 2 | Level 3 | Ownership | Country |
|---------|---------|---------|-----------|---------|
| Company | Division| Department| 0.75     | USA     |

## 🔧 Troubleshooting

**Port 5001 in use?** Edit `app.py` and change the port number.

**Import errors?** Try: `conda install python-pptx -c conda-forge`

**File not found?** Make sure your Excel file has data in the first few columns.

## 📞 Need Help?

Check the full `README.md` for detailed documentation and troubleshooting. 