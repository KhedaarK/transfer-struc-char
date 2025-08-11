# Excel to PowerPoint Organizational Chart Converter

A web-based tool that converts Excel files containing organizational hierarchy data into professional PowerPoint presentations with visual organizational charts.

## Features

- **Web-based Interface**: Modern, responsive web application with drag-and-drop file upload
- **Excel Support**: Handles .xlsx and .xls files
- **Automatic Hierarchy Detection**: Intelligently detects organizational levels from Excel columns
- **Professional Output**: Creates clean, professional PowerPoint presentations
- **Real-time Preview**: Preview your Excel data before conversion
- **Instant Download**: Get your PowerPoint file immediately after processing

## Installation

### Prerequisites

- Python 3.7 or higher
- pip (Python package installer)

### Setup

1. **Clone or download this repository**
   ```bash
   git clone <repository-url>
   cd cargill-enterprises-xlsx-pttx
   ```

2. **Install Python dependencies**
   ```bash
   pip install -r requirements.txt
   ```

3. **Run the application**
   ```bash
   python app.py
   ```

4. **Access the web interface**
   Open your browser and go to: `http://localhost:5001`

## Usage

### Web Interface

1. **Upload Excel File**: Drag and drop your Excel file or click "Choose File"
2. **Preview Data**: Review the detected structure and data
3. **Convert**: The system automatically processes your file
4. **Download**: Click the download button to get your PowerPoint presentation

### Command Line Interface

You can also use the converter directly from the command line:

```bash
python excel_to_pptx.py input_file.xlsx output_file.pptx
```

## Excel File Format

The converter expects Excel files with organizational hierarchy data. Here are the supported formats:

### Format 1: Level-based Columns
```
| Level 1 | Level 2 | Level 3 | Level 4 | Level 5 | Ownership | Country |
|---------|---------|---------|---------|---------|-----------|---------|
| Company | Division| Department| Region  | Office   | 0.75     | USA     |
| Company | Division| Department| Region  | Office   | 0.60     | Canada  |
```

### Format 2: Generic Columns
The system will automatically detect the first 5 columns as hierarchy levels:
```
| Column A | Column B | Column C | Column D | Column E |
|----------|----------|----------|----------|----------|
| Entity 1 | Sub-Entity 1 | Sub-Sub-Entity 1 | Region 1 | Office 1 |
| Entity 1 | Sub-Entity 1 | Sub-Sub-Entity 2 | Region 2 | Office 2 |
```

**Important**: Each row should represent a complete organizational path. The system will automatically deduplicate entities at each level.

### Supported Column Names
- **Hierarchy Levels**: Any column containing "level", "parent", "company", or "division"
- **Ownership**: Columns with "ownership" or "own" in the name
- **Country**: Columns with "country" in the name

## Output

The generated PowerPoint presentation includes:

1. **Title Slide**: Overview of the organizational chart
2. **Chart Slide**: Visual organizational chart with:
   - Professional blue boxes for each entity
   - Connecting lines showing hierarchy
   - Ownership percentages (if available)
   - Clean, readable layout

## File Structure

```
cargill-enterprises-xlsx-pttx/
├── app.py                 # Flask web application
├── excel_to_pptx.py       # Core conversion logic
├── requirements.txt       # Python dependencies
├── README.md             # This file
├── templates/
│   └── index.html        # Web interface template
├── uploads/              # Temporary upload directory
└── outputs/              # Generated PowerPoint files
```

## Configuration

### Web Application Settings

Edit `app.py` to modify:
- **Port**: Change the port number (default: 5000)
- **Upload limits**: Modify file size restrictions
- **Cleanup intervals**: Adjust automatic file cleanup timing

### Chart Appearance

Edit `excel_to_pptx.py` to customize:
- **Box dimensions**: Modify `box_width` and `box_height`
- **Spacing**: Adjust `level_spacing` and `entity_spacing`
- **Colors**: Change box colors and line styles
- **Font sizes**: Modify text formatting

## Troubleshooting

### Common Issues

1. **"No valid organizational data found"**
   - Ensure your Excel file has data in the first few columns
   - Check that cells are not empty or contain only whitespace

2. **"Missing entries in organizational chart"**
   - Make sure each row contains the complete organizational path
   - The system processes all levels in each row, not just the first non-empty level
   - Duplicate entities at the same level are automatically deduplicated

3. **"Error processing file"**
   - Verify the Excel file is not corrupted
   - Ensure the file is in .xlsx or .xls format
   - Check that you have write permissions in the output directory

3. **Web interface not loading**
   - Ensure Flask is installed: `pip install Flask`
   - Check that port 5000 is not in use
   - Verify all dependencies are installed

### File Permissions

Make sure the application has permission to:
- Read uploaded Excel files
- Write PowerPoint files to the outputs directory
- Create temporary files

## Development

### Adding New Features

1. **Custom Chart Styles**: Modify the `add_entity_box` method in `excel_to_pptx.py`
2. **Additional Data Fields**: Extend the entity parsing in `parse_excel`
3. **New Output Formats**: Add new export methods to the `OrgChartGenerator` class

### Testing

Test the application with various Excel file formats:
- Different column arrangements
- Various data types (text, numbers, dates)
- Large datasets
- Files with special characters

## Security Notes

- Change the `secret_key` in `app.py` for production use
- Implement proper file validation and sanitization
- Consider adding user authentication for production deployments
- Regularly clean up temporary files

## License

This project is provided as-is for educational and business use.

## Support

For issues or questions:
1. Check the troubleshooting section above
2. Review the Excel file format requirements
3. Ensure all dependencies are properly installed
4. Check file permissions and disk space

---

**Note**: This tool is designed for converting organizational hierarchy data. For complex organizational structures with multiple relationships, consider using specialized organizational chart software. 