#!/bin/bash

# Excel to PowerPoint Organizational Chart Converter Startup Script

echo "Starting Excel to PowerPoint Organizational Chart Converter..."
echo ""

# Check if Python is installed
if ! command -v python &> /dev/null; then
    echo "Error: Python is not installed or not in PATH"
    exit 1
fi

# Check if required packages are installed
echo "Checking dependencies..."
python -c "import flask, pandas, openpyxl, pptx" 2>/dev/null
if [ $? -ne 0 ]; then
    echo "Installing required packages..."
    pip install -r requirements.txt
fi

# Create necessary directories
mkdir -p uploads outputs

# Start the Flask application
echo "Starting web server..."
echo "Access the application at: http://localhost:5001"
echo "Press Ctrl+C to stop the server"
echo ""

python app.py 