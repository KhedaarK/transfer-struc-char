#!/bin/bash

# Excel to PowerPoint Organizational Chart Converter Startup Script

echo "Starting Excel to PowerPoint Organizational Chart Converter..."
echo ""

# Get the directory where the script is located
SCRIPT_DIR="$( cd "$( dirname "${BASH_SOURCE[0]}" )" && pwd )"
cd "$SCRIPT_DIR"

# Check if Python is installed
if ! command -v python3 &> /dev/null; then
    echo "Error: Python 3 is not installed or not in PATH"
    exit 1
fi

# Check if virtual environment exists, create if not
if [ ! -d "venv" ]; then
    echo "Creating virtual environment..."
    python3 -m venv venv
fi

# Activate virtual environment
echo "Activating virtual environment..."
source venv/bin/activate

# Check if required packages are installed
echo "Checking dependencies..."
python -c "import flask, pandas, openpyxl, pptx" 2>/dev/null
if [ $? -ne 0 ]; then
    echo "Installing required packages..."
    pip install --upgrade pip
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