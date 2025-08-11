#!/usr/bin/env python3
"""
Flask Web Application for Excel to PowerPoint Organizational Chart Converter

This provides a web-based frontend for the Excel to PowerPoint converter.
"""

from flask import Flask, render_template, request, send_file, jsonify, flash
import os
import tempfile
import uuid
from werkzeug.utils import secure_filename
from excel_to_pptx import OrgChartGenerator
import pandas as pd

app = Flask(__name__)
app.secret_key = 'your-secret-key-here'  # Change this in production

# Configuration
UPLOAD_FOLDER = 'uploads'
OUTPUT_FOLDER = 'outputs'
ALLOWED_EXTENSIONS = {'xlsx', 'xls'}

# Create directories if they don't exist
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

def allowed_file(filename):
    """Check if file extension is allowed"""
    return '.' in filename and \
           filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

@app.route('/')
def index():
    """Main page with file upload form"""
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    """Handle file upload and conversion"""
    if 'file' not in request.files:
        return jsonify({'error': 'No file selected'}), 400
    
    file = request.files['file']
    
    if file.filename == '':
        return jsonify({'error': 'No file selected'}), 400
    
    if file and allowed_file(file.filename):
        try:
            # Generate unique filename
            unique_id = str(uuid.uuid4())
            input_filename = secure_filename(file.filename)
            input_path = os.path.join(UPLOAD_FOLDER, f"{unique_id}_{input_filename}")
            output_filename = f"{unique_id}_org_chart.pptx"
            output_path = os.path.join(OUTPUT_FOLDER, output_filename)
            
            # Save uploaded file
            file.save(input_path)
            
            # Process the file
            generator = OrgChartGenerator()
            entities = generator.parse_excel(input_path)
            
            if not entities:
                # Clean up uploaded file
                os.remove(input_path)
                return jsonify({'error': 'No valid organizational data found in Excel file'}), 400
            
            # Create presentation
            success = generator.create_presentation(entities, output_path)
            
            if success:
                # Clean up uploaded file
                os.remove(input_path)
                
                return jsonify({
                    'success': True,
                    'message': f'Successfully converted! Found {len(entities)} entities.',
                    'download_url': f'/download/{output_filename}',
                    'filename': output_filename
                })
            else:
                # Clean up files
                os.remove(input_path)
                if os.path.exists(output_path):
                    os.remove(output_path)
                return jsonify({'error': 'Error creating presentation'}), 500
                
        except Exception as e:
            # Clean up any files that might have been created
            if 'input_path' in locals() and os.path.exists(input_path):
                os.remove(input_path)
            if 'output_path' in locals() and os.path.exists(output_path):
                os.remove(output_path)
            
            return jsonify({'error': f'Error processing file: {str(e)}'}), 500
    
    return jsonify({'error': 'Invalid file type. Please upload an Excel file (.xlsx or .xls)'}), 400

@app.route('/download/<filename>')
def download_file(filename):
    """Download the generated PowerPoint file"""
    try:
        file_path = os.path.join(OUTPUT_FOLDER, filename)
        if os.path.exists(file_path):
            return send_file(file_path, as_attachment=True, download_name='org_chart.pptx')
        else:
            return jsonify({'error': 'File not found'}), 404
    except Exception as e:
        return jsonify({'error': f'Error downloading file: {str(e)}'}), 500

@app.route('/preview', methods=['POST'])
def preview_data():
    """Preview the Excel data structure"""
    if 'file' not in request.files:
        return jsonify({'error': 'No file selected'}), 400
    
    file = request.files['file']
    
    if file.filename == '':
        return jsonify({'error': 'No file selected'}), 400
    
    if file and allowed_file(file.filename):
        try:
            # Read Excel file to preview structure
            df = pd.read_excel(file)
            
            # Get basic info
            preview_data = {
                'rows': len(df),
                'columns': list(df.columns),
                'sample_data': df.head(5).fillna('').astype(str).to_dict('records'),
                'column_types': {str(k): str(v) for k, v in df.dtypes.to_dict().items()}
            }
            
            return jsonify(preview_data)
            
        except Exception as e:
            return jsonify({'error': f'Error reading file: {str(e)}'}), 500
    
    return jsonify({'error': 'Invalid file type'}), 400

@app.route('/cleanup', methods=['POST'])
def cleanup_files():
    """Clean up old files"""
    try:
        # Clean up files older than 1 hour
        import time
        current_time = time.time()
        
        # Clean uploads
        for filename in os.listdir(UPLOAD_FOLDER):
            file_path = os.path.join(UPLOAD_FOLDER, filename)
            if os.path.isfile(file_path):
                if current_time - os.path.getmtime(file_path) > 3600:  # 1 hour
                    os.remove(file_path)
        
        # Clean outputs
        for filename in os.listdir(OUTPUT_FOLDER):
            file_path = os.path.join(OUTPUT_FOLDER, filename)
            if os.path.isfile(file_path):
                if current_time - os.path.getmtime(file_path) > 3600:  # 1 hour
                    os.remove(file_path)
        
        return jsonify({'success': True, 'message': 'Cleanup completed'})
    except Exception as e:
        return jsonify({'error': f'Error during cleanup: {str(e)}'}), 500

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5001) 