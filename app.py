#!/usr/bin/env python3
"""
Flask Web Application for Flexible Excel to PowerPoint Organizational Chart Converter

This provides a web-based frontend for the flexible Excel to PowerPoint converter
with support for multiple chart types and filtering options.
"""

from flask import Flask, render_template, request, send_file, jsonify, flash
import os
import tempfile
import uuid
from werkzeug.utils import secure_filename
from excel_to_pptx import FlexibleOrgChartGenerator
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
    """Main page with file upload form and chart options"""
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    """Handle file upload and conversion with flexible filtering"""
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
            
            # Save uploaded file
            file.save(input_path)
            
            # Get chart options from form
            chart_type = request.form.get('chart_type', 'all')
            jurisdiction = request.form.get('jurisdiction', '').strip()
            business_type = request.form.get('business_type', '').strip()
            entity_name = request.form.get('entity_name', '').strip()
            direction = request.form.get('direction', 'both')
            use_us_tax_shapes = True  # Always use US tax shapes
            
            # Generate output filename based on chart type
            output_filename = f"{unique_id}_org_chart.pptx"
            output_path = os.path.join(OUTPUT_FOLDER, output_filename)
            
            # Process the file with flexible generator
            generator = FlexibleOrgChartGenerator()
            data = generator.parse_excel(input_path)
            
            if not data:
                # Clean up uploaded file
                os.remove(input_path)
                return jsonify({'error': 'No valid organizational data found in Excel file'}), 400
            
            # Create chart based on type and filters
            chart_data = generator.filter_entities(
                data, 
                chart_type,
                filter=jurisdiction or business_type,  # For backward compatibility
                jurisdiction=jurisdiction,
                business=business_type,
                entity=entity_name,
                direction=direction
            )
            
            if not chart_data:
                # Clean up uploaded file
                os.remove(input_path)
                return jsonify({'error': 'No entities found matching the specified criteria'}), 400
            
            # Create presentation
            success = generator.create_presentation(chart_data, output_path, use_us_tax_shapes)
            
            if success:
                # Clean up uploaded file
                os.remove(input_path)
                
                # Handle both single slide and multi-slide data structures
                if chart_data.get('is_multiple_slides', False):
                    # Multi-slide structure
                    slides = chart_data.get('slides', [])
                    entity_count = sum(len(slide.get('entities', [])) for slide in slides)
                    relationship_count = sum(len(slide.get('relationships', [])) for slide in slides)
                    slide_count = len(slides)
                    base_title = chart_data.get('base_title', 'Multiple Slides')
                    
                    chart_description = {
                        'all': f'Complete Structure - {slide_count} slides ({entity_count} entities)',
                        'jurisdiction': f'{jurisdiction} Structure - {slide_count} slides ({entity_count} entities)',
                        'business': f'{business_type} Structure - {slide_count} slides ({entity_count} entities)',
                        'entity': f'{entity_name} - {direction.title()} - {slide_count} slides ({entity_count} entities)',
                        'combined': f'{jurisdiction} + {business_type} - {slide_count} slides ({entity_count} entities)'
                    }
                    
                    return jsonify({
                        'success': True,
                        'message': f'Successfully created {chart_description.get(chart_type, f"{base_title} - {slide_count} slides")}!',
                        'download_url': f'/download/{output_filename}',
                        'filename': output_filename,
                        'chart_type': chart_type,
                        'entity_count': entity_count,
                        'relationship_count': relationship_count,
                        'slide_count': slide_count,
                        'is_multiple_slides': True
                    })
                else:
                    # Single slide structure
                    entity_count = len(chart_data.get('entities', []))
                    relationship_count = len(chart_data.get('relationships', []))
                    
                    chart_description = {
                        'all': f'Complete Structure ({entity_count} entities)',
                        'jurisdiction': f'{jurisdiction} Structure ({entity_count} entities)',
                        'business': f'{business_type} Structure ({entity_count} entities)',
                        'entity': f'{entity_name} - {direction.title()} ({entity_count} entities)',
                        'combined': f'{jurisdiction} + {business_type} ({entity_count} entities)'
                    }
                    
                    return jsonify({
                        'success': True,
                        'message': f'Successfully created {chart_description.get(chart_type, "chart")}!',
                        'download_url': f'/download/{output_filename}',
                        'filename': output_filename,
                        'chart_type': chart_type,
                        'entity_count': entity_count,
                        'relationship_count': relationship_count,
                        'is_multiple_slides': False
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

@app.route('/preview', methods=['POST'])
def preview_data():
    """Simple preview endpoint - just validates the file"""
    if 'file' not in request.files:
        return jsonify({'error': 'No file selected'}), 400
    
    file = request.files['file']
    
    if file.filename == '':
        return jsonify({'error': 'No file selected'}), 400
    
    if file and allowed_file(file.filename):
        return jsonify({'success': True, 'message': 'File validated successfully'})
    
    return jsonify({'error': 'Invalid file type'}), 400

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