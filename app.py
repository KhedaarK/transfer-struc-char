#!/usr/bin/env python3
"""
Flask Web Application for Flexible Excel to PowerPoint Organizational Chart Converter

This provides a web-based frontend for the flexible Excel to PowerPoint converter
with support for multiple chart types and filtering options.

Now includes React frontend API support with JSON chart data endpoints.
"""

from flask import Flask, render_template, request, send_file, jsonify, flash
from flask_cors import CORS
import os
import tempfile
import uuid
import json
import subprocess
from werkzeug.utils import secure_filename
from excel_to_pptx import FlexibleOrgChartGenerator, ImprovedOrgChartGenerator
import pandas as pd

app = Flask(__name__, static_folder='frontend/dist', static_url_path='')
app.secret_key = 'your-secret-key-here'  # Change this in production
CORS(app)  # Enable CORS for React dev server

# Configuration
UPLOAD_FOLDER = 'uploads'
OUTPUT_FOLDER = 'outputs'
ALLOWED_EXTENSIONS = {'xlsx', 'xls'}
DPI = 96  # Pixels per inch for conversion

# Session storage for uploaded files
file_sessions = {}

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

# ============================================================================
# NEW API ENDPOINTS FOR REACT FRONTEND
# ============================================================================

@app.route('/api/upload', methods=['POST'])
def api_upload():
    """Upload Excel file and return session ID for subsequent API calls"""
    if 'file' not in request.files:
        return jsonify({'error': 'No file selected'}), 400

    file = request.files['file']

    if file.filename == '':
        return jsonify({'error': 'No file selected'}), 400

    if file and allowed_file(file.filename):
        try:
            # Generate unique session ID
            session_id = str(uuid.uuid4())
            input_filename = secure_filename(file.filename)
            input_path = os.path.join(UPLOAD_FOLDER, f"{session_id}_{input_filename}")

            # Save uploaded file
            file.save(input_path)

            # Parse the file to extract options
            generator = ImprovedOrgChartGenerator()
            data = generator.parse_excel(input_path)

            if not data:
                os.remove(input_path)
                return jsonify({'error': 'No valid organizational data found in Excel file'}), 400

            # Extract unique values for filters
            entities = data.get('entities', {})
            jurisdictions = sorted(set(e.get('jurisdiction', '') for e in entities.values() if e.get('jurisdiction')))
            business_types = set()
            for e in entities.values():
                for bt in [e.get('business_type_1'), e.get('business_type_2'), e.get('business_type_3')]:
                    if bt:
                        business_types.add(bt)
            business_types = sorted(business_types)
            entity_names = sorted(entities.keys())

            # Store session data
            file_sessions[session_id] = {
                'file_path': input_path,
                'filename': input_filename,
                'data': data,
                'options': {
                    'jurisdictions': jurisdictions,
                    'businessTypes': business_types,
                    'entities': entity_names,
                    'totalEntities': len(entities),
                    'totalRelationships': len(data.get('ownership_relationships', []))
                }
            }

            return jsonify({
                'success': True,
                'sessionId': session_id,
                'filename': input_filename,
                'options': file_sessions[session_id]['options']
            })

        except Exception as e:
            import traceback
            import sys
            print("ERROR in api_upload:", file=sys.stderr)
            traceback.print_exc(file=sys.stderr)
            sys.stderr.flush()
            if 'input_path' in locals() and os.path.exists(input_path):
                os.remove(input_path)
            return jsonify({'error': f'Error processing file: {str(e)}'}), 500

    return jsonify({'error': 'Invalid file type. Please upload an Excel file (.xlsx or .xls)'}), 400


def validate_filter_inputs(chart_type, jurisdiction, business_type, entity_name, options):
    """Validate filter inputs and return helpful error if invalid"""

    if chart_type == 'jurisdiction' and not jurisdiction:
        return {
            'type': 'missing_filter',
            'message': 'Please select a jurisdiction to filter by',
            'suggestions': options.get('jurisdictions', [])[:10]
        }

    if chart_type == 'business' and not business_type:
        return {
            'type': 'missing_filter',
            'message': 'Please select a business type to filter by',
            'suggestions': options.get('businessTypes', [])[:10]
        }

    if chart_type == 'entity' and not entity_name:
        return {
            'type': 'missing_filter',
            'message': 'Please select an entity to focus on',
            'suggestions': options.get('entities', [])[:10]
        }

    if chart_type == 'combined' and not jurisdiction and not business_type:
        return {
            'type': 'missing_filter',
            'message': 'Please select at least one filter (jurisdiction or business type)',
            'suggestions': []
        }

    # Validate that selected values exist in options
    if jurisdiction and jurisdiction not in options.get('jurisdictions', []):
        return {
            'type': 'invalid_value',
            'message': f"Jurisdiction '{jurisdiction}' not found in dataset",
            'suggestions': options.get('jurisdictions', [])[:10]
        }

    if business_type and business_type not in options.get('businessTypes', []):
        return {
            'type': 'invalid_value',
            'message': f"Business type '{business_type}' not found in dataset",
            'suggestions': options.get('businessTypes', [])[:10]
        }

    if entity_name and entity_name not in options.get('entities', []):
        return {
            'type': 'invalid_value',
            'message': f"Entity '{entity_name}' not found in dataset",
            'suggestions': options.get('entities', [])[:10]
        }

    return None  # No validation errors


@app.route('/api/chart-data', methods=['GET'])
def api_chart_data():
    """Get chart data with positions for frontend rendering"""
    session_id = request.args.get('sessionId')
    chart_type = request.args.get('chartType', 'all')
    jurisdiction = request.args.get('jurisdiction', '')
    business_type = request.args.get('businessType', '')
    entity_name = request.args.get('entity', '')
    direction = request.args.get('direction', 'both')

    if not session_id or session_id not in file_sessions:
        return jsonify({'error': 'Invalid or expired session'}), 400

    session = file_sessions[session_id]
    data = session['data']

    try:
        # Validate filter inputs early
        validation_error = validate_filter_inputs(
            chart_type, jurisdiction, business_type, entity_name, session['options']
        )
        if validation_error:
            return jsonify({
                'success': False,
                'error': validation_error['message'],
                'errorType': validation_error['type'],
                'suggestions': validation_error.get('suggestions', [])
            }), 400

        generator = ImprovedOrgChartGenerator()
        generator.parsed_data = data

        # Get filtered chart data
        chart_data = generator.filter_entities(
            data,
            chart_type,
            filter=jurisdiction or business_type,
            jurisdiction=jurisdiction,
            business=business_type,
            entity=entity_name,
            direction=direction
        )

        # Handle partial/empty results gracefully
        # Multi-slide structures have _meta inside each slide, not at top level
        if chart_data and chart_data.get('is_multiple_slides'):
            total_entities = sum(
                len(slide.get('entities', []))
                for slide in chart_data.get('slides', [])
            )
            meta = {'entity_count': total_entities}
        else:
            meta = chart_data.get('_meta', {}) if chart_data else {}

        if not chart_data or meta.get('entity_count', 0) == 0:
            error_msg = meta.get('error_message', 'No entities found matching the specified criteria')
            suggestions = meta.get('suggestions', [])

            return jsonify({
                'success': False,
                'error': error_msg,
                'errorType': 'no_results',
                'suggestions': suggestions,
                'options': session['options']
            }), 400

        # Convert chart data to frontend format with positions
        frontend_data = convert_to_frontend_format(chart_data, generator)

        # Include warnings if entities exist but no relationships
        warnings = []
        if meta.get('has_orphan_entities'):
            warnings.append('Entities found but no ownership relationships connect them with current filter')

        return jsonify({
            'success': True,
            'chartData': frontend_data,
            'options': session['options'],
            'warnings': warnings
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({
            'success': False,
            'error': f'Error generating chart data: {str(e)}',
            'errorType': 'server_error'
        }), 500


def convert_to_frontend_format(chart_data, generator):
    """Convert internal chart data to frontend-friendly JSON format with pixel positions"""

    # Handle multi-slide vs single slide
    if chart_data.get('is_multiple_slides', False):
        slides = []
        for slide_data in chart_data.get('slides', []):
            slides.append(convert_slide_to_frontend(slide_data, generator))
        return {
            'isMultipleSlides': True,
            'baseTitle': chart_data.get('base_title', 'Structure Chart'),
            'slides': slides
        }
    else:
        return {
            'isMultipleSlides': False,
            'baseTitle': chart_data.get('title', 'Structure Chart'),
            'slides': [convert_slide_to_frontend(chart_data, generator)]
        }


def convert_slide_to_frontend(slide_data, generator):
    """Convert a single slide's data to frontend format"""
    entities = slide_data.get('entities', [])
    relationships = slide_data.get('relationships', [])
    tree_nodes = slide_data.get('tree_nodes', {})

    # Calculate positions using the generator
    positions, box_width, box_height = generator._calculate_improved_positions(entities, tree_nodes)

    box_w_px = box_width.inches * DPI
    box_h_px = box_height.inches * DPI

    # Build entity list with positions
    frontend_entities = []
    entity_id_map = {}  # Map entity_code to frontend entity

    for entity in entities:
        entity_id = entity['id']
        entity_code = entity.get('entity_code', entity['name'])

        if entity_id not in positions:
            continue

        pos = positions[entity_id]

        # Determine shape type
        shape_type = get_shape_type(entity.get('type', ''))

        frontend_entity = {
            'id': entity_id,
            'entityCode': entity_code,
            'name': entity.get('name', ''),
            'type': entity.get('type', ''),
            'jurisdiction': entity.get('jurisdiction', ''),
            'shapeType': shape_type,
            'position': {
                'x': pos['center_x'] * DPI,
                'y': pos['center_y'] * DPI,
                'left': pos['left'].inches * DPI,
                'top': pos['top'].inches * DPI,
                'width': box_w_px,
                'height': box_h_px
            },
            'level': pos['level']
        }
        frontend_entities.append(frontend_entity)
        entity_id_map[entity_code] = frontend_entity

    # Build connections with path data
    frontend_connections = []
    entity_code_to_id = {e.get('entity_code', e['name']): e['id'] for e in entities}

    # Pre-plan routes for accurate path data
    generator._preplan_all_routes(entities, relationships, positions, box_width, box_height)

    for rel in relationships:
        parent_code = rel['parent']
        child_code = rel['child']
        ownership = rel.get('ownership', 1.0)

        if parent_code not in entity_code_to_id or child_code not in entity_code_to_id:
            continue

        parent_id = entity_code_to_id[parent_code]
        child_id = entity_code_to_id[child_code]

        if parent_id not in positions or child_id not in positions:
            continue

        parent_pos = positions[parent_id]
        child_pos = positions[child_id]

        # Get pre-planned route
        planned_route = generator.planned_routes.get((parent_id, child_id), {})

        parent_x = parent_pos['center_x']
        parent_bottom = parent_pos['top'].inches + box_height.inches
        child_x = child_pos['center_x']
        child_top = child_pos['top'].inches

        route_y = planned_route.get('route_y', parent_bottom + 0.1)
        route_y2 = planned_route.get('route_y2', child_top - 0.08)
        lane_x = planned_route.get('lane_x', (parent_x + child_x) / 2)
        target_x = planned_route.get('target_x', child_x)

        # Build path points (5-segment orthogonal path)
        path = [
            {'x': parent_x * DPI, 'y': parent_bottom * DPI},  # Start at parent bottom
            {'x': parent_x * DPI, 'y': route_y * DPI},        # Drop to route_y
            {'x': lane_x * DPI, 'y': route_y * DPI},          # Horizontal to lane
            {'x': lane_x * DPI, 'y': route_y2 * DPI},         # Down to route_y2
            {'x': target_x * DPI, 'y': route_y2 * DPI},       # Horizontal to child
            {'x': target_x * DPI, 'y': child_top * DPI}       # Final drop to child
        ]

        # Calculate label position (midpoint of vertical lane segment)
        label_y = (route_y + route_y2) / 2

        frontend_connections.append({
            'id': f'conn_{parent_id}_{child_id}',
            'parentId': parent_id,
            'childId': child_id,
            'parentCode': parent_code,
            'childCode': child_code,
            'ownership': ownership * 100 if ownership <= 1 else ownership,
            'path': path,
            'labelPosition': {
                'x': lane_x * DPI,
                'y': label_y * DPI
            }
        })

    # Calculate bounds
    if frontend_entities:
        max_x = max(e['position']['left'] + e['position']['width'] for e in frontend_entities)
        max_y = max(e['position']['top'] + e['position']['height'] for e in frontend_entities)
        min_x = min(e['position']['left'] for e in frontend_entities)
        min_y = min(e['position']['top'] for e in frontend_entities)
    else:
        max_x, max_y, min_x, min_y = 1200, 800, 0, 0

    return {
        'title': slide_data.get('title', slide_data.get('slide_title', 'Structure Chart')),
        'entities': frontend_entities,
        'connections': frontend_connections,
        'bounds': {
            'width': max_x + 50,
            'height': max_y + 50,
            'minX': max(0, min_x - 50),
            'minY': max(0, min_y - 50)
        },
        'layout': {
            'boxWidth': box_w_px,
            'boxHeight': box_h_px
        }
    }


def get_shape_type(entity_type):
    """Map entity type to shape name"""
    type_lower = entity_type.lower() if entity_type else ''

    if 'disregarded' in type_lower or 'check-the-box' in type_lower or 'llc' in type_lower:
        return 'circle'
    elif 'partnership' in type_lower:
        return 'triangle'
    elif 'cfc' in type_lower or 'controlled foreign' in type_lower:
        return 'pentagon'
    elif 'branch' in type_lower:
        return 'diamond'
    elif 's-corp' in type_lower or 's corp' in type_lower or 'trust' in type_lower:
        return 'hexagon'
    else:
        return 'rectangle'


@app.route('/api/export/pptx', methods=['POST'])
def api_export_pptx():
    """Export chart to PPTX"""
    data = request.get_json()
    session_id = data.get('sessionId')
    chart_type = data.get('chartType', 'all')
    jurisdiction = data.get('jurisdiction', '')
    business_type = data.get('businessType', '')
    entity_name = data.get('entity', '')
    direction = data.get('direction', 'both')
    collapse_middle_levels = data.get('collapseMiddleLevels', False)

    if not session_id or session_id not in file_sessions:
        return jsonify({'error': 'Invalid or expired session'}), 400

    session = file_sessions[session_id]
    parsed_data = session['data']

    try:
        generator = ImprovedOrgChartGenerator()

        # Get filtered chart data
        chart_data = generator.filter_entities(
            parsed_data,
            chart_type,
            filter=jurisdiction or business_type,
            jurisdiction=jurisdiction,
            business=business_type,
            entity=entity_name,
            direction=direction
        )

        if not chart_data:
            return jsonify({'error': 'No entities found matching the specified criteria'}), 400

        # Generate output file
        output_filename = f"{session_id}_export.pptx"
        output_path = os.path.join(OUTPUT_FOLDER, output_filename)

        success = generator.create_presentation(
            chart_data,
            output_path,
            use_us_tax_shapes=True,
            collapse_middle_levels=collapse_middle_levels
        )

        if success:
            return jsonify({
                'success': True,
                'downloadUrl': f'/download/{output_filename}'
            })
        else:
            return jsonify({'error': 'Error creating presentation'}), 500

    except Exception as e:
        return jsonify({'error': f'Error exporting PPTX: {str(e)}'}), 500


@app.route('/api/export/pdf', methods=['POST'])
def api_export_pdf():
    """Export chart to PDF (via PPTX conversion)"""
    data = request.get_json()
    session_id = data.get('sessionId')
    chart_type = data.get('chartType', 'all')
    jurisdiction = data.get('jurisdiction', '')
    business_type = data.get('businessType', '')
    entity_name = data.get('entity', '')
    direction = data.get('direction', 'both')

    if not session_id or session_id not in file_sessions:
        return jsonify({'error': 'Invalid or expired session'}), 400

    session = file_sessions[session_id]
    parsed_data = session['data']

    try:
        generator = ImprovedOrgChartGenerator()

        # Get filtered chart data
        chart_data = generator.filter_entities(
            parsed_data,
            chart_type,
            filter=jurisdiction or business_type,
            jurisdiction=jurisdiction,
            business=business_type,
            entity=entity_name,
            direction=direction
        )

        if not chart_data:
            return jsonify({'error': 'No entities found matching the specified criteria'}), 400

        # Generate PPTX first
        pptx_filename = f"{session_id}_export.pptx"
        pptx_path = os.path.join(OUTPUT_FOLDER, pptx_filename)

        success = generator.create_presentation(chart_data, pptx_path, use_us_tax_shapes=True)

        if not success:
            return jsonify({'error': 'Error creating presentation'}), 500

        # Convert to PDF using LibreOffice (if available)
        pdf_filename = f"{session_id}_export.pdf"
        pdf_path = os.path.join(OUTPUT_FOLDER, pdf_filename)

        try:
            # Try LibreOffice conversion
            result = subprocess.run([
                'soffice', '--headless', '--convert-to', 'pdf',
                '--outdir', OUTPUT_FOLDER, pptx_path
            ], capture_output=True, timeout=60)

            # LibreOffice outputs with same name but .pdf extension
            expected_pdf = pptx_path.replace('.pptx', '.pdf')
            if os.path.exists(expected_pdf):
                if expected_pdf != pdf_path:
                    os.rename(expected_pdf, pdf_path)
                return jsonify({
                    'success': True,
                    'downloadUrl': f'/download/{pdf_filename}'
                })
            else:
                return jsonify({
                    'error': 'PDF conversion failed. LibreOffice may not be installed.',
                    'pptxDownloadUrl': f'/download/{pptx_filename}'
                }), 500

        except FileNotFoundError:
            return jsonify({
                'error': 'PDF conversion requires LibreOffice. Please install it or download PPTX instead.',
                'pptxDownloadUrl': f'/download/{pptx_filename}'
            }), 500
        except subprocess.TimeoutExpired:
            return jsonify({
                'error': 'PDF conversion timed out.',
                'pptxDownloadUrl': f'/download/{pptx_filename}'
            }), 500

    except Exception as e:
        return jsonify({'error': f'Error exporting PDF: {str(e)}'}), 500


@app.route('/api/options', methods=['GET'])
def api_options():
    """Get available filter options for a session"""
    session_id = request.args.get('sessionId')

    if not session_id or session_id not in file_sessions:
        return jsonify({'error': 'Invalid or expired session'}), 400

    return jsonify({
        'success': True,
        'options': file_sessions[session_id]['options']
    })


# Serve React app for any non-API routes
@app.route('/', defaults={'path': ''})
@app.route('/<path:path>')
def serve_react(path):
    """Serve React frontend"""
    if path and os.path.exists(os.path.join(app.static_folder or '', path)):
        return send_file(os.path.join(app.static_folder or '', path))
    else:
        index_path = os.path.join(app.static_folder or '', 'index.html')
        if os.path.exists(index_path):
            return send_file(index_path)
        else:
            # Fallback to old template if React not built
            return render_template('index.html')


if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5001) 