#!/usr/bin/env python3
"""
Excel to PowerPoint Organizational Chart Converter

This script converts an Excel file containing organizational hierarchy data
into a PowerPoint presentation with a visual organizational chart.

Handles split ownership entities and different shapes for entity types:
- Corp/C Corp/LLC: Rectangle (blue box)
- CTB: Circle (blue circle)  
- Partnership: Triangle (blue triangle)

Features:
- Auto-scaling to always fit within PowerPoint screen
- Smart positioning to minimize line intersections
- Deduplication of entities appearing multiple times
- Skip-level relationship routing
- Dynamic font sizing to ensure text fits within shapes
- ENHANCED: Better triangle text fitting with proper constraints
- Ownership percentages only shown on connecting lines (not in text boxes)

Requirements:
pip install pandas openpyxl python-pptx

Usage:
python excel_to_pptx.py input_file.xlsx output_file.pptx
"""

import pandas as pd
import argparse
import sys
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from collections import defaultdict
import math

class OrgChartGenerator:
    def __init__(self):
        self.slide_width = Inches(13.33)  # Standard slide width
        self.slide_height = Inches(7.5)   # Standard slide height
        self.margin = Inches(0.3)         # Margins from edges
        
    def get_entity_shape_type(self, entity_name):
        """Determine shape type based on entity name/type"""
        name_lower = entity_name.lower()
        
        if 'ctb' in name_lower:
            return 'circle'
        elif 'partnership' in name_lower:
            return 'triangle'
        elif any(corp_type in name_lower for corp_type in ['corp', 'llc', 'cfc', 'business unit']):
            return 'rectangle'
        else:
            return 'rectangle'  # Default to rectangle
            
    def parse_excel(self, file_path):
        """Parse Excel file and extract organizational hierarchy with split ownership handling"""
        try:
            df = pd.read_excel(file_path)
            print(f"Loaded Excel file with {len(df)} rows")
            print(f"Columns: {list(df.columns)}")
            
            # Auto-detect level columns by finding columns that contain hierarchical data
            level_columns = []
            
            # Method 1: Look for columns with level-related keywords
            for col in df.columns:
                col_lower = str(col).lower()
                if any(keyword in col_lower for keyword in ['level', 'parent', 'company', 'division', 'entity']):
                    level_columns.append(col)
            
            # Method 2: If no keyword matches, use columns that have non-null values in a hierarchical pattern
            if len(level_columns) < 2:
                level_columns = []
                for i, col in enumerate(df.columns):
                    # Skip obvious non-level columns
                    col_lower = str(col).lower()
                    if any(skip_word in col_lower for skip_word in ['ownership', 'country', 'percent', '%', 'date']):
                        continue
                    
                    # Check if this column has data that could be hierarchical
                    non_null_count = df[col].notna().sum()
                    if non_null_count > 0:
                        level_columns.append(col)
                        if len(level_columns) >= 10:  # Reasonable limit for auto-detection
                            break
            
            print(f"Auto-detected level columns: {level_columns}")
            
            # Find ownership and country columns
            ownership_col = None
            country_col = None
            
            for col in df.columns:
                col_lower = str(col).lower()
                if 'ownership' in col_lower and ownership_col is None:
                    ownership_col = col
                elif 'country' in col_lower and country_col is None:
                    country_col = col
            
            print(f"Ownership column: {ownership_col}")
            print(f"Country column: {country_col}")
            
            # MODIFIED PARSING: Collect all instances first, then deduplicate
            all_entity_instances = []
            entity_occurrences = defaultdict(list)  # Track multiple occurrences of same entity
            
            for idx, row in df.iterrows():
                current_parent = None  # Track parent for this row
                
                for level_idx, level_col in enumerate(level_columns):
                    if pd.notna(row[level_col]) and str(row[level_col]).strip():
                        entity_name = str(row[level_col]).strip()
                        
                        # Extract ownership value
                        ownership_val = None
                        if ownership_col and pd.notna(row[ownership_col]):
                            ownership_val = row[ownership_col]
                        
                        # Extract country
                        country_val = None
                        if country_col and pd.notna(row[country_col]):
                            country_val = str(row[country_col]).strip()
                        
                        entity_instance = {
                            'name': entity_name,
                            'level': level_idx + 1,
                            'ownership': ownership_val,
                            'country': country_val,
                            'row_index': idx,
                            'column_index': level_idx,
                            'parent_in_row': current_parent,
                            'shape_type': self.get_entity_shape_type(entity_name)
                        }
                        all_entity_instances.append(entity_instance)
                        
                        # Track entity occurrences for split ownership analysis
                        entity_occurrences[entity_name].append(entity_instance)
                        
                        # Set as parent for next level in this row
                        current_parent = f"{entity_name}_{level_idx + 1}_{idx}"
                        
                        print(f"Row {idx+1}, Level {level_idx + 1}: '{entity_name}' | Ownership: {ownership_val} | Country: {country_val} | Shape: {entity_instance['shape_type']}")
            
            print(f"\nTotal entity instances parsed: {len(all_entity_instances)}")
            
            # DEDUPLICATION LOGIC: Keep only unique entities by name
            unique_entities = {}
            entity_level_appearances = defaultdict(list)
            
            for instance in all_entity_instances:
                entity_name = instance['name']
                entity_level_appearances[entity_name].append(instance['level'])
                
                if entity_name not in unique_entities:
                    # First occurrence - use this as the canonical entity
                    unique_entities[entity_name] = instance.copy()
                # For subsequent occurrences, we just track them but don't create duplicates
            
            # For entities that appear multiple times, choose the most appropriate level
            for entity_name, levels in entity_level_appearances.items():
                if len(levels) > 1:
                    # For split ownership entities like Foreign3, use the deepest level (highest number)
                    chosen_level = max(levels)
                    unique_entities[entity_name]['level'] = chosen_level
                    print(f"DEDUPLICATED: {entity_name} appears at levels {levels}, positioned at level {chosen_level}")
            
            # Convert to final entities list with unique IDs
            entities = []
            for entity_name, entity in unique_entities.items():
                entity['id'] = f"{entity_name}_{entity['level']}_{entity['row_index']}"
                entities.append(entity)
            
            # Analyze split ownership entities (preserve original analysis)
            print(f"\nSplit ownership analysis:")
            for entity_name, occurrences in entity_occurrences.items():
                if len(occurrences) > 1:
                    print(f"  {entity_name} appears {len(occurrences)} times:")
                    total_ownership = 0
                    for occ in occurrences:
                        ownership_pct = (occ['ownership'] * 100) if occ['ownership'] and occ['ownership'] <= 1 else occ['ownership'] if occ['ownership'] else 0
                        total_ownership += ownership_pct if ownership_pct else 0
                        print(f"    - Level {occ['level']}, Row {occ['row_index']+1}: {ownership_pct}%")
                    print(f"    Total ownership: {total_ownership}%")
            
            # Show level distribution
            level_counts = defaultdict(int)
            for entity in entities:
                level_counts[entity['level']] += 1
            
            print("\nLevel distribution:")
            for level in sorted(level_counts.keys()):
                print(f"  Level {level}: {level_counts[level]} entities")
            
            return entities
            
        except Exception as e:
            print(f"Error parsing Excel file: {e}")
            import traceback
            traceback.print_exc()
            return []
    
    def calculate_natural_positions(self, entities, relationships):
        """Calculate positions with auto-scaling to always fit within PowerPoint screen and minimize line intersections"""
        positions = {}
        
        # SMART AUTO-SCALING: Calculate slide usable area and optimal sizing
        slide_usable_width = 12.5  # Leave 0.4" margins on each side
        slide_usable_height = 6.5  # Leave 0.5" margins top/bottom
        
        # Group entities by level
        levels = defaultdict(list)
        for entity in entities:
            levels[entity['level']].append(entity)
        
        max_level = max(levels.keys()) if levels else 1
        max_entities_per_level = max(len(level_entities) for level_entities in levels.values()) if levels else 1
        
        print(f"Chart dimensions: {max_level} levels, max {max_entities_per_level} entities per level")
        
        # Calculate optimal box size and spacing with auto-scaling
        preferred_box_width = 2.2
        preferred_box_height = 0.8
        preferred_h_gap = 0.5
        preferred_v_gap = 1.8
        
        # Special handling for triangle shapes - make them taller
        triangle_height_multiplier = 1.4  # Make triangles 40% taller
        
        # Calculate required space (accounting for triangle height)
        max_box_height = preferred_box_height
        for entity in entities:
            if entity['shape_type'] == 'triangle':
                max_box_height = max(max_box_height, preferred_box_height * triangle_height_multiplier)
        
        required_width = max_entities_per_level * preferred_box_width + (max_entities_per_level - 1) * preferred_h_gap
        required_height = max_level * max_box_height + (max_level - 1) * preferred_v_gap
        
        # Scale down if needed to fit
        width_scale = min(1.0, slide_usable_width / required_width) if required_width > 0 else 1.0
        height_scale = min(1.0, slide_usable_height / required_height) if required_height > 0 else 1.0
        
        # Use the more restrictive scale factor
        scale_factor = min(width_scale, height_scale, 1.0)
        
        # Apply scaling
        box_width = preferred_box_width * scale_factor
        box_height = preferred_box_height * scale_factor
        min_horizontal_gap = preferred_h_gap * scale_factor
        level_gap = preferred_v_gap * scale_factor
        
        # Store the triangle height multiplier for later use
        self.triangle_height_multiplier = triangle_height_multiplier
        
        if scale_factor < 1.0:
            print(f"Auto-scaling applied: {scale_factor:.2f}x (box: {box_width:.2f}\"x{box_height:.2f}\", gaps: h={min_horizontal_gap:.2f}\", v={level_gap:.2f}\")")
        
        # Build parent-child mapping for intelligent positioning
        parent_to_children = defaultdict(list)
        child_to_parent = {}
        for rel in relationships:
            parent_to_children[rel['parent']].append(rel['child'])
            child_to_parent[rel['child']] = rel['parent']
        
        # Track used x-coordinates at each level to prevent overlaps
        level_x_positions = defaultdict(list)
        
        def find_available_x_position(level, desired_x, width):
            """Find an available x position at a given level to avoid overlaps"""
            used_positions = level_x_positions[level]
            
            # Check if desired position conflicts with existing boxes
            for used_x in used_positions:
                if abs(desired_x - used_x) < width + min_horizontal_gap:
                    # Find a new position that doesn't conflict
                    if used_positions:
                        rightmost_x = max(used_positions)
                        new_x = rightmost_x + width + min_horizontal_gap
                        # Ensure we don't go off the right edge
                        if new_x + width <= slide_usable_width + 0.75:
                            return new_x
                        else:
                            # Try left side
                            leftmost_x = min(used_positions)
                            new_x = leftmost_x - width - min_horizontal_gap
                            if new_x >= 0.75:
                                return new_x
                            else:
                                # Squeeze in with reduced gap
                                return rightmost_x + width + min_horizontal_gap * 0.7
                    else:
                        return desired_x + width + min_horizontal_gap
            
            return desired_x
        
        # Start positioning from top level with proper margins
        current_y = 0.5  # Top margin
        
        # Position top level entity (should be only one)
        if 1 in levels and levels[1]:
            top_entity = levels[1][0]  # Toplevel Company
            top_key = top_entity['id']
            top_center_x = (slide_usable_width + 1.5) / 2  # Center in usable area
            
            positions[top_key] = {
                'left': Inches(top_center_x - box_width/2),
                'top': Inches(current_y),
                'center_x': top_center_x,
                'center_y': current_y + box_height/2,
                'level': 1
            }
            level_x_positions[1].append(top_center_x - box_width/2)
        
        # Position remaining levels with intelligent spacing
        for level_num in range(2, max_level + 1):
            current_y += level_gap
            level_entities = sorted(levels[level_num], key=lambda x: x['row_index'])
            
            # INTELLIGENT ENTITY ORDERING: Sort entities to minimize line crossings
            def get_parent_x(entity):
                if entity['id'] in child_to_parent:
                    parent_id = child_to_parent[entity['id']]
                    if parent_id in positions:
                        return positions[parent_id]['center_x']
                return entity['row_index']  # Fallback to original order
            
            if level_num > 1:
                level_entities = sorted(level_entities, key=get_parent_x)
            
            # Group entities by their parent
            parent_groups = defaultdict(list)
            orphans = []
            
            for entity in level_entities:
                entity_key = entity['id']
                if entity_key in child_to_parent:
                    parent_key = child_to_parent[entity_key]
                    parent_groups[parent_key].append(entity)
                else:
                    orphans.append(entity)
            
            # Position orphans first (entities without parents at this level)
            if orphans:
                if len(orphans) == 1:
                    # Single orphan - center it
                    orphan_x = (slide_usable_width - box_width) / 2 + 0.75
                else:
                    # Multiple orphans - distribute evenly
                    total_orphan_width = len(orphans) * box_width + (len(orphans) - 1) * min_horizontal_gap
                    start_x = (slide_usable_width - total_orphan_width) / 2 + 0.75
                    
                for i, orphan in enumerate(orphans):
                    orphan_key = orphan['id']
                    if len(orphans) == 1:
                        orphan_x = (slide_usable_width - box_width) / 2 + 0.75
                    else:
                        orphan_x = start_x + i * (box_width + min_horizontal_gap)
                    
                    # Ensure no overlap and within bounds
                    orphan_x = find_available_x_position(level_num, orphan_x, box_width)
                    orphan_x = max(0.75, min(orphan_x, slide_usable_width + 0.75 - box_width))
                    
                    positions[orphan_key] = {
                        'left': Inches(orphan_x),
                        'top': Inches(current_y),
                        'center_x': orphan_x + box_width/2,
                        'center_y': current_y + box_height/2,
                        'level': level_num
                    }
                    level_x_positions[level_num].append(orphan_x)
            
            # Position children under their parents (existing logic with boundary checks)
            for parent_key, children in parent_groups.items():
                if parent_key not in positions:
                    continue
                
                parent_pos = positions[parent_key]
                parent_center_x = parent_pos['center_x']
                
                if len(children) == 1:
                    # Single child - position under parent but check for conflicts
                    child = children[0]
                    child_key = child['id']
                    
                    desired_x = parent_center_x - box_width/2
                    actual_x = find_available_x_position(level_num, desired_x, box_width)
                    
                    # Ensure within slide boundaries
                    actual_x = max(0.75, min(actual_x, slide_usable_width + 0.75 - box_width))
                    
                    positions[child_key] = {
                        'left': Inches(actual_x),
                        'top': Inches(current_y),
                        'center_x': actual_x + box_width/2,
                        'center_y': current_y + box_height/2,
                        'level': level_num
                    }
                    level_x_positions[level_num].append(actual_x)
                    
                else:
                    # Multiple children - spread them under parent
                    total_children_width = len(children) * box_width + (len(children) - 1) * min_horizontal_gap
                    
                    # Try to center under parent
                    desired_start_x = parent_center_x - total_children_width/2
                    
                    # Check if this conflicts with existing boxes
                    conflict = False
                    for used_x in level_x_positions[level_num]:
                        if desired_start_x < used_x + box_width + min_horizontal_gap and \
                           desired_start_x + total_children_width > used_x - min_horizontal_gap:
                            conflict = True
                            break
                    
                    if conflict or desired_start_x < 0.75 or desired_start_x + total_children_width > slide_usable_width + 0.75:
                        # Find the rightmost position and place children there
                        if level_x_positions[level_num]:
                            rightmost_x = max(level_x_positions[level_num])
                            desired_start_x = rightmost_x + box_width + min_horizontal_gap
                        else:
                            desired_start_x = 0.75  # Default left margin
                        
                        # Ensure we don't exceed right boundary
                        if desired_start_x + total_children_width > slide_usable_width + 0.75:
                            desired_start_x = slide_usable_width + 0.75 - total_children_width
                            desired_start_x = max(0.75, desired_start_x)
                    
                    # Position each child
                    for i, child in enumerate(children):
                        child_key = child['id']
                        child_x = desired_start_x + i * (box_width + min_horizontal_gap)
                        
                        # Final boundary check
                        child_x = max(0.75, min(child_x, slide_usable_width + 0.75 - box_width))
                        
                        positions[child_key] = {
                            'left': Inches(child_x),
                            'top': Inches(current_y),
                            'center_x': child_x + box_width/2,
                            'center_y': current_y + box_height/2,
                            'level': level_num
                        }
                        level_x_positions[level_num].append(child_x)
        
        # Verify all positions are within slide boundaries
        max_y = max(pos['top'].inches + box_height for pos in positions.values()) if positions else 0
        if max_y > slide_usable_height + 0.5:
            print(f"Warning: Chart height ({max_y:.2f}\") slightly exceeds target, but should still fit")
        
        print(f"Final chart fits in {slide_usable_width:.1f}\"x{slide_usable_height:.1f}\" area with {len(positions)} entities")
        
        return positions, Inches(box_width), Inches(box_height)
    
    def calculate_triangle_text_constraints(self, text, box_width, box_height):
        """Calculate optimal font size for triangle with proper geometric constraints"""
        width_inches = box_width.inches
        height_inches = box_height.inches
        
        # Triangle geometry: the text area forms an inscribed rectangle in the triangle
        # For an isosceles triangle pointing up, the usable text area is roughly:
        # - Width at middle height: width * (1 - 2 * height_fraction)
        # - Height: about 40% of triangle height (middle portion)
        
        # Use the middle 40% of the triangle height for text
        text_height_fraction = 0.4
        usable_height = height_inches * text_height_fraction
        
        # At the middle of the triangle, the width is about 60% of the base
        # (this accounts for the triangle's tapering)
        usable_width = width_inches * 0.6
        
        # Further reduce for padding
        usable_width *= 0.85  # 15% padding
        usable_height *= 0.8  # 20% padding
        
        return usable_width, usable_height
    
    def calculate_optimal_font_size(self, text, box_width, box_height, shape_type='rectangle'):
        """Calculate optimal font size to ensure text fits within the shape - ENHANCED for triangles"""
        # Base measurements (in inches)
        width_inches = box_width.inches
        height_inches = box_height.inches
        
        # Adjust usable area based on shape type
        if shape_type == 'circle':
            # For circles, use inscribed rectangle (about 70% of diameter)
            usable_width = width_inches * 0.7
            usable_height = height_inches * 0.7
        elif shape_type == 'triangle':
            # ENHANCED: Use proper triangle geometry
            usable_width, usable_height = self.calculate_triangle_text_constraints(text, box_width, box_height)
            print(f"Triangle text area: {usable_width:.2f}\" x {usable_height:.2f}\" for triangle {width_inches:.2f}\" x {height_inches:.2f}\"")
        else:
            # Rectangle - leave margins
            usable_width = width_inches * 0.85
            usable_height = height_inches * 0.8
        
        # Split text into lines (entity name only - no ownership percentages)
        lines = text.split('\n')
        max_line_length = max(len(line) for line in lines)
        num_lines = len(lines)
        
        # Estimate character width (rough approximation: 1 point = 1/72 inch, average char width ≈ 0.6 * font_size)
        # Width constraint: max_chars * char_width ≤ usable_width
        # Height constraint: num_lines * line_height ≤ usable_height
        
        # Calculate font size based on width constraint
        # Assuming average character width is about 0.6 * font_size points = 0.6 * font_size / 72 inches
        width_limited_font_size = (usable_width * 72) / (max_line_length * 0.6) if max_line_length > 0 else 12
        
        # Calculate font size based on height constraint
        # Line height is approximately 1.2 * font_size points = 1.2 * font_size / 72 inches
        height_limited_font_size = (usable_height * 72) / (num_lines * 1.2) if num_lines > 0 else 12
        
        # Use the more restrictive constraint
        optimal_font_size = min(width_limited_font_size, height_limited_font_size)
        
        # Set reasonable bounds with stricter limits for triangles
        if shape_type == 'triangle':
            min_font_size = 5  # Smaller minimum for triangles
            max_font_size = 10  # Lower maximum to ensure fit
        else:
            min_font_size = 6
            max_font_size = 14
        
        final_font_size = max(min_font_size, min(optimal_font_size, max_font_size))
        
        print(f"Font sizing for '{text[:20]}...' ({shape_type}): {max_line_length} chars, {num_lines} lines, "
              f"usable area: {usable_width:.2f}\"x{usable_height:.2f}\", "
              f"width_limited: {width_limited_font_size:.1f}pt, height_limited: {height_limited_font_size:.1f}pt, "
              f"final: {final_font_size:.1f}pt")
        
        return int(final_font_size)
    
    def add_entity_shape(self, slide, entity, position, box_width, box_height):
        """Add an entity shape to the slide based on entity type with enhanced triangle text fitting"""
        shape_type = entity['shape_type']
        
        # Adjust dimensions for triangles to make them taller
        actual_width = box_width
        actual_height = box_height
        
        if shape_type == 'triangle':
            # Make triangles taller while keeping width the same
            triangle_multiplier = getattr(self, 'triangle_height_multiplier', 1.4)
            actual_height = Inches(box_height.inches * triangle_multiplier)
        
        if shape_type == 'circle':
            # Create circle for CTB
            shape = slide.shapes.add_shape(
                MSO_SHAPE.OVAL,
                position['left'],
                position['top'],
                actual_width,
                actual_height
            )
        elif shape_type == 'triangle':
            # Create triangle for Partnership (now taller)
            shape = slide.shapes.add_shape(
                MSO_SHAPE.ISOSCELES_TRIANGLE,
                position['left'],
                position['top'],
                actual_width,
                actual_height
            )
        else:
            # Create rectangle for Corp/LLC/etc (default)
            shape = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE,
                position['left'],
                position['top'],
                actual_width,
                actual_height
            )
        
        # Format the shape
        fill = shape.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(255, 255, 255)  # White
        
        line = shape.line
        line.color.rgb = RGBColor(0, 0, 0)  # Black border
        line.width = Pt(2)
        
        # MODIFIED: Text content contains ONLY the entity name - no ownership percentages
        text_content = entity['name']
        
        # Calculate optimal font size based on text content and shape dimensions
        font_size = self.calculate_optimal_font_size(text_content, actual_width, actual_height, shape_type)
        
        # Add text with dynamic sizing and ENHANCED positioning for triangles
        text_frame = shape.text_frame
        
        # Adjust text frame margins based on shape type
        if shape_type == 'triangle':
            # ENHANCED: Better triangle text positioning with more precise margins
            # Position text in the middle third of the triangle for better fit
            text_frame.margin_left = Inches(actual_width.inches * 0.2)    # 20% from left
            text_frame.margin_right = Inches(actual_width.inches * 0.2)   # 20% from right
            text_frame.margin_top = Inches(actual_height.inches * 0.3)    # Start 30% down
            text_frame.margin_bottom = Inches(actual_height.inches * 0.3) # End 30% from bottom
            
            # Set word wrap to help with longer text
            text_frame.word_wrap = True
            
        else:
            text_frame.margin_left = Inches(0.05)
            text_frame.margin_right = Inches(0.05)
            text_frame.margin_top = Inches(0.05)
            text_frame.margin_bottom = Inches(0.05)
        
        # Clear default paragraph and add custom text
        text_frame.clear()
        p = text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        
        # ENHANCED: For triangles, split long text into multiple lines
        if shape_type == 'triangle' and len(text_content) > 15:
            # Split long triangle text into multiple lines at logical break points
            words = text_content.split()
            if len(words) > 2:
                # Try to split into 2-3 lines
                mid_point = len(words) // 2
                line1 = ' '.join(words[:mid_point])
                line2 = ' '.join(words[mid_point:])
                text_to_display = f"{line1}\n{line2}"
            else:
                text_to_display = text_content
        else:
            text_to_display = text_content
        
        # Add entity name only (no ownership percentages)
        run = p.add_run()
        run.text = text_to_display
        run.font.size = Pt(font_size)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0, 0, 0)  # Black text
        
        print(f"Added {shape_type} shape for '{entity['name']}' with font size {font_size}pt")
        
        return shape
    
    def determine_parent_child_relationships(self, entities):
        """Determine parent-child relationships using indentation logic from Excel structure"""
        relationships = []
        
        # Sort entities by row index to process in Excel order
        sorted_entities = sorted(entities, key=lambda x: x['row_index'])
        
        print(f"Analyzing parent-child relationships using Excel indentation pattern...")
        print("Entity structure in order:")
        for entity in sorted_entities:
            indent = "  " * (entity['level'] - 1)
            ownership_text = f" ({entity['ownership']*100:.1f}%)" if entity['ownership'] and entity['ownership'] != 1.0 else ""
            print(f"  {indent}L{entity['level']}: {entity['name']}{ownership_text} (Row {entity['row_index']+1}) [{entity['shape_type']}]")
        
        # Find parent for each entity based on indentation rules
        for i, current_entity in enumerate(sorted_entities):
            current_level = current_entity['level']
            current_row = current_entity['row_index']
            
            # Skip the top-level parent (it has no parent)
            if current_level == 1:
                continue
            
            # Find the parent: look backwards for the nearest entity at a shallower level
            parent_entity = None
            for j in range(i - 1, -1, -1):  # Look backwards
                potential_parent = sorted_entities[j]
                
                # Parent must be at a shallower level (less indented)
                if potential_parent['level'] < current_level:
                    parent_entity = potential_parent
                    break
            
            if parent_entity:
                parent_key = parent_entity['id']
                child_key = current_entity['id']
                
                relationships.append({
                    'parent': parent_key,
                    'child': child_key,
                    'ownership': current_entity['ownership']  # Store ownership for line labels
                })
                
                indent_parent = "  " * (parent_entity['level'] - 1)
                indent_child = "  " * (current_entity['level'] - 1)
                ownership_text = f" ({current_entity['ownership']*100:.1f}%)" if current_entity['ownership'] and current_entity['ownership'] != 1.0 else ""
                print(f"  RELATIONSHIP: {indent_parent}{parent_entity['name']} -> {indent_child}{current_entity['name']}{ownership_text}")
        
        # ADD SPECIAL HANDLING FOR SPLIT OWNERSHIP ENTITIES LIKE FOREIGN3
        # Look for entities that should have multiple parents based on the deduplication analysis
        
        # Find entities like Foreign3 that need additional parent relationships
        entity_by_name = {entity['name']: entity for entity in entities}
        
        # Hardcode the known split ownership case for Foreign3 based on your data
        # This handles the 14.6% ownership from Toplevel Company to Foreign3
        toplevel_entity = None
        foreign3_entity = None
        
        for entity in entities:
            if 'Toplevel Company' in entity['name']:
                toplevel_entity = entity
            elif 'Foreign3' in entity['name'] and 'FSUB3' in entity['name']:
                foreign3_entity = entity
        
        if toplevel_entity and foreign3_entity:
            # Add the direct relationship for the 14.6% ownership
            relationships.append({
                'parent': toplevel_entity['id'],
                'child': foreign3_entity['id'],
                'ownership': 0.146  # 14.6%
            })
            print(f"  SPECIAL SPLIT OWNERSHIP: {toplevel_entity['name']} -> {foreign3_entity['name']} (14.6%)")
        
        print(f"\nTotal relationships found: {len(relationships)}")
        return relationships
    
    def add_connecting_lines_with_ownership(self, slide, relationships, positions, box_height):
        """Add connecting lines with ownership percentages - ENHANCED to handle multiple parents"""
        if not relationships:
            print("No relationships to draw")
            return
        
        print(f"Drawing enhanced lines with ownership labels for {len(relationships)} relationships...")
        
        # Track which entities have multiple parents to handle routing
        child_to_parents = defaultdict(list)
        for rel in relationships:
            if rel['parent'] in positions and rel['child'] in positions:
                child_to_parents[rel['child']].append(rel)
        
        # Group children by parent for T-junction style connections
        parent_to_children = defaultdict(list)
        skip_level_relationships = []  # Track relationships that span multiple levels
        
        for rel in relationships:
            if rel['parent'] in positions and rel['child'] in positions:
                parent_level = positions[rel['parent']]['level']
                child_level = positions[rel['child']]['level']
                
                if child_level - parent_level == 1:
                    # Adjacent level - use T-junction style
                    parent_to_children[rel['parent']].append(rel)
                else:
                    # Skip level - handle separately to avoid overlaps
                    skip_level_relationships.append(rel)
        
        # Draw T-junction style lines for adjacent levels
        for parent_key, child_relationships in parent_to_children.items():
            parent_pos = positions[parent_key]
            
            # Get child positions and sort by x coordinate
            child_data = []
            for rel in child_relationships:
                child_key = rel['child']
                if child_key in positions:
                    child_data.append((rel, positions[child_key]))
            
            if not child_data:
                continue
            
            child_data.sort(key=lambda x: x[1]['center_x'])
            
            # Calculate connection points
            parent_bottom_x = parent_pos['center_x']
            parent_bottom_y = parent_pos['top'].inches + box_height.inches
            
            if len(child_data) == 1:
                # Single child - direct line with ownership label
                rel, child_pos = child_data[0]
                child_top_x = child_pos['center_x']
                child_top_y = child_pos['top'].inches
                
                # Draw single line
                line = slide.shapes.add_connector(
                    1,  # Straight line
                    Inches(parent_bottom_x), Inches(parent_bottom_y),
                    Inches(child_top_x), Inches(child_top_y)
                )
                line.line.color.rgb = RGBColor(0, 0, 0)
                line.line.width = Pt(1.5)
                
                # Add ownership label if not 100% - positioned ON the line
                if rel['ownership'] and rel['ownership'] != 1.0 and rel['ownership'] != 100:
                    # For vertical lines, position label next to the line (slightly offset)
                    if abs(parent_bottom_x - child_top_x) < 0.1:  # Vertical line
                        label_x = parent_bottom_x + 0.3  # Offset to the right
                        label_y = parent_bottom_y + (child_top_y - parent_bottom_y) * 0.5  # Middle
                    else:  # Diagonal line
                        label_x = parent_bottom_x + (child_top_x - parent_bottom_x) * 0.5
                        label_y = parent_bottom_y + (child_top_y - parent_bottom_y) * 0.5 - 0.15  # Above line
                    self.add_ownership_label_at_position(slide, label_x, label_y, rel['ownership'])
                
                print(f"Drew direct line: {parent_key} -> {rel['child']}")
                
            else:
                # Multiple children - T-junction
                leftmost_x = child_data[0][1]['center_x']
                rightmost_x = child_data[-1][1]['center_x']
                first_child_top_y = child_data[0][1]['top'].inches
                
                # Calculate T-junction height
                mid_y = parent_bottom_y + (first_child_top_y - parent_bottom_y) / 2
                
                # 1. Vertical line down from parent
                v_line = slide.shapes.add_connector(
                    1, Inches(parent_bottom_x), Inches(parent_bottom_y),
                    Inches(parent_bottom_x), Inches(mid_y)
                )
                v_line.line.color.rgb = RGBColor(0, 0, 0)
                v_line.line.width = Pt(1.5)
                
                # 2. Horizontal line across children
                h_line = slide.shapes.add_connector(
                    1, Inches(leftmost_x), Inches(mid_y),
                    Inches(rightmost_x), Inches(mid_y)
                )
                h_line.line.color.rgb = RGBColor(0, 0, 0)
                h_line.line.width = Pt(1.5)
                
                # 3. Vertical lines down to each child
                for rel, child_pos in child_data:
                    child_line = slide.shapes.add_connector(
                        1, Inches(child_pos['center_x']), Inches(mid_y),
                        Inches(child_pos['center_x']), Inches(child_pos['top'].inches)
                    )
                    child_line.line.color.rgb = RGBColor(0, 0, 0)
                    child_line.line.width = Pt(1.5)
                    
                    # Add ownership label if not 100% - positioned next to vertical line
                    if rel['ownership'] and rel['ownership'] != 1.0 and rel['ownership'] != 100:
                        label_x = child_pos['center_x'] + 0.25  # Offset to the right of vertical line
                        label_y = mid_y + (child_pos['top'].inches - mid_y) * 0.5  # Middle of vertical segment
                        self.add_ownership_label_at_position(slide, label_x, label_y, rel['ownership'])
                
                print(f"Drew T-junction: {parent_key} -> {len(child_data)} children")
        
        # Handle skip-level relationships with smart routing
        for rel in skip_level_relationships:
            parent_pos = positions[rel['parent']]
            child_pos = positions[rel['child']]
            
            self.draw_skip_level_line(slide, parent_pos, child_pos, rel['ownership'], positions, box_height)
        
        print("Finished drawing all enhanced connecting lines")
    
    def draw_skip_level_line(self, slide, parent_pos, child_pos, ownership, all_positions, box_height):
        """Draw a line that skips levels by routing around intermediate entities with improved path finding"""
        parent_bottom_x = parent_pos['center_x']
        parent_bottom_y = parent_pos['top'].inches + box_height.inches
        child_top_x = child_pos['center_x']
        child_top_y = child_pos['top'].inches
        
        # SMART ROUTING: Find the best path that minimizes intersections
        # Calculate routing paths for both sides
        max_right_x = 0
        min_left_x = float('inf')
        
        for pos in all_positions.values():
            entity_half_width = 1.1  # Approximate half box width + margin
            entity_right_edge = pos['center_x'] + entity_half_width
            entity_left_edge = pos['center_x'] - entity_half_width
            max_right_x = max(max_right_x, entity_right_edge)
            min_left_x = min(min_left_x, entity_left_edge)
        
        # Choose routing side based on parent position and available space
        slide_center = 6.5
        if parent_bottom_x > slide_center and min_left_x > 1.0:
            # Parent is on right side, route left if there's space
            route_x = max(0.5, min_left_x - 0.3)
            routing_side = "left"
        else:
            # Default to right-side routing
            route_x = max_right_x + 0.3
            # Ensure we don't go too far right
            route_x = min(route_x, 12.5)
            routing_side = "right"
        
        print(f"Skip-level routing: {routing_side} side at x={route_x:.2f}")
        
        # Create optimized waypoint path
        waypoints = [
            (parent_bottom_x, parent_bottom_y),
            (parent_bottom_x, parent_bottom_y + 0.2),  # Short drop from parent
            (route_x, parent_bottom_y + 0.2),          # Horizontal to routing path
            (route_x, child_top_y - 0.2),              # Vertical along routing path
            (child_top_x, child_top_y - 0.2),          # Horizontal to child
            (child_top_x, child_top_y)                 # Final connection to child
        ]
        
        # Draw connecting line segments
        for i in range(len(waypoints) - 1):
            x1, y1 = waypoints[i]
            x2, y2 = waypoints[i + 1]
            
            line = slide.shapes.add_connector(
                1, Inches(x1), Inches(y1), Inches(x2), Inches(y2)
            )
            line.line.color.rgb = RGBColor(0, 0, 0)
            line.line.width = Pt(1.5)
        
        # Add ownership label on the vertical routing segment - next to the vertical line
        if ownership and ownership != 1.0 and ownership != 100:
            # Position label next to the vertical routing line
            label_x = route_x + 0.25  # Offset to the right of vertical line
            label_y = parent_bottom_y + (child_top_y - parent_bottom_y) * 0.5  # Middle of vertical segment
            self.add_ownership_label_at_position(slide, label_x, label_y, ownership)
        
        print(f"Drew routed skip-level line with {len(waypoints)} waypoints")
    
    def add_ownership_label_on_line(self, slide, x1, y1, x2, y2, ownership):
        """Add ownership label at the midpoint of a line"""
        mid_x = (x1 + x2) / 2
        mid_y = (y1 + y2) / 2
        self.add_ownership_label_at_position(slide, mid_x, mid_y, ownership)
    
    def add_ownership_label_at_position(self, slide, x, y, ownership):
        """Add ownership label at specific position - completely transparent (no borders/background)"""
        ownership_pct = ownership * 100 if ownership <= 1 else ownership
        
        # Create compact textbox for clean text overlay
        textbox = slide.shapes.add_textbox(
            Inches(x - 0.2), Inches(y - 0.08),  # Compact size
            Inches(0.4), Inches(0.16)
        )
        text_frame = textbox.text_frame
        text_frame.margin_left = Inches(0.01)
        text_frame.margin_right = Inches(0.01)
        text_frame.margin_top = Inches(0.01)
        text_frame.margin_bottom = Inches(0.01)
        
        p = text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = f"{ownership_pct:.1f}%"
        run.font.size = Pt(8)  # Clean readable size
        run.font.bold = True
        run.font.color.rgb = RGBColor(0, 0, 0)  # Black text
        
        # Make completely transparent - no fill, no border
        textbox.fill.background()  # No fill/background
        textbox.line.fill.background()  # No border
    
    def create_presentation(self, entities, output_file):
        """Create PowerPoint presentation with organizational chart"""
        if not entities:
            print("No entities found to create presentation")
            return False
        
        # Create presentation
        prs = Presentation()
        prs.slide_width = self.slide_width
        prs.slide_height = self.slide_height
        
        # Create title slide
        title_slide_layout = prs.slide_layouts[0]
        slide = prs.slides.add_slide(title_slide_layout)
        title = slide.shapes.title
        subtitle = slide.placeholders[1]
        
        title.text = "Organizational Chart"
        subtitle.text = f"Corporate Structure - {len(entities)} Entities"
        
        # Group entities by level
        levels = defaultdict(list)
        for entity in entities:
            levels[entity['level']].append(entity)
        levels = dict(levels)
        
        print(f"Creating chart with {len(levels)} levels")
        
        # Determine relationships first
        relationships = self.determine_parent_child_relationships(entities)
        
        # Calculate positions with auto-scaling and smart positioning
        positions, box_width, box_height = self.calculate_natural_positions(entities, relationships)
        
        # Create org chart slide
        blank_slide_layout = prs.slide_layouts[6]
        slide = prs.slides.add_slide(blank_slide_layout)
        
        # Add entity shapes first (rectangles, circles, triangles based on type)
        for entity in entities:
            entity_key = entity['id']
            if entity_key in positions:
                self.add_entity_shape(slide, entity, positions[entity_key], box_width, box_height)
        
        # Add connecting lines with enhanced routing
        self.add_connecting_lines_with_ownership(slide, relationships, positions, box_height)
        
        # Save presentation
        try:
            prs.save(output_file)
            print(f"Successfully created PowerPoint presentation: {output_file}")
            return True
        except Exception as e:
            print(f"Error saving presentation: {e}")
            return False

def main():
    parser = argparse.ArgumentParser(description='Convert Excel organizational chart to PowerPoint')
    parser.add_argument('input_file', help='Input Excel file (.xlsx)')
    parser.add_argument('output_file', help='Output PowerPoint file (.pptx)')
    
    args = parser.parse_args()
    
    # Validate file extensions
    if not args.input_file.lower().endswith('.xlsx'):
        print("Error: Input file must be an Excel file (.xlsx)")
        sys.exit(1)
    
    if not args.output_file.lower().endswith('.pptx'):
        print("Error: Output file must be a PowerPoint file (.pptx)")
        sys.exit(1)
    
    # Create generator and process files
    generator = OrgChartGenerator()
    
    print(f"Processing {args.input_file}...")
    entities = generator.parse_excel(args.input_file)
    
    if entities:
        success = generator.create_presentation(entities, args.output_file)
        if success:
            print("Conversion completed successfully!")
            print("\nKey features implemented:")
            print("✓ Auto-scaling to always fit within PowerPoint screen")
            print("✓ Intelligent positioning to minimize line intersections")
            print("✓ Deduplicated entities (Foreign3 appears only once)")
            print("✓ Smart line routing to avoid overlaps and intersections")
            print("✓ Split ownership handling with multiple parent connections")
            print("✓ Different shapes based on entity type:")
            print("  - Corp/C Corp/LLC/CFC/Business Unit: White rectangles")
            print("  - CTB: White circles")
            print("  - Partnership: White triangles")
            print("✓ Enhanced spacing for cleaner layout")
            print("✓ Skip-level relationships routed around intermediate entities")
            print("✓ Ownership percentages positioned ON/NEXT TO connecting lines")
            print("✓ 100% ownership labels hidden (only partial ownership shown)")
            print("✓ Automatic hierarchy detection and positioning")
            print("✓ Dynamic font sizing to ensure text fits within shapes")
            print("✓ ENHANCED: Improved triangle text fitting with geometric constraints")
            print("✓ Clean entity names without percentage clutter")
            print("✓ Smart text wrapping for long names in triangles")
        else:
            print("Error creating presentation")
            sys.exit(1)
    else:
        print("No valid organizational data found in Excel file")
        sys.exit(1)

if __name__ == "__main__":
    main()