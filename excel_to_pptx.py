#!/usr/bin/env python3
"""
Excel to PowerPoint Organizational Chart Converter

This script converts an Excel file containing organizational hierarchy data
into a PowerPoint presentation with a visual organizational chart.

Automatically handles any number of levels (1 to 1000+) and entities.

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
        
    def parse_excel(self, file_path):
        """Parse Excel file and extract organizational hierarchy"""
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
            
            # Parse all entities from all rows and levels
            entities = []
            
            for idx, row in df.iterrows():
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
                        
                        entity = {
                            'name': entity_name,
                            'level': level_idx + 1,
                            'ownership': ownership_val,
                            'country': country_val,
                            'row_index': idx,
                            'column_index': level_idx
                        }
                        entities.append(entity)
                        print(f"Row {idx+1}, Level {level_idx + 1}: '{entity_name}' | Ownership: {ownership_val} | Country: {country_val}")
                        break  # Only take first non-empty level per row
            
            print(f"\nTotal entities parsed: {len(entities)}")
            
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
        """Calculate positions based on natural hierarchy with no overlaps"""
        positions = {}
        
        # Group entities by level
        levels = defaultdict(list)
        for entity in entities:
            levels[entity['level']].append(entity)
        
        # Fixed sizing with proper spacing
        box_width = 2.0
        box_height = 0.7
        min_horizontal_gap = 0.3  # Minimum gap between boxes horizontally
        level_gap = 1.5  # Gap between levels vertically
        
        # Build parent-child mapping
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
                # Check for overlap: boxes overlap if they're within width + gap of each other
                if abs(desired_x - used_x) < width + min_horizontal_gap:
                    # Find a new position to the right of all existing boxes
                    if used_positions:
                        rightmost_x = max(used_positions)
                        new_x = rightmost_x + width + min_horizontal_gap
                        return find_available_x_position(level, new_x, width)
                    else:
                        return desired_x + width + min_horizontal_gap
            
            return desired_x
        
        # Start positioning from top level
        current_y = 1.0
        
        # Position top level entity (should be only one)
        top_entity = levels[1][0]  # Toplevel Company
        top_key = f"{top_entity['name']}_{top_entity['level']}_{top_entity['row_index']}"
        top_center_x = 6.5  # Center of slide
        
        positions[top_key] = {
            'left': Inches(top_center_x - box_width/2),
            'top': Inches(current_y),
            'center_x': top_center_x,
            'center_y': current_y + box_height/2,
            'level': 1
        }
        level_x_positions[1].append(top_center_x - box_width/2)
        
        # Position remaining levels
        for level_num in range(2, max(levels.keys()) + 1):
            current_y += level_gap
            level_entities = sorted(levels[level_num], key=lambda x: x['row_index'])
            
            # Group entities by their parent
            parent_groups = defaultdict(list)
            orphans = []
            
            for entity in level_entities:
                entity_key = f"{entity['name']}_{entity['level']}_{entity['row_index']}"
                if entity_key in child_to_parent:
                    parent_key = child_to_parent[entity_key]
                    parent_groups[parent_key].append(entity)
                else:
                    orphans.append(entity)
            
            # Position orphans first (entities without parents at this level)
            if orphans:
                # Space orphans evenly across the slide width
                if len(orphans) == 1:
                    orphan_x = 6.5 - box_width/2  # Center
                else:
                    available_width = 12.0  # Leave some margin
                    total_orphan_width = len(orphans) * box_width + (len(orphans) - 1) * min_horizontal_gap
                    start_x = (13.33 - total_orphan_width) / 2
                    
                    for i, orphan in enumerate(orphans):
                        orphan_key = f"{orphan['name']}_{orphan['level']}_{orphan['row_index']}"
                        orphan_x = start_x + i * (box_width + min_horizontal_gap)
                        
                        # Ensure no overlap
                        orphan_x = find_available_x_position(level_num, orphan_x, box_width)
                        
                        positions[orphan_key] = {
                            'left': Inches(orphan_x),
                            'top': Inches(current_y),
                            'center_x': orphan_x + box_width/2,
                            'center_y': current_y + box_height/2,
                            'level': level_num
                        }
                        level_x_positions[level_num].append(orphan_x)
            
            # Position children under their parents
            for parent_key, children in parent_groups.items():
                if parent_key not in positions:
                    continue
                
                parent_pos = positions[parent_key]
                parent_center_x = parent_pos['center_x']
                
                if len(children) == 1:
                    # Single child - position under parent but check for conflicts
                    child = children[0]
                    child_key = f"{child['name']}_{child['level']}_{child['row_index']}"
                    
                    desired_x = parent_center_x - box_width/2
                    actual_x = find_available_x_position(level_num, desired_x, box_width)
                    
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
                    
                    if conflict:
                        # Find the rightmost position and place children there
                        if level_x_positions[level_num]:
                            rightmost_x = max(level_x_positions[level_num])
                            desired_start_x = rightmost_x + box_width + min_horizontal_gap
                        else:
                            desired_start_x = 1.0  # Default left margin
                    
                    # Position each child
                    for i, child in enumerate(children):
                        child_key = f"{child['name']}_{child['level']}_{child['row_index']}"
                        child_x = desired_start_x + i * (box_width + min_horizontal_gap)
                        
                        positions[child_key] = {
                            'left': Inches(child_x),
                            'top': Inches(current_y),
                            'center_x': child_x + box_width/2,
                            'center_y': current_y + box_height/2,
                            'level': level_num
                        }
                        level_x_positions[level_num].append(child_x)
        
        return positions, Inches(box_width), Inches(box_height)
    
    def add_entity_box(self, slide, entity, position, box_width, box_height):
        """Add an entity box to the slide"""
        # Create rectangle shape
        shape = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            position['left'],
            position['top'],
            box_width,
            box_height
        )
        
        # Format the shape
        fill = shape.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(65, 105, 225)  # Royal Blue
        
        line = shape.line
        line.color.rgb = RGBColor(0, 0, 0)  # Black border
        line.width = Pt(2)
        
        # Add text
        text_frame = shape.text_frame
        text_frame.margin_left = Inches(0.05)
        text_frame.margin_right = Inches(0.05)
        text_frame.margin_top = Inches(0.05)
        text_frame.margin_bottom = Inches(0.05)
        
        # Clear default paragraph and add custom text
        text_frame.clear()
        p = text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        
        # Calculate font size based on box size
        base_font_size = min(10, max(8, int(box_width.inches * 4)))
        
        # Add entity name
        run = p.add_run()
        run.text = entity['name']
        run.font.size = Pt(base_font_size)
        run.font.bold = True
        run.font.color.rgb = RGBColor(255, 255, 255)  # White text
        
        # Add ownership percentage if available
        if entity['ownership'] is not None:
            ownership_text = ""
            if entity['ownership'] <= 1:
                ownership_text = f"\n{entity['ownership']*100:.1f}%"
            else:
                ownership_text = f"\n{entity['ownership']:.1f}%"
            
            run2 = p.add_run()
            run2.text = ownership_text
            run2.font.size = Pt(max(6, base_font_size - 2))
            run2.font.color.rgb = RGBColor(255, 255, 255)
        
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
            print(f"  {indent}L{entity['level']}: {entity['name']} (Row {entity['row_index']})")
        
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
                parent_key = f"{parent_entity['name']}_{parent_entity['level']}_{parent_entity['row_index']}"
                child_key = f"{current_entity['name']}_{current_entity['level']}_{current_entity['row_index']}"
                
                relationships.append({
                    'parent': parent_key,
                    'child': child_key
                })
                
                indent_parent = "  " * (parent_entity['level'] - 1)
                indent_child = "  " * (current_entity['level'] - 1)
                print(f"  RELATIONSHIP: {indent_parent}{parent_entity['name']} (L{parent_entity['level']}) -> {indent_child}{current_entity['name']} (L{current_entity['level']})")
        
        print(f"\nTotal relationships found: {len(relationships)}")
        
        # Verify the expected relationships
        print("\nExpected key relationships:")
        expected = [
            ("Toplevel Company", "Company 1"),
            ("Toplevel Company", "Company 2"),
            ("Toplevel Company", "Company 3"),
            ("Company 3", "Foreign1"),
            ("Company 3", "Foreign2"),
            ("Toplevel Company", "Division 1"),
            ("Division 1", "Company4"),
            ("Company4", "Foreign3"),
            ("Company4", "Foreign5"),
            ("Foreign3", "Foreign4"),
            ("Toplevel Company", "Foreign3"),  # The L2 Foreign3
        ]
        
        found_relationships = set()
        for rel in relationships:
            parent_name = rel['parent'].split('_')[0]
            child_name = rel['child'].split('_')[0]
            found_relationships.add((parent_name, child_name))
        
        for expected_rel in expected:
            if expected_rel in found_relationships:
                print(f"  ✓ {expected_rel[0]} -> {expected_rel[1]}")
            else:
                print(f"  ✗ MISSING: {expected_rel[0]} -> {expected_rel[1]}")
        
        return relationships
    
    def add_clean_connecting_lines(self, slide, relationships, positions, box_height):
        """Add clean connecting lines using PowerPoint's line shapes"""
        if not relationships:
            print("No relationships to draw")
            return
        
        # Group children by parent
        parent_to_children = defaultdict(list)
        for rel in relationships:
            if rel['parent'] in positions and rel['child'] in positions:
                parent_to_children[rel['parent']].append(rel['child'])
        
        print(f"Drawing clean lines for {len(parent_to_children)} parent-child groups...")
        
        # Draw lines for each parent-child group
        for parent_key, children_keys in parent_to_children.items():
            parent_pos = positions[parent_key]
            
            # Get child positions and sort by x coordinate
            child_positions = []
            for child_key in children_keys:
                if child_key in positions:
                    child_positions.append((child_key, positions[child_key]))
            
            if not child_positions:
                continue
            
            child_positions.sort(key=lambda x: x[1]['center_x'])
            
            # Calculate connection points
            parent_bottom_x = parent_pos['center_x']
            parent_bottom_y = parent_pos['top'].inches + box_height.inches
            
            if len(child_positions) == 1:
                # Single child - direct line
                child_key, child_pos = child_positions[0]
                child_top_x = child_pos['center_x']
                child_top_y = child_pos['top'].inches
                
                # Draw single vertical line
                line = slide.shapes.add_connector(
                    1,  # Straight line
                    Inches(parent_bottom_x), Inches(parent_bottom_y),
                    Inches(child_top_x), Inches(child_top_y)
                )
                line.line.color.rgb = RGBColor(0, 0, 0)
                line.line.width = Pt(1.5)
                
                print(f"Drew direct line: {parent_key} -> {child_key}")
                
            else:
                # Multiple children - T-junction
                leftmost_x = child_positions[0][1]['center_x']
                rightmost_x = child_positions[-1][1]['center_x']
                first_child_top_y = child_positions[0][1]['top'].inches
                
                # Calculate T-junction height
                mid_y = parent_bottom_y + (first_child_top_y - parent_bottom_y) / 2
                
                # 1. Vertical line down from parent
                v_line = slide.shapes.add_connector(
                    1,  # Straight line  
                    Inches(parent_bottom_x), Inches(parent_bottom_y),
                    Inches(parent_bottom_x), Inches(mid_y)
                )
                v_line.line.color.rgb = RGBColor(0, 0, 0)
                v_line.line.width = Pt(1.5)
                
                # 2. Horizontal line across children
                h_line = slide.shapes.add_connector(
                    1,  # Straight line
                    Inches(leftmost_x), Inches(mid_y),
                    Inches(rightmost_x), Inches(mid_y)
                )
                h_line.line.color.rgb = RGBColor(0, 0, 0)
                h_line.line.width = Pt(1.5)
                
                # 3. Vertical lines down to each child
                for child_key, child_pos in child_positions:
                    child_line = slide.shapes.add_connector(
                        1,  # Straight line
                        Inches(child_pos['center_x']), Inches(mid_y),
                        Inches(child_pos['center_x']), Inches(child_pos['top'].inches)
                    )
                    child_line.line.color.rgb = RGBColor(0, 0, 0)
                    child_line.line.width = Pt(1.5)
                
                print(f"Drew T-junction: {parent_key} -> {len(child_positions)} children")
        
        print("Finished drawing all connecting lines")
    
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
        
        # Calculate natural positions based on hierarchy
        positions, box_width, box_height = self.calculate_natural_positions(entities, relationships)
        
        # Create org chart slide
        blank_slide_layout = prs.slide_layouts[6]
        slide = prs.slides.add_slide(blank_slide_layout)
        
        # Add entity boxes first
        for entity in entities:
            entity_key = f"{entity['name']}_{entity['level']}_{entity['row_index']}"
            if entity_key in positions:
                self.add_entity_box(slide, entity, positions[entity_key], box_width, box_height)
        
        # Add clean connecting lines on top
        self.add_clean_connecting_lines(slide, relationships, positions, box_height)
        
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
        else:
            print("Error creating presentation")
            sys.exit(1)
    else:
        print("No valid organizational data found in Excel file")
        sys.exit(1)

if __name__ == "__main__":
    main()