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
    
    def calculate_optimal_layout(self, levels):
        """Calculate optimal box sizes and positions to fit all content"""
        if not levels:
            return {}, Inches(2), Inches(0.6), Inches(0.3), Inches(1.2)
        
        max_entities_per_level = max(len(entities) for entities in levels.values())
        num_levels = len(levels)
        
        print(f"Layout calculation: {num_levels} levels, max {max_entities_per_level} entities per level")
        
        # Available space
        available_width = self.slide_width.inches - (2 * self.margin.inches)
        available_height = self.slide_height.inches - (2 * self.margin.inches)
        
        # Calculate box width to fit the widest level
        min_entity_spacing = 0.15  # Minimum space between boxes
        max_box_width = 2.5
        min_box_width = 1.2
        
        if max_entities_per_level > 1:
            calculated_width = (available_width - ((max_entities_per_level - 1) * min_entity_spacing)) / max_entities_per_level
            box_width = max(min_box_width, min(calculated_width, max_box_width))
        else:
            box_width = min(max_box_width, available_width)
        
        # Recalculate spacing based on final box width
        if max_entities_per_level > 1:
            entity_spacing = (available_width - (max_entities_per_level * box_width)) / (max_entities_per_level - 1)
            entity_spacing = max(entity_spacing, min_entity_spacing)
        else:
            entity_spacing = min_entity_spacing
        
        # Calculate box height and level spacing
        max_box_height = 0.8
        min_box_height = 0.4
        min_level_spacing = 0.2
        
        if num_levels > 1:
            # Calculate how much space we need for all levels
            total_box_height = num_levels * max_box_height
            total_spacing_height = (num_levels - 1) * min_level_spacing
            
            if total_box_height + total_spacing_height > available_height:
                # Need to shrink boxes and/or spacing
                box_height = max(min_box_height, (available_height - (num_levels - 1) * min_level_spacing) / num_levels)
                level_spacing = min_level_spacing
            else:
                box_height = max_box_height
                level_spacing = (available_height - (num_levels * box_height)) / (num_levels - 1)
                level_spacing = max(level_spacing, min_level_spacing)
        else:
            box_height = max_box_height
            level_spacing = min_level_spacing
        
        print(f"Calculated layout: box_width={box_width:.2f}, box_height={box_height:.2f}, entity_spacing={entity_spacing:.2f}, level_spacing={level_spacing:.2f}")
        
        # Calculate positions for all entities
        positions = {}
        
        for level_num, level_entities in levels.items():
            num_entities = len(level_entities)
            
            # Calculate total width needed for this level
            total_width = (num_entities * box_width) + ((num_entities - 1) * entity_spacing)
            
            # Center the level horizontally
            start_left = self.margin.inches + (available_width - total_width) / 2
            
            # Calculate top position
            top = self.margin.inches + ((level_num - 1) * (box_height + level_spacing))
            
            # Position each entity
            for i, entity in enumerate(level_entities):
                left = start_left + (i * (box_width + entity_spacing))
                entity_key = f"{entity['name']}_{entity['level']}_{entity['row_index']}"
                
                positions[entity_key] = {
                    'left': Inches(left),
                    'top': Inches(top),
                    'center_x': left + (box_width / 2),
                    'center_y': top + (box_height / 2),
                    'level': level_num
                }
        
        return positions, Inches(box_width), Inches(box_height), Inches(entity_spacing), Inches(level_spacing)
    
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
        """Determine parent-child relationships based on Excel row structure"""
        relationships = []
        
        # Group entities by row to understand the hierarchy
        rows_data = {}
        for entity in entities:
            row_idx = entity['row_index']
            if row_idx not in rows_data:
                rows_data[row_idx] = {}
            rows_data[row_idx][entity['level']] = entity
        
        print(f"Analyzing {len(rows_data)} rows for relationships...")
        
        # For each row, create parent-child relationships
        for row_idx, row_entities in rows_data.items():
            levels_in_row = sorted(row_entities.keys())
            print(f"Row {row_idx}: levels {levels_in_row}")
            
            # Each level in a row is a child of the previous level in the same row
            for i in range(len(levels_in_row) - 1):
                parent_level = levels_in_row[i]
                child_level = levels_in_row[i + 1]
                
                parent = row_entities[parent_level]
                child = row_entities[child_level]
                
                parent_key = f"{parent['name']}_{parent['level']}_{parent['row_index']}"
                child_key = f"{child['name']}_{child['level']}_{child['row_index']}"
                
                relationships.append({
                    'parent': parent_key,
                    'child': child_key
                })
                print(f"  Relationship: {parent['name']} (L{parent_level}) -> {child['name']} (L{child_level})")
        
        print(f"Total relationships found: {len(relationships)}")
        return relationships
    
    def add_connecting_lines(self, slide, levels, positions, entities, box_height, level_spacing):
        """Add connecting lines showing proper parent-child relationships"""
        if len(levels) < 2:
            print("Not enough levels for connections")
            return
        
        print(f"Drawing connections for {len(entities)} entities...")
        
        # Determine actual parent-child relationships
        relationships = self.determine_parent_child_relationships(entities)
        
        if not relationships:
            print("No relationships found - drawing simple level-to-level connections")
            # Fallback: simple connections between consecutive levels
            for level_num in sorted(levels.keys())[:-1]:
                current_level_entities = levels[level_num]
                next_level_entities = levels.get(level_num + 1, [])
                
                if len(current_level_entities) == 1 and next_level_entities:
                    # Single parent to children
                    parent_entity = current_level_entities[0]
                    parent_key = f"{parent_entity['name']}_{parent_entity['level']}_{parent_entity['row_index']}"
                    
                    if parent_key in positions:
                        parent_pos = positions[parent_key]
                        parent_bottom_y = parent_pos['top'].inches + box_height.inches
                        
                        # Get all child positions
                        child_positions = []
                        for child_entity in next_level_entities:
                            child_key = f"{child_entity['name']}_{child_entity['level']}_{child_entity['row_index']}"
                            if child_key in positions:
                                child_positions.append(positions[child_key])
                        
                        if child_positions:
                            first_child_top_y = child_positions[0]['top'].inches
                            mid_y = parent_bottom_y + (first_child_top_y - parent_bottom_y) / 2
                            
                            # Draw vertical line down from parent
                            line1 = slide.shapes.add_connector(
                                1,  # Straight connector
                                Inches(parent_pos['center_x']), Inches(parent_bottom_y),
                                Inches(parent_pos['center_x']), Inches(mid_y)
                            )
                            line1.line.color.rgb = RGBColor(0, 0, 0)
                            line1.line.width = Pt(2)
                            print(f"Drew vertical line from {parent_entity['name']}")
                            
                            if len(child_positions) > 1:
                                # Horizontal line across children
                                leftmost_x = min(pos['center_x'] for pos in child_positions)
                                rightmost_x = max(pos['center_x'] for pos in child_positions)
                                
                                line2 = slide.shapes.add_connector(
                                    1,  # Straight connector
                                    Inches(leftmost_x), Inches(mid_y),
                                    Inches(rightmost_x), Inches(mid_y)
                                )
                                line2.line.color.rgb = RGBColor(0, 0, 0)
                                line2.line.width = Pt(2)
                                print(f"Drew horizontal line spanning {len(child_positions)} children")
                            
                            # Vertical lines to each child
                            for i, child_pos in enumerate(child_positions):
                                line3 = slide.shapes.add_connector(
                                    1,  # Straight connector
                                    Inches(child_pos['center_x']), Inches(mid_y),
                                    Inches(child_pos['center_x']), Inches(child_pos['top'].inches)
                                )
                                line3.line.color.rgb = RGBColor(0, 0, 0)
                                line3.line.width = Pt(2)
                                print(f"Drew line to child {i+1}")
            return
        
        # Group relationships by parent level
        level_connections = defaultdict(list)
        for rel in relationships:
            # Extract parent level from parent key
            parent_parts = rel['parent'].split('_')
            if len(parent_parts) >= 2:
                try:
                    parent_level = int(parent_parts[1])
                    level_connections[parent_level].append(rel)
                except ValueError:
                    print(f"Could not parse level from: {rel['parent']}")
        
        print(f"Level connections: {dict(level_connections)}")
        
        # Draw connections for each level
        for level_num in sorted(level_connections.keys()):
            level_rels = level_connections[level_num]
            print(f"Processing {len(level_rels)} relationships for level {level_num}")
            
            # Group by parent entity
            parent_groups = defaultdict(list)
            for rel in level_rels:
                parent_groups[rel['parent']].append(rel['child'])
            
            # Draw connections for each parent
            for parent_key, children_keys in parent_groups.items():
                if parent_key not in positions:
                    print(f"Parent key not found in positions: {parent_key}")
                    continue
                
                parent_pos = positions[parent_key]
                
                # Get child positions
                child_positions = []
                for child_key in children_keys:
                    if child_key in positions:
                        child_positions.append(positions[child_key])
                    else:
                        print(f"Child key not found in positions: {child_key}")
                
                if not child_positions:
                    print(f"No valid child positions for parent: {parent_key}")
                    continue
                
                # Calculate connection points
                parent_bottom_y = parent_pos['top'].inches + box_height.inches
                first_child_top_y = child_positions[0]['top'].inches
                mid_y = parent_bottom_y + (first_child_top_y - parent_bottom_y) / 2
                
                # Draw vertical line down from parent
                line1 = slide.shapes.add_connector(
                    1,  # Straight connector
                    Inches(parent_pos['center_x']), Inches(parent_bottom_y),
                    Inches(parent_pos['center_x']), Inches(mid_y)
                )
                line1.line.color.rgb = RGBColor(0, 0, 0)
                line1.line.width = Pt(2)
                print(f"Drew vertical line from {parent_key}")
                
                if len(child_positions) > 1:
                    # Multiple children - draw horizontal line and connections
                    leftmost_x = min(pos['center_x'] for pos in child_positions)
                    rightmost_x = max(pos['center_x'] for pos in child_positions)
                    
                    # Horizontal line spanning all children
                    line2 = slide.shapes.add_connector(
                        1,  # Straight connector
                        Inches(leftmost_x), Inches(mid_y),
                        Inches(rightmost_x), Inches(mid_y)
                    )
                    line2.line.color.rgb = RGBColor(0, 0, 0)
                    line2.line.width = Pt(2)
                    print(f"Drew horizontal line for {len(child_positions)} children")
                
                # Vertical lines down to each child
                for i, child_pos in enumerate(child_positions):
                    line3 = slide.shapes.add_connector(
                        1,  # Straight connector
                        Inches(child_pos['center_x']), Inches(mid_y),
                        Inches(child_pos['center_x']), Inches(child_pos['top'].inches)
                    )
                    line3.line.color.rgb = RGBColor(0, 0, 0)
                    line3.line.width = Pt(2)
                    print(f"Drew line to child {i+1} at position {child_pos['center_x']}")
        
        print("Finished drawing all connections")
    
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
        
        # Calculate optimal layout
        positions, box_width, box_height, entity_spacing, level_spacing = self.calculate_optimal_layout(levels)
        
        # Create org chart slide
        blank_slide_layout = prs.slide_layouts[6]
        slide = prs.slides.add_slide(blank_slide_layout)
        
        # Add connecting lines first (behind boxes)
        self.add_connecting_lines(slide, levels, positions, entities, box_height, level_spacing)
        
        # Add entity boxes
        for entity in entities:
            entity_key = f"{entity['name']}_{entity['level']}_{entity['row_index']}"
            if entity_key in positions:
                self.add_entity_box(slide, entity, positions[entity_key], box_width, box_height)
        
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