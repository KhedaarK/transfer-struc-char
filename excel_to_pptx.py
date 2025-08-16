#!/usr/bin/env python3
"""
Improved Intelligent Excel to PowerPoint Organizational Chart Converter

Key Improvements:
- Fixed overlapping entities issue
- Implemented horizontal/vertical only lines (no diagonal lines)
- Added intelligent fractional level system with space optimization
- Clean routing in white space between entities
- Better spacing and layout algorithms

Requirements:
pip install pandas openpyxl python-pptx

Usage:
python excel_to_pptx.py input_file.xlsx --chart-type [all|jurisdiction|business|entity|combined] [options]
"""

import pandas as pd
import argparse
import sys
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from collections import defaultdict, deque
import math
import random

class TreeNode:
    """Enhanced node for balanced tree structure with multi-parent support"""
    def __init__(self, entity_id, entity_data):
        self.entity_id = entity_id
        self.entity_data = entity_data
        self.children = []
        self.parents = []  # List of dicts: [{'node': parent_node, 'ownership': float}, ...]
        self.x_position = 0
        self.y_position = 0
        self.subtree_width = 0
        self.level = 0
        self.final_level = 0  # Final level after strict calculation
        self.sub_level = 0  # Sub-level within a level (for 6-entity limit)

class ImprovedOrgChartGenerator:
    def __init__(self):
        self.slide_width = Inches(13.33)
        self.slide_height = Inches(7.5)
        self.margin = Inches(0.5)
        
        # Layout parameters
        self.min_box_width = 1.2
        self.max_box_width = 2.0
        self.min_box_height = 0.6
        self.min_horizontal_gap = 0.3
        self.min_vertical_gap = 0.8
        self.max_entities_per_level = 6  # Maximum entities per row/level
        
        # US Tax shapes mapping
        self.us_tax_shapes = {
            'corporate': 'rectangle',
            'partnership': 'triangle',
            'llc': 'circle',
            's-corp': 'pentagon',
            'sole-prop': 'diamond',
            'trust': 'hexagon'
        }
        
    def get_entity_shape_type(self, entity_type, use_us_tax_shapes=False):
        """Determine shape type based on entity type"""
        if not entity_type:
            return 'rectangle'
            
        entity_type_lower = str(entity_type).lower()
        
        if use_us_tax_shapes:
            if 's-corp' in entity_type_lower or 's corp' in entity_type_lower:
                return 'pentagon'
            elif 'partnership' in entity_type_lower:
                return 'triangle'
            elif 'llc' in entity_type_lower:
                return 'circle'
            elif 'trust' in entity_type_lower:
                return 'hexagon'
            elif 'sole' in entity_type_lower and 'prop' in entity_type_lower:
                return 'diamond'
            else:
                return 'rectangle'
        else:
            if 'partnership' in entity_type_lower:
                return 'triangle'
            elif 'llc' in entity_type_lower:
                return 'circle'
            else:
                return 'rectangle'
    
    def parse_excel(self, file_path):
        """Parse Excel file and return entity and ownership data"""
        try:
            print("Reading Excel file...")
            
            entity_df = pd.read_excel(file_path, sheet_name='Entity Information')
            ownership_df = pd.read_excel(file_path, sheet_name='Ownership Information')
            
            print(f"Loaded {len(entity_df)} entities, {len(ownership_df)} ownership relationships")
            
            # Create entity lookup
            entity_lookup = {}
            for idx, row in entity_df.iterrows():
                entity_name = str(row['Entity Name']).strip()
                entity_lookup[entity_name] = {
                    'name': entity_name,
                    'type': row.get('Entity Type', 'Corporate'),
                    'tax_treatment': row.get('Tax Treatment', ''),
                    'jurisdiction': row.get('Jurisdiction', ''),
                    'business_type_1': row.get('Business Type 1', ''),
                    'business_type_2': row.get('Business Type 2', ''),
                    'business_type_3': row.get('Business Type 3', ''),
                }
            
            # Build ownership relationships
            ownership_relationships = []
            child_to_parents = defaultdict(list)
            parent_to_children = defaultdict(list)
            
            for idx, row in ownership_df.iterrows():
                child = str(row['Entity']).strip()
                parent = str(row['Parent']).strip()
                ownership = float(row['Ownership']) if pd.notna(row['Ownership']) else 1.0
                
                rel = {'parent': parent, 'child': child, 'ownership': ownership}
                ownership_relationships.append(rel)
                child_to_parents[child].append(rel)
                parent_to_children[parent].append(rel)
            
            return {
                'entities': entity_lookup,
                'ownership_relationships': ownership_relationships,
                'child_to_parents': child_to_parents,
                'parent_to_children': parent_to_children
            }
            
        except Exception as e:
            print(f"Error parsing Excel: {e}")
            import traceback
            traceback.print_exc()
            return None
    
    def filter_entities(self, data, chart_type, **kwargs):
        """Filter entities based on chart type and criteria"""
        if chart_type == 'all':
            return self._create_all_entities_chart(data)
        elif chart_type == 'jurisdiction':
            jurisdiction = kwargs.get('filter', kwargs.get('jurisdiction'))
            return self._create_jurisdiction_chart(data, jurisdiction)
        elif chart_type == 'business':
            business_type = kwargs.get('filter', kwargs.get('business'))
            return self._create_business_type_chart(data, business_type)
        elif chart_type == 'entity':
            entity_name = kwargs.get('entity')
            direction = kwargs.get('direction', 'both')
            return self._create_entity_focused_chart(data, entity_name, direction)
        elif chart_type == 'combined':
            jurisdiction = kwargs.get('jurisdiction')
            business_type = kwargs.get('business')
            return self._create_combined_chart(data, jurisdiction, business_type)
        else:
            raise ValueError(f"Unknown chart type: {chart_type}")
    
    def _create_all_entities_chart(self, data):
        """Create chart with all entities (limited for readability)"""
        print("Creating chart for ALL entities...")
        
        children = set(data['child_to_parents'].keys())
        parents = set(data['parent_to_children'].keys())
        roots = parents - children
        
        if not roots:
            print("No root entity found!")
            return None
            
        primary_root = max(roots, key=lambda x: len(data['parent_to_children'].get(x, [])))
        print(f"Primary root: {primary_root}")
        
        # Limit to manageable size
        max_levels = 4
        selected_entities = self._get_entities_up_to_level(data, primary_root, max_levels)
        
        print(f"Selected {len(selected_entities)} entities from top {max_levels} levels")
        return self._build_optimized_chart_data(data, selected_entities, f"Complete Structure (Top {max_levels} Levels)")
    
    def _create_jurisdiction_chart(self, data, jurisdiction):
        """Create chart filtered by jurisdiction"""
        print(f"Creating chart for jurisdiction: {jurisdiction}")
        
        jurisdiction_entities = set()
        for name, entity in data['entities'].items():
            if entity['jurisdiction'].lower() == jurisdiction.lower():
                jurisdiction_entities.add(name)
        
        print(f"Found {len(jurisdiction_entities)} entities in {jurisdiction}")
        
        selected_entities = set(jurisdiction_entities)
        for entity in jurisdiction_entities:
            ownership_chain = self._get_ownership_chain_to_root(data, entity)
            selected_entities.update(ownership_chain)
        
        return self._build_optimized_chart_data(data, selected_entities, f"Structure - {jurisdiction}")
    
    def _create_business_type_chart(self, data, business_type):
        """Create chart filtered by business type"""
        print(f"Creating chart for business type: {business_type}")
        
        business_entities = set()
        for name, entity in data['entities'].items():
            business_types = [
                entity.get('business_type_1', ''),
                entity.get('business_type_2', ''),
                entity.get('business_type_3', '')
            ]
            # Convert to strings and filter out empty/null values
            business_types_str = [str(bt).strip() for bt in business_types if bt and str(bt).strip() and str(bt).lower() != 'nan']
            
            if any(business_type.lower() in bt.lower() for bt in business_types_str):
                business_entities.add(name)
        
        print(f"Found {len(business_entities)} entities with business type '{business_type}'")
        
        selected_entities = set(business_entities)
        for entity in business_entities:
            ownership_chain = self._get_ownership_chain_to_root(data, entity)
            selected_entities.update(ownership_chain)
        
        return self._build_optimized_chart_data(data, selected_entities, f"Structure - {business_type}")
    
    def _create_entity_focused_chart(self, data, entity_name, direction):
        """Create chart focused on a specific entity"""
        print(f"Creating chart for entity: {entity_name}, direction: {direction}")
        
        if entity_name not in data['entities']:
            print(f"Entity '{entity_name}' not found!")
            return None
        
        selected_entities = {entity_name}
        
        if direction in ['up', 'both']:
            ownership_chain = self._get_ownership_chain_to_root(data, entity_name)
            selected_entities.update(ownership_chain)
        
        if direction in ['down', 'both']:
            owned_entities = self._get_all_owned_entities(data, entity_name)
            selected_entities.update(owned_entities)
        
        title_map = {
            'up': f"{entity_name} - Ownership Chain",
            'down': f"{entity_name} - Subsidiaries",
            'both': f"{entity_name} - Complete Structure"
        }
        
        return self._build_optimized_chart_data(data, selected_entities, title_map[direction])
    
    def _create_combined_chart(self, data, jurisdiction, business_type):
        """Create chart with combined filters"""
        print(f"Creating combined chart: {jurisdiction} + {business_type}")
        
        matching_entities = set()
        for name, entity in data['entities'].items():
            # Check jurisdiction
            jurisdiction_match = True
            if jurisdiction:
                entity_jurisdiction = str(entity.get('jurisdiction', '')).strip()
                jurisdiction_match = entity_jurisdiction.lower() == jurisdiction.lower()
            
            # Check business type
            business_match = True
            if business_type:
                business_types = [
                    entity.get('business_type_1', ''),
                    entity.get('business_type_2', ''),
                    entity.get('business_type_3', '')
                ]
                # Convert to strings and filter out empty/null values
                business_types_str = [str(bt).strip() for bt in business_types if bt and str(bt).strip() and str(bt).lower() != 'nan']
                business_match = any(business_type.lower() in bt.lower() for bt in business_types_str)
            
            if jurisdiction_match and business_match:
                matching_entities.add(name)
        
        print(f"Found {len(matching_entities)} entities matching both criteria")
        
        selected_entities = set(matching_entities)
        for entity in matching_entities:
            ownership_chain = self._get_ownership_chain_to_root(data, entity)
            selected_entities.update(ownership_chain)
        
        return self._build_optimized_chart_data(data, selected_entities, f"Structure - {jurisdiction} + {business_type}")
    
    def _get_ownership_chain_to_root(self, data, entity_name):
        """Get ownership chain to root"""
        chain = set()
        queue = deque([entity_name])
        visited = set()
        
        while queue:
            current = queue.popleft()
            if current in visited:
                continue
            visited.add(current)
            
            parents = data['child_to_parents'].get(current, [])
            for parent_rel in parents:
                parent = parent_rel['parent']
                chain.add(parent)
                if parent not in visited:
                    queue.append(parent)
        
        return chain
    
    def _get_all_owned_entities(self, data, entity_name):
        """Get all owned entities"""
        owned = set()
        queue = deque([entity_name])
        visited = set()
        
        while queue:
            current = queue.popleft()
            if current in visited:
                continue
            visited.add(current)
            
            children = data['parent_to_children'].get(current, [])
            for child_rel in children:
                child = child_rel['child']
                owned.add(child)
                queue.append(child)
        
        return owned
    
    def _get_entities_up_to_level(self, data, root_entity, max_levels):
        """Get entities up to specified level"""
        selected = set()
        queue = deque([(root_entity, 1)])
        visited = set()
        
        while queue:
            entity, level = queue.popleft()
            if entity in visited or level > max_levels:
                continue
            visited.add(entity)
            selected.add(entity)
            
            children = data['parent_to_children'].get(entity, [])
            for child_rel in children:
                queue.append((child_rel['child'], level + 1))
        
        return selected
    
    def _build_optimized_chart_data(self, data, selected_entities, title):
        """Build optimized chart data structure with multi-parent support"""
        filtered_entities = {name: info for name, info in data['entities'].items() 
                           if name in selected_entities}
        
        filtered_relationships = [rel for rel in data['ownership_relationships']
                                if rel['parent'] in selected_entities and rel['child'] in selected_entities]
        
        # Build enhanced tree structure with multi-parent support
        tree_nodes = self._build_enhanced_tree_structure(filtered_entities, filtered_relationships)
        
        # Create entity list with proper IDs
        entities = []
        for i, (name, info) in enumerate(filtered_entities.items()):
            entity = info.copy()
            entity['id'] = f"{name}_{i}"
            entities.append(entity)
        
        return {
            'entities': entities,
            'relationships': filtered_relationships,
            'tree_nodes': tree_nodes,
            'title': title
        }
    
    def _build_enhanced_tree_structure(self, entities, relationships):
        """Build enhanced hierarchical tree structure with strict level enforcement"""
        print("Building enhanced tree structure with strict level enforcement...")
        
        # Create tree nodes
        nodes = {}
        for name in entities:
            nodes[name] = TreeNode(name, entities[name])
        
        # Store nodes reference for level counting
        self.nodes = nodes
        
        # Build parent-child relationships
        for rel in relationships:
            parent_name = rel['parent']
            child_name = rel['child']
            
            if parent_name in nodes and child_name in nodes:
                parent_node = nodes[parent_name]
                child_node = nodes[child_name]
                
                # Add to parent's children list
                if child_node not in parent_node.children:
                    parent_node.children.append(child_node)
                
                # Add to child's parents list with ownership info
                parent_info = {'node': parent_node, 'ownership': rel['ownership']}
                if parent_info not in child_node.parents:
                    child_node.parents.append(parent_info)
        
        # Find root nodes (entities with no parents)
        roots = [node for node in nodes.values() if not node.parents]
        print(f"Found {len(roots)} root entities")
        
        # Assign levels using intelligent fractional approach
        self._assign_strict_levels_with_sublevel_management(nodes, roots)
        
        return nodes
    
    def _assign_strict_levels_with_sublevel_management(self, nodes, roots):
        """Assign levels with intelligent fractional sub-level management and space optimization"""
        print("Assigning levels with intelligent fractional sub-level management...")
        
        # Phase 1: Assign level 1 to all roots
        for root in roots:
            root.level = 1.0
            root.final_level = 1.0
            print(f"  Root: {root.entity_id} -> Level 1.0")
        
        # Phase 2: Process level by level with intelligent space filling
        processed_levels = set([1.0])
        max_iterations = 20
        iteration = 0
        
        while iteration < max_iterations:
            iteration += 1
            
            # Find all unprocessed nodes that can be assigned
            ready_nodes = []
            for node in nodes.values():
                if node.final_level == 0 and self._can_assign_level(node):
                    ready_nodes.append(node)
            
            if not ready_nodes:
                break
            
            # Group nodes by their calculated target level
            target_level_groups = defaultdict(list)
            for node in ready_nodes:
                target_level = self._calculate_node_level_fractional(node)
                target_level_groups[target_level].append(node)
            
            # Process each target level
            for target_level in sorted(target_level_groups.keys()):
                nodes_for_level = target_level_groups[target_level]
                self._assign_nodes_with_space_optimization(nodes_for_level, target_level, processed_levels)
                
                # Mark this level as processed
                processed_levels.add(target_level)
        
        # Handle any remaining unprocessed nodes (fallback)
        unprocessed_nodes = [node for node in nodes.values() if node.final_level == 0]
        for node in unprocessed_nodes:
            level = self._calculate_node_level_fractional_fallback(node)
            node.level = level
            node.final_level = level
            print(f"  {node.entity_id} -> Level {level} (fallback)")
        
        # Report final level distribution
        level_counts = defaultdict(int)
        for node in nodes.values():
            level_counts[node.final_level] += 1
        
        print(f"Final fractional level distribution: {dict(sorted(level_counts.items()))}")
    
    def _assign_nodes_with_space_optimization(self, nodes_for_level, target_level, processed_levels):
        """Assign nodes to levels with intelligent space optimization"""
        print(f"  Assigning {len(nodes_for_level)} nodes to target level {target_level}")
        
        # Check if target level has space
        current_count_at_target = self._count_nodes_at_level(target_level)
        available_space_at_target = self.max_entities_per_level - current_count_at_target
        
        if len(nodes_for_level) <= available_space_at_target:
            # All nodes fit at target level
            for node in nodes_for_level:
                node.level = target_level
                node.final_level = target_level
                print(f"    {node.entity_id} -> Level {target_level} (fits in existing space)")
        else:
            # Need to split nodes across levels
            nodes_to_assign = list(nodes_for_level)
            
            # First, fill remaining space at target level
            if available_space_at_target > 0:
                nodes_for_target = nodes_to_assign[:available_space_at_target]
                nodes_to_assign = nodes_to_assign[available_space_at_target:]
                
                for node in nodes_for_target:
                    node.level = target_level
                    node.final_level = target_level
                    print(f"    {node.entity_id} -> Level {target_level} (filling remaining space)")
            
            # Assign remaining nodes to fractional levels
            if nodes_to_assign:
                self._assign_to_fractional_levels(nodes_to_assign, target_level)
    
    def _assign_to_fractional_levels(self, nodes, base_level):
        """Assign nodes to fractional levels starting from base_level + 0.5"""
        current_fractional_level = base_level + 0.5
        nodes_to_assign = list(nodes)
        
        while nodes_to_assign:
            # Check how many nodes are already at this fractional level
            current_count = self._count_nodes_at_level(current_fractional_level)
            available_space = self.max_entities_per_level - current_count
            
            # Assign nodes to this fractional level
            nodes_for_this_level = nodes_to_assign[:min(available_space, len(nodes_to_assign))]
            nodes_to_assign = nodes_to_assign[len(nodes_for_this_level):]
            
            for node in nodes_for_this_level:
                node.level = current_fractional_level
                node.final_level = current_fractional_level
                print(f"    {node.entity_id} -> Level {current_fractional_level} (fractional level)")
            
            # Move to next fractional level if needed
            if nodes_to_assign:
                current_fractional_level += 0.25  # Use smaller increments for more levels
    
    def _count_nodes_at_level(self, level):
        """Count how many nodes are already assigned to a specific level"""
        count = 0
        for node in self.nodes.values() if hasattr(self, 'nodes') else []:
            if abs(node.final_level - level) < 0.01:  # Account for floating point precision
                count += 1
        return count
    
    def _calculate_node_level_fractional(self, node):
        """Calculate target level based on parent's fractional levels"""
        if not node.parents:
            return 1.0
        
        # Get all parent levels (including fractional levels)
        parent_levels = [parent['node'].final_level for parent in node.parents if parent['node'].final_level > 0]
        
        if not parent_levels:
            return 1.0
        
        if len(node.parents) == 1:
            # Single parent: target one level below parent (next whole number)
            parent_level = parent_levels[0]
            return math.floor(parent_level) + 1.0
        else:
            # Multiple parents: target one level below the LOWEST (highest level number) parent
            lowest_parent_level = max(parent_levels)
            return math.floor(lowest_parent_level) + 1.0
    
    def _calculate_node_level_fractional_fallback(self, node):
        """Fallback fractional level calculation for nodes with unprocessed parents"""
        if not node.parents:
            return 1.0
        
        # Use assigned parent levels, default to 1.0 for unassigned
        parent_levels = []
        for parent in node.parents:
            if parent['node'].final_level > 0:
                parent_levels.append(parent['node'].final_level)
            else:
                parent_levels.append(1.0)
        
        if len(node.parents) == 1:
            parent_level = parent_levels[0]
            return math.floor(parent_level) + 1.0
        else:
            lowest_parent_level = max(parent_levels)
            return math.floor(lowest_parent_level) + 1.0
    
    def _can_assign_level(self, node):
        """Check if a node can have its level assigned (all parents have levels)"""
        return all(parent['node'].final_level > 0 for parent in node.parents)
    
    def create_presentation(self, chart_data, output_file, use_us_tax_shapes=False):
        """Create PowerPoint presentation with improved positioning"""
        if not chart_data:
            print("No chart data provided")
            return False
        
        entities = chart_data['entities']
        relationships = chart_data['relationships']
        tree_nodes = chart_data['tree_nodes']
        title = chart_data['title']
        
        print(f"Creating presentation: {title}")
        print(f"Entities: {len(entities)}, Relationships: {len(relationships)}")
        
        # Handle case where no entities match the filter
        if not entities:
            print("No entities found matching the criteria - creating empty presentation with message")
            
            prs = Presentation()
            prs.slide_width = self.slide_width
            prs.slide_height = self.slide_height
            
            title_slide_layout = prs.slide_layouts[0]
            slide = prs.slides.add_slide(title_slide_layout)
            slide.shapes.title.text = title
            
            blank_slide_layout = prs.slide_layouts[6]
            slide = prs.slides.add_slide(blank_slide_layout)
            
            textbox = slide.shapes.add_textbox(
                Inches(2), Inches(3), Inches(9), Inches(2)
            )
            text_frame = textbox.text_frame
            text_frame.clear()
            p = text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            
            run = p.add_run()
            run.text = "No entities found matching the specified criteria.\n\nPlease check your filter parameters."
            run.font.size = Pt(18)
            run.font.bold = True
            run.font.color.rgb = RGBColor(180, 180, 180)
            
            try:
                prs.save(output_file)
                print(f"Created presentation with message: {output_file}")
                return True
            except Exception as e:
                print(f"Error saving presentation: {e}")
                return False
        
        # Create presentation
        prs = Presentation()
        prs.slide_width = self.slide_width
        prs.slide_height = self.slide_height
        
        # Title slide
        title_slide_layout = prs.slide_layouts[0]
        slide = prs.slides.add_slide(title_slide_layout)
        slide.shapes.title.text = title
        
        # Chart slide
        blank_slide_layout = prs.slide_layouts[6]
        slide = prs.slides.add_slide(blank_slide_layout)
        
        # IMPROVED POSITIONING with intelligent fractional level management
        positions, box_width, box_height = self._calculate_improved_positions(entities, tree_nodes)
        
        # Add entity shapes
        for entity in entities:
            if entity['id'] in positions:
                shape_type = self.get_entity_shape_type(entity['type'], use_us_tax_shapes)
                entity['shape_type'] = shape_type
                self._add_entity_shape(slide, entity, positions[entity['id']], box_width, box_height)
        
        # Add clean connecting lines
        self._add_orthogonal_connecting_lines(slide, entities, relationships, positions, box_width, box_height)
        
        # Save presentation
        try:
            prs.save(output_file)
            print(f"Successfully created: {output_file}")
            return True
        except Exception as e:
            print(f"Error saving presentation: {e}")
            return False
    
    def _calculate_improved_positions(self, entities, tree_nodes):
        """Calculate positions with intelligent fractional level management and space optimization"""
        print("Calculating improved positions with intelligent fractional level management...")
        
        # Group entities by their fractional level
        level_groups = defaultdict(list)
        for entity in entities:
            entity_name = entity['name']
            if entity_name in tree_nodes:
                node = tree_nodes[entity_name]
                level_groups[node.final_level].append(entity)
        
        # Calculate slide parameters
        slide_usable_width = 12.5
        slide_usable_height = 6.5
        
        # Calculate layout metrics
        total_levels = len(level_groups)
        max_entities_in_any_level = max(len(level_entities) for level_entities in level_groups.values())
        
        print(f"Layout: {total_levels} fractional levels, max {max_entities_in_any_level} entities per level")
        
        # Adaptive sizing based on complexity
        if max_entities_in_any_level <= 3:
            box_width = 2.0
            box_height = 0.7
            h_gap = 0.5
        elif max_entities_in_any_level <= 6:
            box_width = 1.6
            box_height = 0.6
            h_gap = 0.3
        else:
            box_width = max(1.0, slide_usable_width / max_entities_in_any_level * 0.8)
            box_height = 0.5
            h_gap = max(0.15, box_width * 0.1)
        
        # Calculate vertical spacing with fractional level support
        if total_levels > 1:
            # Use smaller gaps for fractional levels
            base_v_gap = 0.8
            fractional_v_gap = 0.4  # Smaller gap for fractional levels
            
            # Calculate total height needed
            whole_levels = len([level for level in level_groups.keys() if level == int(level)])
            fractional_levels = total_levels - whole_levels
            
            total_height_needed = (whole_levels * (box_height + base_v_gap) + 
                                 fractional_levels * (box_height + fractional_v_gap))
            
            if total_height_needed > slide_usable_height:
                # Compress spacing
                scale_factor = slide_usable_height / total_height_needed * 0.9
                base_v_gap *= scale_factor
                fractional_v_gap *= scale_factor
        else:
            base_v_gap = 0.8
            fractional_v_gap = 0.4
        
        print(f"Box sizing: {box_width:.2f}\"x{box_height:.2f}\", gaps: h={h_gap:.2f}\" v_base={base_v_gap:.2f}\" v_frac={fractional_v_gap:.2f}\"")
        
        # Calculate Y positions for each fractional level
        positions = {}
        current_y = 0.3
        
        # Process levels in sorted order (including fractional levels)
        for level_num in sorted(level_groups.keys()):
            entities_in_level = level_groups[level_num]
            
            print(f"Positioning Level {level_num}: {len(entities_in_level)} entities at Y={current_y:.2f}\"")
            
            # Position entities in this level with guaranteed no overlap
            self._position_entities_in_row(entities_in_level, tree_nodes, positions, current_y, 
                                          slide_usable_width, box_width, box_height, h_gap)
            
            # Calculate gap to next level
            if level_num == int(level_num):  # Whole number level
                v_gap = base_v_gap
            else:  # Fractional level
                v_gap = fractional_v_gap
            
            current_y += box_height + v_gap
        
        print(f"Positioned {len(positions)} entities with intelligent fractional level management")
        return positions, Inches(box_width), Inches(box_height)
    
    def _position_entities_in_row(self, entities_in_row, tree_nodes, positions, y_pos, 
                                 slide_width, box_width, box_height, h_gap):
        """Position entities in a single row with no overlaps"""
        if not entities_in_row:
            return
        
        # Calculate total width needed for this row
        num_entities = len(entities_in_row)
        total_width = num_entities * box_width + (num_entities - 1) * h_gap
        
        # Center the row on the slide
        available_width = slide_width
        if total_width <= available_width:
            start_x = 0.5 + (available_width - total_width) / 2
            actual_gap = h_gap
        else:
            # Compress if necessary
            start_x = 0.5
            actual_gap = (available_width - num_entities * box_width) / max(1, num_entities - 1)
            actual_gap = max(0.1, actual_gap)  # Minimum gap
        
        # Position each entity
        current_x = start_x
        for entity in entities_in_row:
            node = tree_nodes[entity['name']]
            
            positions[entity['id']] = {
                'left': Inches(current_x),
                'top': Inches(y_pos),
                'center_x': current_x + box_width / 2,
                'center_y': y_pos + box_height / 2,
                'level': node.final_level
            }
            
            # Store position in node for connection line calculations
            node.x_position = current_x + box_width / 2
            node.y_position = y_pos + box_height / 2
            
            print(f"    {entity['name']}: positioned at ({current_x:.2f}, {y_pos:.2f})")
            
            current_x += box_width + actual_gap
    
    def _add_entity_shape(self, slide, entity, position, box_width, box_height):
        """Add entity shape to slide"""
        shape_type = entity.get('shape_type', 'rectangle')
        
        # Create shape
        shape_map = {
            'circle': MSO_SHAPE.OVAL,
            'triangle': MSO_SHAPE.ISOSCELES_TRIANGLE,
            'pentagon': MSO_SHAPE.REGULAR_PENTAGON,
            'hexagon': MSO_SHAPE.HEXAGON,
            'diamond': MSO_SHAPE.DIAMOND,
            'rectangle': MSO_SHAPE.RECTANGLE
        }
        
        shape = slide.shapes.add_shape(
            shape_map.get(shape_type, MSO_SHAPE.RECTANGLE),
            position['left'], position['top'], box_width, box_height
        )
        
        # Format shape
        fill = shape.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(65, 105, 225)  # Royal Blue
        
        line = shape.line
        line.color.rgb = RGBColor(0, 0, 0)
        line.width = Pt(2)
        
        # Add text
        text_frame = shape.text_frame
        text_frame.margin_left = Inches(0.05)
        text_frame.margin_right = Inches(0.05)
        text_frame.margin_top = Inches(0.05)
        text_frame.margin_bottom = Inches(0.05)
        
        text_frame.clear()
        p = text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        
        # Entity name
        run = p.add_run()
        run.text = entity['name']
        run.font.size = Pt(max(8, min(12, int(box_width.inches * 5))))
        run.font.bold = True
        run.font.color.rgb = RGBColor(255, 255, 255)
        
        # Add jurisdiction
        if entity.get('jurisdiction'):
            run2 = p.add_run()
            run2.text = f"\n({entity['jurisdiction']})"
            run2.font.size = Pt(max(6, int(box_width.inches * 3)))
            run2.font.color.rgb = RGBColor(255, 255, 255)
    
    def _add_orthogonal_connecting_lines(self, slide, entities, relationships, positions, box_width, box_height):
        """Add clean orthogonal connecting lines that route through white space between boxes"""
        print("Drawing clean orthogonal connecting lines...")
        
        # Create entity name to ID mapping
        name_to_id = {entity['name']: entity['id'] for entity in entities}
        
        # Convert relationships to use entity IDs
        id_relationships = []
        for rel in relationships:
            if rel['parent'] in name_to_id and rel['child'] in name_to_id:
                id_relationships.append({
                    'parent': name_to_id[rel['parent']],
                    'child': name_to_id[rel['child']],
                    'ownership': rel['ownership']
                })
        
        # Group relationships by parent for easier processing
        parent_to_children = defaultdict(list)
        for rel in id_relationships:
            if rel['parent'] in positions and rel['child'] in positions:
                parent_to_children[rel['parent']].append(rel)
        
        # Draw connections with simple orthogonal routing
        for parent_id, child_rels in parent_to_children.items():
            parent_pos = positions[parent_id]
            
            if len(child_rels) == 1:
                # Single child - simple L-shaped routing
                child_rel = child_rels[0]
                child_pos = positions[child_rel['child']]
                self._draw_simple_connection(slide, parent_pos, child_pos, box_width, box_height, child_rel['ownership'])
            else:
                # Multiple children - distribution system
                self._draw_multi_child_distribution(slide, parent_pos, child_rels, positions, box_width, box_height)
        
        print(f"Drew clean connections for {len(parent_to_children)} parent-child groups")
    
    def _draw_simple_connection(self, slide, parent_pos, child_pos, box_width, box_height, ownership):
        """Draw a simple, clean connection between parent and child that routes around entities"""
        # Calculate connection points
        parent_center_x = parent_pos['center_x']
        parent_bottom_y = parent_pos['top'].inches + box_height.inches
        child_center_x = child_pos['center_x']
        child_top_y = child_pos['top'].inches
        
        if abs(parent_center_x - child_center_x) < 0.1:
            # Vertically aligned - direct line if no obstruction
            line = slide.shapes.add_connector(
                1, Inches(parent_center_x), Inches(parent_bottom_y),
                Inches(child_center_x), Inches(child_top_y)
            )
            self._format_connection_line_with_arrow(line)
            
            # Add ownership label near the arrow head (child end)
            if ownership != 1.0:
                label_y = child_top_y - 0.15  # Position above the child box
                self._add_simple_ownership_label(slide, parent_center_x + 0.2, label_y, ownership)
        else:
            # L-shaped connection: route through white space
            # Calculate a safe routing level that avoids entities
            vertical_gap = child_top_y - parent_bottom_y
            
            # Route at a level that's clear of entities (use 1/3 down from parent)
            route_y = parent_bottom_y + (vertical_gap * 0.3)
            
            # Ensure we don't route too close to entities
            if vertical_gap < 1.0:  # If entities are close together
                route_y = parent_bottom_y + 0.3  # Fixed offset
            
            # First segment: vertical down from parent
            line1 = slide.shapes.add_connector(
                1, Inches(parent_center_x), Inches(parent_bottom_y),
                Inches(parent_center_x), Inches(route_y)
            )
            self._format_connection_line(line1)
            
            # Second segment: horizontal across
            line2 = slide.shapes.add_connector(
                1, Inches(parent_center_x), Inches(route_y),
                Inches(child_center_x), Inches(route_y)
            )
            self._format_connection_line(line2)
            
            # Third segment: vertical down to child (with arrow)
            line3 = slide.shapes.add_connector(
                1, Inches(child_center_x), Inches(route_y),
                Inches(child_center_x), Inches(child_top_y)
            )
            self._format_connection_line_with_arrow(line3)
            
            # Add ownership label near the arrow head (above child)
            if ownership != 1.0:
                label_y = child_top_y - 0.15  # Position above the child box
                self._add_simple_ownership_label(slide, child_center_x + 0.2, label_y, ownership)
    
    def _draw_multi_child_distribution(self, slide, parent_pos, child_rels, positions, box_width, box_height):
        """Draw distribution system for parent with multiple children that routes in white space"""
        parent_center_x = parent_pos['center_x']
        parent_bottom_y = parent_pos['top'].inches + box_height.inches
        
        # Get all child positions
        child_positions = []
        for rel in child_rels:
            child_pos = positions[rel['child']]
            child_positions.append({
                'center_x': child_pos['center_x'],
                'top_y': child_pos['top'].inches,
                'ownership': rel['ownership']
            })
        
        # Calculate a safe distribution level that routes in white space
        child_top_y = min(cp['top_y'] for cp in child_positions)
        vertical_gap = child_top_y - parent_bottom_y
        
        # Route distribution line at 1/3 down to avoid entities
        distribution_y = parent_bottom_y + (vertical_gap * 0.3)
        if vertical_gap < 1.0:  # If entities are close
            distribution_y = parent_bottom_y + 0.3  # Fixed offset
        
        # Find horizontal span
        child_x_positions = [cp['center_x'] for cp in child_positions]
        leftmost_x = min(child_x_positions + [parent_center_x])
        rightmost_x = max(child_x_positions + [parent_center_x])
        
        # Draw main drop from parent
        line1 = slide.shapes.add_connector(
            1, Inches(parent_center_x), Inches(parent_bottom_y),
            Inches(parent_center_x), Inches(distribution_y)
        )
        self._format_connection_line(line1)
        
        # Draw horizontal distribution line
        line2 = slide.shapes.add_connector(
            1, Inches(leftmost_x), Inches(distribution_y),
            Inches(rightmost_x), Inches(distribution_y)
        )
        self._format_connection_line(line2)
        
        # Draw drops to each child
        for child_info in child_positions:
            child_center_x = child_info['center_x']
            child_top_y = child_info['top_y']
            ownership = child_info['ownership']
            
            # Drop line to child (with arrow)
            line3 = slide.shapes.add_connector(
                1, Inches(child_center_x), Inches(distribution_y),
                Inches(child_center_x), Inches(child_top_y)
            )
            self._format_connection_line_with_arrow(line3)
            
            # Add ownership label near the arrow head (above child)
            if ownership != 1.0:
                label_y = child_top_y - 0.15  # Position above the child box
                self._add_simple_ownership_label(slide, child_center_x + 0.2, label_y, ownership)
    
    def _format_connection_line(self, line):
        """Apply standard formatting to connection lines"""
        line.line.color.rgb = RGBColor(0, 0, 0)
        line.line.width = Pt(2)
    
    def _format_connection_line_with_arrow(self, line):
        """Apply formatting to connection lines with arrow pointing to child"""
        line.line.color.rgb = RGBColor(0, 0, 0)
        line.line.width = Pt(2)
        # Add arrow head pointing to the end (child)
        line.line.end_arrow_type = 2  # Arrow head
        line.line.end_arrow_length = 2  # Medium arrow
        line.line.end_arrow_width = 2   # Medium arrow
    
    def _add_simple_ownership_label(self, slide, x, y, ownership):
        """Add a white ownership label with black text near arrow head"""
        ownership_pct = ownership * 100
        
        # Create compact white label with black text
        textbox = slide.shapes.add_textbox(
            Inches(x - 0.15), Inches(y - 0.06),
            Inches(0.3), Inches(0.12)
        )
        
        text_frame = textbox.text_frame
        text_frame.margin_left = Inches(0.01)
        text_frame.margin_right = Inches(0.01)
        text_frame.margin_top = Inches(0.005)
        text_frame.margin_bottom = Inches(0.005)
        
        text_frame.clear()
        p = text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        
        run = p.add_run()
        run.text = f"{ownership_pct:.0f}%"
        run.font.size = Pt(8)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0, 0, 0)  # Black text
        
        # White background with black border
        textbox.fill.solid()
        textbox.fill.fore_color.rgb = RGBColor(255, 255, 255)  # White background
        textbox.line.color.rgb = RGBColor(0, 0, 0)  # Black border
        textbox.line.width = Pt(1)


def main():
    parser = argparse.ArgumentParser(description='Create improved organizational charts from Excel data')
    parser.add_argument('input_file', help='Input Excel file (.xlsx)')
    parser.add_argument('--output', '-o', help='Output PowerPoint file (.pptx)', default='org_chart.pptx')
    parser.add_argument('--chart-type', choices=['all', 'jurisdiction', 'business', 'entity', 'combined'], 
                        required=True, help='Type of chart to create')
    
    # Filter options
    parser.add_argument('--filter', help='Filter value for jurisdiction or business type')
    parser.add_argument('--jurisdiction', help='Jurisdiction filter')
    parser.add_argument('--business', help='Business type filter')
    parser.add_argument('--entity', help='Entity name for entity-focused charts')
    parser.add_argument('--direction', choices=['up', 'down', 'both'], default='both',
                        help='Direction for entity-focused charts')
    parser.add_argument('--us-tax-shapes', action='store_true', 
                        help='Use US tax-specific shapes')
    
    args = parser.parse_args()
    
    # Validate inputs
    if not args.input_file.lower().endswith('.xlsx'):
        print("Error: Input file must be an Excel file (.xlsx)")
        sys.exit(1)
    
    if not args.output.lower().endswith('.pptx'):
        args.output += '.pptx'
    
    # Create generator
    generator = ImprovedOrgChartGenerator()
    
    # Parse data
    print(f"Processing {args.input_file}...")
    data = generator.parse_excel(args.input_file)
    
    if not data:
        print("Failed to parse Excel file")
        sys.exit(1)
    
    # Create chart
    try:
        chart_data = generator.filter_entities(
            data, 
            args.chart_type,
            filter=args.filter,
            jurisdiction=args.jurisdiction,
            business=args.business,
            entity=args.entity,
            direction=args.direction
        )
        
        if not chart_data:
            print("No entities found matching the specified criteria")
            sys.exit(1)
        
        # Create presentation
        success = generator.create_presentation(chart_data, args.output, args.us_tax_shapes)
        
        if success:
            print(f"\nSuccessfully created: {args.output}")
            print(f"Chart type: {args.chart_type}")
            print(f"Entities: {len(chart_data['entities'])}")
            print(f"Relationships: {len(chart_data['relationships'])}")
            print("\nFeatures applied:")
            print("✓ Clean orthogonal connection lines")
            print("✓ Arrow heads pointing to children (→)")
            print("✓ Intelligent fractional level system with space optimization")
            print("✓ Simple shortest-path routing in white space")
            print("✓ Professional L-shaped and distribution connections")
            print("✓ Guaranteed no-overlap entity positioning")
        else:
            print("Failed to create presentation")
            sys.exit(1)
            
    except Exception as e:
        print(f"Error creating chart: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)

if __name__ == "__main__":
    main()