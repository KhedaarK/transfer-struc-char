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
    
    def get_available_options(self, data):
        """Extract available options for dropdowns from parsed data"""
        if not data or 'entities' not in data:
            return {
                'jurisdictions': [],
                'business_types': [],
                'entities': [],
                'total_entities': 0,
                'total_relationships': 0
            }
        
        entities = data['entities']
        jurisdictions = set()
        business_types = set()
        entity_names = []
        
        for name, entity in entities.items():
            # Collect jurisdictions
            jurisdiction = str(entity.get('jurisdiction', '')).strip()
            if jurisdiction and jurisdiction != 'nan' and jurisdiction.lower() not in ['none', '', 'nan']:
                jurisdictions.add(jurisdiction)
            
            # Collect business types from all three business type fields
            for i in range(1, 4):
                business_type = str(entity.get(f'business_type_{i}', '')).strip()
                if business_type and business_type != 'nan' and business_type.lower() not in ['none', '', 'nan']:
                    business_types.add(business_type)
            
            # Collect entity names
            entity_names.append(name)
        
        return {
            'jurisdictions': sorted(list(jurisdictions)),
            'business_types': sorted(list(business_types)),
            'entities': sorted(entity_names),
            'total_entities': len(entities),
            'total_relationships': len(data.get('ownership_relationships', []))
        }
    
    def filter_entities(self, data, chart_type, **kwargs):
        """Filter entities based on chart type and criteria, with automatic splitting for large datasets"""
        if chart_type == 'all':
            return self._create_all_entities_chart_with_splitting(data)
        elif chart_type == 'jurisdiction':
            jurisdiction = kwargs.get('filter', kwargs.get('jurisdiction'))
            return self._create_jurisdiction_chart_with_splitting(data, jurisdiction)
        elif chart_type == 'business':
            business_type = kwargs.get('filter', kwargs.get('business'))
            return self._create_business_type_chart_with_splitting(data, business_type)
        elif chart_type == 'entity':
            entity_name = kwargs.get('entity')
            direction = kwargs.get('direction', 'both')
            return self._create_entity_focused_chart_with_splitting(data, entity_name, direction)
        elif chart_type == 'combined':
            jurisdiction = kwargs.get('jurisdiction')
            business_type = kwargs.get('business')
            return self._create_combined_chart_with_splitting(data, jurisdiction, business_type)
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
        """Create chart filtered by jurisdiction with complete ownership chains"""
        print(f"Creating chart for jurisdiction: {jurisdiction}")
        
        jurisdiction_entities = set()
        for name, entity in data['entities'].items():
            if entity['jurisdiction'].lower() == jurisdiction.lower():
                jurisdiction_entities.add(name)
        
        print(f"Found {len(jurisdiction_entities)} entities in {jurisdiction}")
        
        # Start with the jurisdiction entities
        selected_entities = set(jurisdiction_entities)
        
        # Add complete ownership chains from root to each jurisdiction entity
        for entity in jurisdiction_entities:
            ownership_chain = self._get_ownership_chain_to_root(data, entity)
            selected_entities.update(ownership_chain)
        
        # Find all root entities in the selected set
        children = set(data['child_to_parents'].keys())
        all_roots = set(data['parent_to_children'].keys()) - children
        selected_roots = [root for root in all_roots if root in selected_entities]
        
        # For each root, add complete paths down to jurisdiction entities
        for root in selected_roots:
            paths_to_jurisdiction = self._get_all_paths_to_target_entities(data, root, jurisdiction_entities)
            for path in paths_to_jurisdiction:
                selected_entities.update(path)
        
        print(f"Selected {len(selected_entities)} entities including complete ownership chains")
        return self._build_optimized_chart_data(data, selected_entities, f"Structure - {jurisdiction}")
    
    def _create_business_type_chart(self, data, business_type):
        """Create chart filtered by business type with complete ownership chains"""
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
        
        # Start with the business type entities
        selected_entities = set(business_entities)
        
        # Add complete ownership chains from root to each business entity
        for entity in business_entities:
            ownership_chain = self._get_ownership_chain_to_root(data, entity)
            selected_entities.update(ownership_chain)
        
        # Find all root entities in the selected set
        children = set(data['child_to_parents'].keys())
        all_roots = set(data['parent_to_children'].keys()) - children
        selected_roots = [root for root in all_roots if root in selected_entities]
        
        # For each root, add complete paths down to business entities
        for root in selected_roots:
            paths_to_business = self._get_all_paths_to_target_entities(data, root, business_entities)
            for path in paths_to_business:
                selected_entities.update(path)
        
        print(f"Selected {len(selected_entities)} entities including complete ownership chains")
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
        """Create chart with combined filters and complete ownership chains"""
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
        
        # Start with the matching entities
        selected_entities = set(matching_entities)
        
        # Add complete ownership chains from root to each matching entity
        for entity in matching_entities:
            ownership_chain = self._get_ownership_chain_to_root(data, entity)
            selected_entities.update(ownership_chain)
        
        # Find all root entities in the selected set
        children = set(data['child_to_parents'].keys())
        all_roots = set(data['parent_to_children'].keys()) - children
        selected_roots = [root for root in all_roots if root in selected_entities]
        
        # For each root, add complete paths down to matching entities
        for root in selected_roots:
            paths_to_matching = self._get_all_paths_to_target_entities(data, root, matching_entities)
            for path in paths_to_matching:
                selected_entities.update(path)
        
        print(f"Selected {len(selected_entities)} entities including complete ownership chains")
        return self._build_optimized_chart_data(data, selected_entities, f"Structure - {jurisdiction} + {business_type}")
    
    # ========== NEW SPLITTING METHODS ==========
    
    def _create_all_entities_chart_with_splitting(self, data):
        """Create chart with all entities, automatically splitting if > 25 entities"""
        print("Creating chart for ALL entities with automatic splitting...")
        
        children = set(data['child_to_parents'].keys())
        parents = set(data['parent_to_children'].keys())
        roots = parents - children
        
        if not roots:
            print("No root entity found!")
            return None
            
        primary_root = max(roots, key=lambda x: len(data['parent_to_children'].get(x, [])))
        print(f"Primary root: {primary_root}")
        
        # Get all entities first
        all_entities = set(data['entities'].keys())
        print(f"Total entities: {len(all_entities)}")
        
        if len(all_entities) <= 25:
            # No splitting needed
            return self._create_all_entities_chart(data)
        
        # Need to split - first by jurisdiction, then by business type if needed
        print(f"Splitting {len(all_entities)} entities (>25 threshold)")
        return self._split_entities_by_jurisdiction_then_business(data, all_entities, "Complete Structure")
    
    def _create_jurisdiction_chart_with_splitting(self, data, jurisdiction):
        """Create jurisdiction chart with automatic splitting if > 25 entities"""
        print(f"Creating chart for jurisdiction: {jurisdiction} with automatic splitting...")
        
        # Get all entities for this jurisdiction
        jurisdiction_entities = set()
        for name, entity in data['entities'].items():
            if entity['jurisdiction'].lower() == jurisdiction.lower():
                jurisdiction_entities.add(name)
        
        print(f"Found {len(jurisdiction_entities)} entities in {jurisdiction}")
        
        # Build complete ownership chain
        selected_entities = set(jurisdiction_entities)
        for entity in jurisdiction_entities:
            ownership_chain = self._get_ownership_chain_to_root(data, entity)
            selected_entities.update(ownership_chain)
        
        # Add complete paths from roots
        children = set(data['child_to_parents'].keys())
        all_roots = set(data['parent_to_children'].keys()) - children
        selected_roots = [root for root in all_roots if root in selected_entities]
        
        for root in selected_roots:
            paths_to_jurisdiction = self._get_all_paths_to_target_entities(data, root, jurisdiction_entities)
            for path in paths_to_jurisdiction:
                selected_entities.update(path)
        
        print(f"Selected {len(selected_entities)} entities including complete ownership chains")
        
        if len(selected_entities) <= 25:
            # No splitting needed
            return self._create_jurisdiction_chart(data, jurisdiction)
        
        # Need to split by business type
        print(f"Splitting {len(selected_entities)} entities by business type (>25 threshold)")
        return self._smart_split_by_business_type(data, selected_entities, f"Structure - {jurisdiction}")
    
    def _create_business_type_chart_with_splitting(self, data, business_type):
        """Create business type chart with automatic splitting if > 25 entities"""
        print(f"Creating chart for business type: {business_type} with automatic splitting...")
        
        # Get all entities for this business type
        business_entities = set()
        for name, entity in data['entities'].items():
            business_types = [
                entity.get('business_type_1', ''),
                entity.get('business_type_2', ''),
                entity.get('business_type_3', '')
            ]
            business_types_str = [str(bt).strip() for bt in business_types if bt and str(bt).strip() and str(bt).lower() != 'nan']
            
            if any(business_type.lower() in bt.lower() for bt in business_types_str):
                business_entities.add(name)
        
        print(f"Found {len(business_entities)} entities with business type '{business_type}'")
        
        # Build complete ownership chain
        selected_entities = set(business_entities)
        for entity in business_entities:
            ownership_chain = self._get_ownership_chain_to_root(data, entity)
            selected_entities.update(ownership_chain)
        
        # Add complete paths from roots
        children = set(data['child_to_parents'].keys())
        all_roots = set(data['parent_to_children'].keys()) - children
        selected_roots = [root for root in all_roots if root in selected_entities]
        
        for root in selected_roots:
            paths_to_business = self._get_all_paths_to_target_entities(data, root, business_entities)
            for path in paths_to_business:
                selected_entities.update(path)
        
        print(f"Selected {len(selected_entities)} entities including complete ownership chains")
        
        if len(selected_entities) <= 25:
            # No splitting needed
            return self._create_business_type_chart(data, business_type)
        
        # Need to split by jurisdiction
        print(f"Splitting {len(selected_entities)} entities by jurisdiction (>25 threshold)")
        return self._smart_split_by_jurisdiction(data, selected_entities, f"Structure - {business_type}")
    
    def _create_entity_focused_chart_with_splitting(self, data, entity_name, direction):
        """Create entity-focused chart with automatic splitting for top & down if > 25 entities"""
        print(f"Creating chart for entity: {entity_name}, direction: {direction} with automatic splitting...")
        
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
        
        print(f"Selected {len(selected_entities)} entities for {direction} direction")
        
        if len(selected_entities) <= 25:
            # No splitting needed
            return self._create_entity_focused_chart(data, entity_name, direction)
        
        # Need to split top & down into separate slides if direction is 'both'
        if direction == 'both':
            print(f"Splitting entity {entity_name} into separate top and down charts (>25 threshold)")
            return self._split_entity_top_and_down(data, entity_name)
        else:
            # For 'up' or 'down' only, split by jurisdiction then business type
            print(f"Splitting {direction} entities by jurisdiction then business type (>25 threshold)")
            title = f"{entity_name} - {direction.title()}"
            return self._split_entities_by_jurisdiction_then_business(data, selected_entities, title)
    
    def _create_combined_chart_with_splitting(self, data, jurisdiction, business_type):
        """Create combined chart with automatic splitting if > 25 entities"""
        print(f"Creating combined chart: {jurisdiction} + {business_type} with automatic splitting...")
        
        # Get matching entities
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
                business_types_str = [str(bt).strip() for bt in business_types if bt and str(bt).strip() and str(bt).lower() != 'nan']
                business_match = any(business_type.lower() in bt.lower() for bt in business_types_str)
            
            if jurisdiction_match and business_match:
                matching_entities.add(name)
        
        print(f"Found {len(matching_entities)} entities matching both criteria")
        
        # Build complete ownership chain
        selected_entities = set(matching_entities)
        for entity in matching_entities:
            ownership_chain = self._get_ownership_chain_to_root(data, entity)
            selected_entities.update(ownership_chain)
        
        # Add complete paths from roots
        children = set(data['child_to_parents'].keys())
        all_roots = set(data['parent_to_children'].keys()) - children
        selected_roots = [root for root in all_roots if root in selected_entities]
        
        for root in selected_roots:
            paths_to_matching = self._get_all_paths_to_target_entities(data, root, matching_entities)
            for path in paths_to_matching:
                selected_entities.update(path)
        
        print(f"Selected {len(selected_entities)} entities including complete ownership chains")
        
        if len(selected_entities) <= 25:
            # No splitting needed
            return self._create_combined_chart(data, jurisdiction, business_type)
        
        # For combined filters, we can't split further - just create the chart with all entities
        print(f"Creating combined chart with {len(selected_entities)} entities (exceeds 25 but can't split further)")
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
    
    def _get_all_paths_to_target_entities(self, data, root_entity, target_entities):
        """Get all complete paths from root to target entities, ensuring no missing intermediate nodes"""
        all_paths = []
        
        def find_paths_recursive(current_entity, current_path, visited):
            # Avoid cycles
            if current_entity in visited:
                return
            
            visited.add(current_entity)
            current_path.append(current_entity)
            
            # If we've reached a target entity, save this path
            if current_entity in target_entities:
                all_paths.append(list(current_path))
            
            # Continue to children
            children = data['parent_to_children'].get(current_entity, [])
            for child_rel in children:
                child = child_rel['child']
                find_paths_recursive(child, current_path, visited.copy())
            
            current_path.pop()
        
        # Start the recursive search from the root
        find_paths_recursive(root_entity, [], set())
        
        print(f"Found {len(all_paths)} complete paths from {root_entity} to target entities")
        return all_paths
    
    # ========== SPLITTING HELPER METHODS ==========
    
    def _split_entities_by_jurisdiction_then_business(self, data, entities, base_title):
        """Intelligently split entities by jurisdiction first, then by business type if needed"""
        print(f"Smart splitting: {len(entities)} entities for '{base_title}'")
        
        # First, analyze the data to understand jurisdiction distribution
        jurisdiction_analysis = self._analyze_entity_distribution_by_jurisdiction(data, entities)
        print(f"Found {len(jurisdiction_analysis)} jurisdictions")
        
        slides = []
        for jurisdiction, jurisdiction_entities in jurisdiction_analysis.items():
            entity_count = len(jurisdiction_entities)
            print(f"Processing jurisdiction '{jurisdiction}': {entity_count} entities")
            
            if entity_count <= 25:
                # No further splitting needed
                chart_data = self._build_optimized_chart_data(data, jurisdiction_entities, f"{base_title} - {jurisdiction}")
                chart_data['slide_title'] = f"{base_title} - {jurisdiction}"
                slides.append(chart_data)
                print(f"  ✓ Single slide created for {jurisdiction}")
            else:
                # Need to split by business type
                print(f"  ↳ {jurisdiction} has {entity_count} entities, splitting by business type...")
                business_slides = self._smart_split_by_business_type(data, jurisdiction_entities, f"{base_title} - {jurisdiction}")
                
                if isinstance(business_slides, dict) and business_slides.get('is_multiple_slides'):
                    slides.extend(business_slides['slides'])
                    print(f"  ✓ Created {len(business_slides['slides'])} business type slides for {jurisdiction}")
                elif business_slides:
                    slides.append(business_slides)
                    print(f"  ✓ Created 1 slide for {jurisdiction}")
        
        # Filter out any empty slides and validate
        valid_slides = [slide for slide in slides if slide and slide.get('entities')]
        
        print(f"Final result: {len(valid_slides)} valid slides from jurisdiction→business splitting")
        
        return {
            'is_multiple_slides': True,
            'slides': valid_slides,
            'base_title': base_title
        }
    
    def _split_entities_by_jurisdiction(self, data, entities, base_title):
        """Split entities by jurisdiction with intelligent validation"""
        return self._smart_split_by_jurisdiction(data, entities, base_title)
    
    def _split_entities_by_business_type(self, data, entities, base_title):
        """Split entities by business type with intelligent validation"""
        return self._smart_split_by_business_type(data, entities, base_title)
    
    def _split_entity_top_and_down(self, data, entity_name):
        """Split entity into separate top (ownership chain) and down (subsidiaries) slides"""
        slides = []
        
        # Create 'up' slide (ownership chain)
        up_entities = {entity_name}
        ownership_chain = self._get_ownership_chain_to_root(data, entity_name)
        up_entities.update(ownership_chain)
        
        up_chart_data = self._build_optimized_chart_data(data, up_entities, f"{entity_name} - Ownership Chain")
        up_chart_data['slide_title'] = f"{entity_name} - Ownership Chain"
        slides.append(up_chart_data)
        
        # Create 'down' slide (subsidiaries)
        down_entities = {entity_name}
        owned_entities = self._get_all_owned_entities(data, entity_name)
        down_entities.update(owned_entities)
        
        down_chart_data = self._build_optimized_chart_data(data, down_entities, f"{entity_name} - Subsidiaries")
        down_chart_data['slide_title'] = f"{entity_name} - Subsidiaries"
        slides.append(down_chart_data)
        
        return {
            'is_multiple_slides': True,
            'slides': slides,
            'base_title': f"{entity_name} - Complete Structure"
        }
    
    # ========== INTELLIGENT DATA ANALYSIS METHODS ==========
    
    def _analyze_entity_distribution_by_jurisdiction(self, data, entities):
        """Analyze how entities are distributed across jurisdictions with root-based ownership chains"""
        # First, identify target entities for each jurisdiction
        jurisdiction_targets = defaultdict(set)
        
        for entity_name in entities:
            if entity_name in data['entities']:
                entity_info = data['entities'][entity_name]
                jurisdiction = str(entity_info.get('jurisdiction', 'Unknown')).strip()
                
                # Clean up jurisdiction names
                if not jurisdiction or jurisdiction.lower() in ['', 'nan', 'none']:
                    jurisdiction = 'Unknown'
                    
                jurisdiction_targets[jurisdiction].add(entity_name)
        
        # Now for each jurisdiction, build complete ownership chains from roots
        jurisdiction_groups = {}
        children = set(data['child_to_parents'].keys())
        all_roots = set(data['parent_to_children'].keys()) - children
        
        for jurisdiction, target_entities in jurisdiction_targets.items():
            complete_chain = set()
            
            # Add the target entities
            complete_chain.update(target_entities)
            
            # Add ownership chains to root for each target entity
            for entity in target_entities:
                ownership_chain = self._get_ownership_chain_to_root(data, entity)
                complete_chain.update(ownership_chain)
            
            # Find roots that connect to our target entities
            connected_roots = []
            for root in all_roots:
                if root in complete_chain:
                    connected_roots.append(root)
            
            # For each connected root, add complete paths to target entities
            for root in connected_roots:
                paths_to_targets = self._get_all_paths_to_target_entities(data, root, target_entities)
                for path in paths_to_targets:
                    complete_chain.update(path)
            
            jurisdiction_groups[jurisdiction] = complete_chain
        
        # Sort by entity count (descending) for better organization
        sorted_jurisdictions = dict(sorted(jurisdiction_groups.items(), 
                                         key=lambda x: len(x[1]), reverse=True))
        
        return sorted_jurisdictions
    
    def _analyze_entity_distribution_by_business_type(self, data, entities):
        """Analyze how entities are distributed across business types with root-based ownership chains"""
        # First, identify target entities for each business type
        business_targets = defaultdict(set)
        
        for entity_name in entities:
            if entity_name in data['entities']:
                entity_info = data['entities'][entity_name]
                
                # Check all three business type fields and use the first non-empty one
                business_type = None
                for i in range(1, 4):
                    bt = str(entity_info.get(f'business_type_{i}', '')).strip()
                    if bt and bt.lower() not in ['', 'nan', 'none']:
                        business_type = bt
                        break
                
                if not business_type:
                    business_type = 'Unknown'
                    
                business_targets[business_type].add(entity_name)
        
        # Now for each business type, build complete ownership chains from roots
        business_groups = {}
        children = set(data['child_to_parents'].keys())
        all_roots = set(data['parent_to_children'].keys()) - children
        
        for business_type, target_entities in business_targets.items():
            complete_chain = set()
            
            # Add the target entities
            complete_chain.update(target_entities)
            
            # Add ownership chains to root for each target entity
            for entity in target_entities:
                ownership_chain = self._get_ownership_chain_to_root(data, entity)
                complete_chain.update(ownership_chain)
            
            # Find roots that connect to our target entities
            connected_roots = []
            for root in all_roots:
                if root in complete_chain:
                    connected_roots.append(root)
            
            # For each connected root, add complete paths to target entities
            for root in connected_roots:
                paths_to_targets = self._get_all_paths_to_target_entities(data, root, target_entities)
                for path in paths_to_targets:
                    complete_chain.update(path)
            
            business_groups[business_type] = complete_chain
        
        # Sort by entity count (descending) for better organization
        sorted_business_types = dict(sorted(business_groups.items(), 
                                          key=lambda x: len(x[1]), reverse=True))
        
        return sorted_business_types
    
    def _smart_split_by_business_type(self, data, entities, base_title):
        """Intelligently split entities by business type with validation"""
        business_analysis = self._analyze_entity_distribution_by_business_type(data, entities)
        
        print(f"    Business type analysis: {len(business_analysis)} types found")
        for bt, bt_entities in business_analysis.items():
            print(f"      '{bt}': {len(bt_entities)} entities")
        
        slides = []
        for business_type, business_entities in business_analysis.items():
            entity_count = len(business_entities)
            
            if entity_count <= 25:
                chart_data = self._build_optimized_chart_data(data, business_entities, f"{base_title} - {business_type}")
                chart_data['slide_title'] = f"{base_title} - {business_type}"
                slides.append(chart_data)
                print(f"      ✓ Created slide for '{business_type}' ({entity_count} entities)")
            else:
                # If still too many entities in one business type, split by jurisdiction
                print(f"      ⚠ '{business_type}' still has {entity_count} entities, splitting by jurisdiction...")
                jurisdiction_slides = self._smart_split_by_jurisdiction(data, business_entities, f"{base_title} - {business_type}")
                
                if isinstance(jurisdiction_slides, dict) and jurisdiction_slides.get('is_multiple_slides'):
                    slides.extend(jurisdiction_slides['slides'])
                    print(f"      ✓ Created {len(jurisdiction_slides['slides'])} jurisdiction slides for '{business_type}'")
                elif jurisdiction_slides:
                    slides.append(jurisdiction_slides)
        
        # Filter out empty slides
        valid_slides = [slide for slide in slides if slide and slide.get('entities')]
        
        return {
            'is_multiple_slides': True,
            'slides': valid_slides,
            'base_title': base_title
        }
    
    def _smart_split_by_jurisdiction(self, data, entities, base_title):
        """Intelligently split entities by jurisdiction with validation"""
        jurisdiction_analysis = self._analyze_entity_distribution_by_jurisdiction(data, entities)
        
        print(f"      Jurisdiction sub-analysis: {len(jurisdiction_analysis)} jurisdictions found")
        
        slides = []
        for jurisdiction, jurisdiction_entities in jurisdiction_analysis.items():
            entity_count = len(jurisdiction_entities)
            
            if entity_count <= 25:
                chart_data = self._build_optimized_chart_data(data, jurisdiction_entities, f"{base_title} - {jurisdiction}")
                chart_data['slide_title'] = f"{base_title} - {jurisdiction}"
                slides.append(chart_data)
                print(f"        ✓ Created slide for '{jurisdiction}' ({entity_count} entities)")
            else:
                # If we still have too many entities even after jurisdiction+business type splitting,
                # we'll have to accept larger slides or split further (implementation decision)
                print(f"        ⚠ '{jurisdiction}' still has {entity_count} entities (>25), creating large slide")
                chart_data = self._build_optimized_chart_data(data, jurisdiction_entities, f"{base_title} - {jurisdiction}")
                chart_data['slide_title'] = f"{base_title} - {jurisdiction} (Large)"
                slides.append(chart_data)
        
        # Filter out empty slides
        valid_slides = [slide for slide in slides if slide and slide.get('entities')]
        
        return {
            'is_multiple_slides': True,
            'slides': valid_slides,
            'base_title': base_title
        }
    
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
        """Create PowerPoint presentation with improved positioning, supporting multiple slides"""
        if not chart_data:
            print("No chart data provided")
            return False
        
        # Check if this is a multiple slides scenario
        if isinstance(chart_data, dict) and chart_data.get('is_multiple_slides'):
            return self._create_multiple_slides_presentation(chart_data, output_file, use_us_tax_shapes)
        
        # Original single slide logic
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
    
    def _create_multiple_slides_presentation(self, chart_data, output_file, use_us_tax_shapes=False):
        """Create PowerPoint presentation with multiple slides for split entities"""
        slides_data = chart_data['slides']
        base_title = chart_data['base_title']
        
        print(f"Creating presentation with {len(slides_data)} slides: {base_title}")
        
        # Create presentation
        prs = Presentation()
        prs.slide_width = self.slide_width
        prs.slide_height = self.slide_height
        
        # Title slide
        title_slide_layout = prs.slide_layouts[0]
        slide = prs.slides.add_slide(title_slide_layout)
        slide.shapes.title.text = base_title
        
        # Add subtitle indicating this is a multi-slide presentation
        if slide.shapes.title.text_frame.text:
            subtitle_placeholder = slide.placeholders[1] if len(slide.placeholders) > 1 else None
            if subtitle_placeholder:
                subtitle_placeholder.text = f"Split into {len(slides_data)} slides due to size (>25 entities)"
        
        # Create individual chart slides
        blank_slide_layout = prs.slide_layouts[6]
        
        for i, slide_data in enumerate(slides_data):
            # Handle missing keys gracefully
            entities = slide_data.get('entities', [])
            relationships = slide_data.get('relationships', [])
            tree_nodes = slide_data.get('tree_nodes', {})
            slide_title = slide_data.get('slide_title', slide_data.get('title', f'Slide {i+1}'))
            
            if not entities:
                print(f"Skipping slide {i+1} - no entities")
                continue
            
            print(f"Creating slide {i+1}/{len(slides_data)}: {slide_title} ({len(entities)} entities)")
            
            # Add chart slide
            chart_slide = prs.slides.add_slide(blank_slide_layout)
            
            # Add slide title
            title_textbox = chart_slide.shapes.add_textbox(
                Inches(0.5), Inches(0.2), Inches(12), Inches(0.6)
            )
            title_frame = title_textbox.text_frame
            title_frame.clear()
            title_p = title_frame.paragraphs[0]
            title_p.alignment = PP_ALIGN.CENTER
            
            title_run = title_p.add_run()
            title_run.text = slide_title
            title_run.font.size = Pt(24)
            title_run.font.bold = True
            title_run.font.color.rgb = RGBColor(0, 0, 0)
            
            # IMPROVED POSITIONING with intelligent fractional level management
            positions, box_width, box_height = self._calculate_improved_positions(entities, tree_nodes)
            
            # Adjust positions to account for title
            adjusted_positions = {}
            for entity_id, pos in positions.items():
                adjusted_positions[entity_id] = {
                    'left': pos['left'],
                    'top': Inches(pos['top'].inches + 0.8),  # Move down to make room for title
                    'center_x': pos['center_x'],
                    'center_y': pos['center_y'] + 0.8,
                    'level': pos['level']
                }
            
            # Add entity shapes
            for entity in entities:
                if entity['id'] in adjusted_positions:
                    shape_type = self.get_entity_shape_type(entity['type'], use_us_tax_shapes)
                    entity['shape_type'] = shape_type
                    self._add_entity_shape(chart_slide, entity, adjusted_positions[entity['id']], box_width, box_height)
            
            # Add clean connecting lines with adjusted positions
            self._add_orthogonal_connecting_lines(chart_slide, entities, relationships, adjusted_positions, box_width, box_height)
        
        # Save presentation
        try:
            prs.save(output_file)
            print(f"Successfully created multi-slide presentation: {output_file}")
            print(f"Total slides: {len(slides_data)} chart slides + 1 title slide = {len(slides_data) + 1} slides")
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
        fill.fore_color.rgb = RGBColor(255, 255, 255)  # White background
        
        line = shape.line
        line.color.rgb = RGBColor(0, 0, 0)  # Black border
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
        run.font.color.rgb = RGBColor(0, 0, 0)  # Black text
        
        # Add jurisdiction
        if entity.get('jurisdiction'):
            run2 = p.add_run()
            run2.text = f"\n({entity['jurisdiction']})"
            run2.font.size = Pt(max(6, int(box_width.inches * 3)))
            run2.font.color.rgb = RGBColor(0, 0, 0)  # Black text
    
    def _add_orthogonal_connecting_lines(self, slide, entities, relationships, positions, box_width, box_height):
        """Add clean orthogonal connecting lines using simple grid-based routing"""
        print("Drawing clean orthogonal connecting lines with simple grid-based routing...")
        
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
        
        # Analyze the grid structure to understand box positions
        self._analyze_grid_structure(positions, box_width, box_height)
        
        # Allocate routing space for all independent connections to prevent overlaps
        self._allocate_non_overlapping_routes(parent_to_children, positions)
        
        # FIXED: Coordinate all distribution lines across different parents
        self._coordinate_global_distribution_routing(parent_to_children, positions, box_width, box_height)
        
        # Draw connections using simple grid-based routing
        for parent_id, child_rels in parent_to_children.items():
            parent_pos = positions[parent_id]
            
            if len(child_rels) == 1:
                # Single child - simple grid-based routing
                child_rel = child_rels[0]
                child_pos = positions[child_rel['child']]
                self._draw_simple_grid_connection(slide, parent_pos, child_pos, box_width, box_height, child_rel['ownership'], parent_id, child_rel['child'])
            else:
                # Multiple children - use coordinated distribution system
                self._draw_coordinated_grid_distribution(slide, parent_pos, child_rels, positions, box_width, box_height, parent_id)
        
        print(f"Drew clean grid-based connections for {len(parent_to_children)} parent-child groups")
    
    def _analyze_grid_structure(self, positions, box_width, box_height):
        """Analyze the fixed grid structure - positions are predictable based on even/odd patterns"""
        # Group positions by level (Y coordinate)
        level_groups = defaultdict(list)
        for entity_id, pos in positions.items():
            level = pos['level']
            level_groups[level].append(pos)
        
        # Calculate fixed grid parameters for each level
        self.grid_info = {}
        sorted_levels = sorted(level_groups.keys())
        
        # Analyze the fixed positioning pattern
        slide_center = 6.665  # Center of 13.33" slide
        standard_box_width = box_width.inches
        standard_gap = 0.3  # Standard gap between boxes
        
        for level in sorted_levels:
            entities_at_level = level_groups[level]
            num_entities = len(entities_at_level)
            
            # Get X positions in order
            x_positions = sorted([pos['center_x'] for pos in entities_at_level])
            
            # Calculate fixed routing lanes based on the standard grid pattern
            # The pattern is: boxes are centered, with standard gaps between them
            
            # Calculate the standard positions for this number of entities
            if num_entities == 1:
                # Single entity at center - routing lanes on sides
                routing_lanes = [
                    slide_center - (standard_box_width/2) - 0.5,  # Left side
                    slide_center + (standard_box_width/2) + 0.5   # Right side
                ]
            elif num_entities % 2 == 0:
                # Even number of entities - symmetric around center
                # Calculate standard inter-box routing lanes
                routing_lanes = []
                
                # Add lanes at standard positions between boxes
                total_width = num_entities * standard_box_width + (num_entities - 1) * standard_gap
                start_x = slide_center - (total_width / 2)
                
                # Lane before first box
                routing_lanes.append(start_x - 0.5)
                
                # Lanes between boxes
                for i in range(num_entities - 1):
                    lane_x = start_x + (i + 1) * standard_box_width + i * standard_gap + (standard_gap / 2)
                    routing_lanes.append(lane_x)
                
                # Lane after last box
                routing_lanes.append(start_x + total_width + 0.5)
            else:
                # Odd number of entities - center entity aligned with slide center
                routing_lanes = []
                
                # Calculate positions with center entity at slide center
                total_width = num_entities * standard_box_width + (num_entities - 1) * standard_gap
                start_x = slide_center - (total_width / 2)
                
                # Lane before first box
                routing_lanes.append(start_x - 0.5)
                
                # Lanes between boxes
                for i in range(num_entities - 1):
                    lane_x = start_x + (i + 1) * standard_box_width + i * standard_gap + (standard_gap / 2)
                    routing_lanes.append(lane_x)
                
                # Lane after last box
                routing_lanes.append(start_x + total_width + 0.5)
            
            self.grid_info[level] = {
                'entity_positions': x_positions,
                'num_entities': num_entities,
                'routing_lanes': routing_lanes
            }
            
            print(f"    Level {level}: {num_entities} entities, routing lanes at: {[f'{x:.2f}' for x in routing_lanes]}")
        
        # Fixed Y routing - consistent gap between all levels
        self.y_routing_spaces = {}
        standard_v_gap = 0.8  # Standard vertical gap from layout
        
        for i in range(len(sorted_levels) - 1):
            current_level = sorted_levels[i]
            next_level = sorted_levels[i + 1]
            
            # Find actual Y positions
            current_entities = level_groups[current_level]
            next_entities = level_groups[next_level]
            
            current_bottom = max(pos['top'].inches + box_height.inches for pos in current_entities)
            next_top = min(pos['top'].inches for pos in next_entities)
            
            # Use exact middle of the fixed gap
            route_y = current_bottom + ((next_top - current_bottom) / 2)
            
            self.y_routing_spaces[(current_level, next_level)] = route_y
            
            print(f"    Y-Routing {current_level}->{next_level}: route_y={route_y:.3f}\"")
        
        print(f"Analyzed fixed grid structure: {len(self.grid_info)} levels")
    
    def _coordinate_global_distribution_routing(self, parent_to_children, positions, box_width, box_height):
        """Coordinate ALL lines globally by calculating actual safe zones between levels"""
        # Step 1: Calculate actual safe zones between each pair of consecutive levels
        safe_zones = self._calculate_actual_safe_zones(positions, box_height)
        self.current_safe_zones = safe_zones  # Store for routing functions
        
        # Step 2: Find ALL lines (both distribution and single) that cross each safe zone
        all_lines_by_safe_zone = defaultdict(list)
        
        for parent_id, child_rels in parent_to_children.items():
            parent_pos = positions[parent_id]
            parent_level = parent_pos['level']
            parent_bottom_y = parent_pos['top'].inches + box_height.inches
            
            if len(child_rels) == 1:
                # Single connection line
                child_rel = child_rels[0]
                child_pos = positions[child_rel['child']]
                child_level = child_pos['level']
                child_top_y = child_pos['top'].inches
                
                # Find which safe zone this line crosses
                safe_zone_key = self._find_safe_zone_for_line(parent_level, child_level, safe_zones)
                if safe_zone_key:
                    all_lines_by_safe_zone[safe_zone_key].append({
                        'type': 'single',
                        'parent_id': parent_id,
                        'child_id': child_rel['child'],
                        'parent_level': parent_level,
                        'child_level': child_level,
                        'parent_bottom_y': parent_bottom_y,
                        'child_top_y': child_top_y
                    })
            else:
                # Distribution system - group children by level
                children_by_level = defaultdict(list)
                for rel in child_rels:
                    child_pos = positions[rel['child']]
                    children_by_level[child_pos['level']].append({
                        'center_x': child_pos['center_x'],
                        'top_y': child_pos['top'].inches,
                        'ownership': rel['ownership']
                    })
                
                # Each distribution to a different level is a separate line
                for child_level, children in children_by_level.items():
                    child_top_y = min(child['top_y'] for child in children)
                    
                    safe_zone_key = self._find_safe_zone_for_line(parent_level, child_level, safe_zones)
                    if safe_zone_key:
                        all_lines_by_safe_zone[safe_zone_key].append({
                            'type': 'distribution',
                            'parent_id': parent_id,
                            'child_level': child_level,
                            'parent_level': parent_level,
                            'parent_bottom_y': parent_bottom_y,
                            'child_top_y': child_top_y
                        })
        
        # Step 3: For each safe zone, split the space evenly among all lines
        self.global_distribution_routes = {}
        self.global_single_routes = {}
        
        for safe_zone_key, lines in all_lines_by_safe_zone.items():
            safe_zone = safe_zones[safe_zone_key]
            safe_zone_top = safe_zone['top']
            safe_zone_bottom = safe_zone['bottom']
            safe_zone_height = safe_zone_bottom - safe_zone_top
            
            num_lines = len(lines)
            if num_lines == 1:
                # Single line in this safe zone - use center
                route_y = safe_zone_top + (safe_zone_height * 0.5)
                line = lines[0]
                
                if line['type'] == 'distribution':
                    if line['parent_id'] not in self.global_distribution_routes:
                        self.global_distribution_routes[line['parent_id']] = {}
                    self.global_distribution_routes[line['parent_id']][line['child_level']] = route_y
                else:  # single
                    self.global_single_routes[(line['parent_id'], line['child_id'])] = route_y
                
                print(f"    Single line in safe zone {safe_zone_key}: {line['parent_id']} -> Y={route_y:.3f}")
            else:
                # Multiple lines - split evenly like 1/3, 1/3, 1/3 for 2 lines
                num_segments = num_lines + 1  # Create segments with buffers
                segment_height = safe_zone_height / num_segments
                
                for i, line in enumerate(lines):
                    # Place line in segment i+1 (skip first segment as buffer)
                    route_y = safe_zone_top + (segment_height * (i + 1))
                    
                    if line['type'] == 'distribution':
                        if line['parent_id'] not in self.global_distribution_routes:
                            self.global_distribution_routes[line['parent_id']] = {}
                        self.global_distribution_routes[line['parent_id']][line['child_level']] = route_y
                    else:  # single
                        self.global_single_routes[(line['parent_id'], line['child_id'])] = route_y
                    
                    print(f"    Line {i+1}/{num_lines} in safe zone {safe_zone_key}: {line['parent_id']} -> Y={route_y:.3f}")
        
        print(f"Coordinated {len(all_lines_by_safe_zone)} safe zones with proper space division")
    
    def _calculate_actual_safe_zones(self, positions, box_height):
        """Calculate the actual safe zones between each pair of consecutive levels with horizontal collision detection"""
        # Group positions by level
        level_groups = defaultdict(list)
        for entity_id, pos in positions.items():
            level_groups[pos['level']].append(pos)
        
        sorted_levels = sorted(level_groups.keys())
        safe_zones = {}
        buffer = 0.05  # Small buffer around boxes
        
        for i in range(len(sorted_levels) - 1):
            current_level = sorted_levels[i]
            next_level = sorted_levels[i + 1]
            
            # Find bottom of current level boxes
            current_level_bottom = max(pos['top'].inches + box_height.inches for pos in level_groups[current_level])
            
            # Find top of next level boxes  
            next_level_top = min(pos['top'].inches for pos in level_groups[next_level])
            
            # Calculate horizontal safe lanes for this vertical safe zone
            horizontal_safe_lanes = self._calculate_horizontal_safe_lanes(current_level, next_level, level_groups, box_height)
            
            # Define safe zone with buffers
            safe_zone_top = current_level_bottom + buffer
            safe_zone_bottom = next_level_top - buffer
            
            if safe_zone_bottom > safe_zone_top:  # Valid safe zone
                safe_zones[(current_level, next_level)] = {
                    'top': safe_zone_top,
                    'bottom': safe_zone_bottom,
                    'height': safe_zone_bottom - safe_zone_top,
                    'horizontal_safe_lanes': horizontal_safe_lanes
                }
                print(f"    Safe zone {current_level}->{next_level}: Y={safe_zone_top:.3f} to {safe_zone_bottom:.3f} (height={safe_zone_bottom - safe_zone_top:.3f})")
                print(f"      Horizontal safe lanes: {[f'{x:.2f}' for x in horizontal_safe_lanes]}")
        
        return safe_zones
    
    def _calculate_horizontal_safe_lanes(self, current_level, next_level, level_groups, box_height):
        """Calculate horizontal safe lanes that don't intersect with any boxes at any intermediate level"""
        slide_center = 6.665  # Center of 13.33" slide
        slide_width = 13.33
        
        # Find all levels between current_level and next_level (inclusive)
        all_levels = sorted(level_groups.keys())
        current_idx = all_levels.index(current_level)
        next_idx = all_levels.index(next_level)
        
        # Get all intermediate levels (including start and end)
        intermediate_levels = all_levels[current_idx:next_idx + 1]
        
        # Collect all "danger zones" (box positions) across all intermediate levels
        danger_zones = []  # List of (left, right) tuples
        box_width = 1.6  # Standard box width
        box_buffer = 0.1  # Small buffer around each box
        
        for level in intermediate_levels:
            entities_at_level = level_groups.get(level, [])
            for pos in entities_at_level:
                box_left = pos['center_x'] - (box_width / 2) - box_buffer
                box_right = pos['center_x'] + (box_width / 2) + box_buffer
                danger_zones.append((box_left, box_right))
        
        # Sort danger zones by left position
        danger_zones.sort()
        
        # Find safe lanes between danger zones
        safe_lanes = []
        
        # Add lane before first danger zone
        if danger_zones:
            first_danger_left = danger_zones[0][0]
            if first_danger_left > 1.0:  # Leave some margin from slide edge
                safe_lanes.append(max(1.0, first_danger_left - 0.3))
        else:
            # No danger zones, use slide center
            safe_lanes.append(slide_center)
            return safe_lanes
        
        # Add lanes between danger zones
        for i in range(len(danger_zones) - 1):
            current_danger_right = danger_zones[i][1]
            next_danger_left = danger_zones[i + 1][0]
            
            gap_size = next_danger_left - current_danger_right
            if gap_size > 0.4:  # Minimum gap to be safe
                lane_x = current_danger_right + (gap_size / 2)
                safe_lanes.append(lane_x)
        
        # Add lane after last danger zone
        if danger_zones:
            last_danger_right = danger_zones[-1][1]
            if last_danger_right < slide_width - 1.0:  # Leave margin from slide edge
                safe_lanes.append(min(slide_width - 1.0, last_danger_right + 0.3))
        
        # Ensure we have at least one safe lane (fallback to slide center)
        if not safe_lanes:
            safe_lanes.append(slide_center)
        
        return sorted(safe_lanes)
    
    def _find_safe_zone_for_line(self, parent_level, child_level, safe_zones):
        """Find which safe zone a line from parent_level to child_level should use"""
        # For lines that span multiple levels, we need to find the appropriate safe zone
        # For now, use the safe zone immediately before the child level
        
        # Find the safe zone that ends at child_level
        for (level_a, level_b), zone_info in safe_zones.items():
            if level_b == child_level and level_a <= parent_level < child_level:
                return (level_a, level_b)
        
        # Fallback: find any safe zone between parent and child
        for (level_a, level_b), zone_info in safe_zones.items():
            if parent_level <= level_a < level_b <= child_level:
                return (level_a, level_b)
        
        return None
    
    def _allocate_non_overlapping_routes(self, parent_to_children, positions):
        """Allocate non-overlapping routing space for independent connections"""
        # Find all independent connections that cross each routing space
        routing_space_usage = defaultdict(list)  # (parent_level, child_level) -> [connections]
        
        for parent_id, child_rels in parent_to_children.items():
            parent_pos = positions[parent_id]
            parent_level = parent_pos['level']
            
            for child_rel in child_rels:
                child_pos = positions[child_rel['child']]
                child_level = child_pos['level']
                
                # Only track single-child connections (multi-child can overlap with themselves)
                if len(child_rels) == 1:
                    routing_space_usage[(parent_level, child_level)].append({
                        'parent_id': parent_id,
                        'child_id': child_rel['child'],
                        'parent_x': parent_pos['center_x'],
                        'child_x': child_pos['center_x']
                    })
        
        # Allocate space within each routing lane for independent connections
        self.allocated_routes = {}
        
        for (parent_level, child_level), connections in routing_space_usage.items():
            if len(connections) <= 1:
                # Single connection - use normal routing
                if connections:
                    conn = connections[0]
                    self.allocated_routes[(conn['parent_id'], conn['child_id'])] = {
                        'routing_lane_index': 0,
                        'total_routes_in_lane': 1
                    }
            else:
                # Multiple independent connections - need to split space
                self._allocate_space_in_routing_lane(connections, parent_level, child_level)
        
        print(f"Allocated routes for {len(self.allocated_routes)} independent connections")
    
    def _allocate_space_in_routing_lane(self, connections, parent_level, child_level):
        """Allocate space within a routing lane for multiple independent connections with proper white space distribution"""
        # Sort connections by their midpoint X position for consistent allocation
        connections.sort(key=lambda c: (c['parent_x'] + c['child_x']) / 2)
        
        # Group connections by their target routing lane
        lane_groups = defaultdict(list)
        
        for conn in connections:
            # Find the best routing lane for this connection
            target_x = (conn['parent_x'] + conn['child_x']) / 2
            
            if child_level in self.grid_info:
                available_lanes = self.grid_info[child_level]['routing_lanes']
                best_lane = min(available_lanes, key=lambda lane: abs(lane - target_x))
                lane_index = available_lanes.index(best_lane)
            else:
                lane_index = 0
            
            lane_groups[lane_index].append(conn)
        
        # Allocate positions within each lane
        for lane_index, lane_connections in lane_groups.items():
            # Sort connections within this lane by X position for consistent ordering
            lane_connections.sort(key=lambda c: (c['parent_x'] + c['child_x']) / 2)
            
            total_in_lane = len(lane_connections)
            
            for sub_index, conn in enumerate(lane_connections):
                self.allocated_routes[(conn['parent_id'], conn['child_id'])] = {
                    'routing_lane_index': lane_index,
                    'sub_position': sub_index,
                    'total_in_lane': total_in_lane
                }
                
                print(f"    Allocated route {conn['parent_id']}->{conn['child_id']}: lane={lane_index}, position={sub_index+1}/{total_in_lane}")
    
    def _get_best_lane_index(self, connection, child_level):
        """Get the best lane index for a connection"""
        if child_level not in self.grid_info:
            return 0
        
        target_x = (connection['parent_x'] + connection['child_x']) / 2
        available_lanes = self.grid_info[child_level]['routing_lanes']
        best_lane = min(available_lanes, key=lambda lane: abs(lane - target_x))
        return available_lanes.index(best_lane)
    
    def _find_best_routing_lane(self, parent_x, child_x, parent_level, child_level):
        """Find the best collision-free routing lane between parent and child levels"""
        # Find the safe zone this routing will use
        safe_zone_key = self._find_safe_zone_for_line(parent_level, child_level, getattr(self, 'current_safe_zones', {}))
        
        if safe_zone_key and hasattr(self, 'current_safe_zones'):
            safe_zone = self.current_safe_zones.get(safe_zone_key)
            if safe_zone and 'horizontal_safe_lanes' in safe_zone:
                horizontal_safe_lanes = safe_zone['horizontal_safe_lanes']
                
                if horizontal_safe_lanes:
                    # Find the lane closest to the midpoint between parent and child
                    target_x = (parent_x + child_x) / 2
                    best_lane = min(horizontal_safe_lanes, key=lambda lane: abs(lane - target_x))
                    
                    print(f"    Safe route X: parent={parent_x:.2f}, child={child_x:.2f}, target={target_x:.2f}, selected_lane={best_lane:.2f}")
                    return best_lane
        
        # Fallback to old logic if safe zones not available
        if child_level not in self.grid_info:
            print(f"    Warning: No grid info for child level {child_level}, using fallback")
            return (parent_x + child_x) / 2  # Fallback
        
        child_routing_lanes = self.grid_info[child_level]['routing_lanes']
        
        if not child_routing_lanes:
            print(f"    Warning: No routing lanes for level {child_level}, using midpoint")
            return (parent_x + child_x) / 2
        
        # Find the lane closest to the midpoint between parent and child
        target_x = (parent_x + child_x) / 2
        best_lane = min(child_routing_lanes, key=lambda lane: abs(lane - target_x))
        
        print(f"    Route X: parent={parent_x:.2f}, child={child_x:.2f}, target={target_x:.2f}, selected_lane={best_lane:.2f}")
        return best_lane
    
    def _draw_simple_grid_connection(self, slide, parent_pos, child_pos, box_width, box_height, ownership, parent_id, child_id):
        """Draw simple connection using grid-based routing with proper white space distribution"""
        parent_center_x = parent_pos['center_x']
        parent_bottom_y = parent_pos['top'].inches + box_height.inches
        child_center_x = child_pos['center_x']
        child_top_y = child_pos['top'].inches
        parent_level = parent_pos['level']
        child_level = child_pos['level']
        
        if abs(parent_center_x - child_center_x) < 0.1:
            # Vertically aligned - direct line
            line = slide.shapes.add_connector(
                2, Inches(parent_center_x), Inches(parent_bottom_y),
                Inches(child_center_x), Inches(child_top_y)
            )
            self._format_connection_line_with_arrow(line)
        else:
            # Use allocated routing space
            route_key = (parent_id, child_id)
            
            # Get base routing Y
            route_y = self.y_routing_spaces.get((parent_level, child_level))
            if route_y is None:
                route_y = parent_bottom_y + ((child_top_y - parent_bottom_y) / 2)
            
            # FIXED: Use globally coordinated routing
            route_key = (parent_id, child_id)
            if route_key in self.global_single_routes:
                # Use the globally coordinated Y position
                route_y = self.global_single_routes[route_key]
                print(f"    Using globally coordinated Y for {parent_id}->{child_id}: {route_y:.3f}")
            elif route_key in self.allocated_routes:
                allocation = self.allocated_routes[route_key]
                if 'total_in_lane' in allocation and allocation['total_in_lane'] > 1:
                    # Calculate available white space for distribution
                    available_white_space = child_top_y - parent_bottom_y
                    sub_routes = allocation['total_in_lane']
                    sub_index = allocation['sub_position']
                    
                    # Split white space evenly among all routes
                    # Create segments: one for each route plus buffer zones
                    total_segments = sub_routes + 1  # +1 for buffer at top and bottom
                    segment_height = available_white_space / total_segments
                    
                    # Position this route in its assigned segment
                    route_y = parent_bottom_y + (segment_height * (sub_index + 1))
                    
                    print(f"    Evenly distributed Y for {parent_id}->{child_id}: route {sub_index+1}/{sub_routes}, final_y={route_y:.3f}")
            
            # Find best routing lane for X position
            routing_x = self._find_best_routing_lane(parent_center_x, child_center_x, parent_level, child_level)
            
            # Draw clean L-shaped path
            # 1. Down from parent
            line1 = slide.shapes.add_connector(
                2, Inches(parent_center_x), Inches(parent_bottom_y),
                Inches(parent_center_x), Inches(route_y)
            )
            self._format_connection_line(line1)
            
            # 2. Horizontal to routing lane (if needed)
            if abs(parent_center_x - routing_x) > 0.05:
                line2 = slide.shapes.add_connector(
                    2, Inches(parent_center_x), Inches(route_y),
                    Inches(routing_x), Inches(route_y)
                )
                self._format_connection_line(line2)
                current_x = routing_x
            else:
                current_x = parent_center_x
            
            # 3. Horizontal to child position (if needed)
            if abs(current_x - child_center_x) > 0.05:
                line3 = slide.shapes.add_connector(
                    2, Inches(current_x), Inches(route_y),
                    Inches(child_center_x), Inches(route_y)
                )
                self._format_connection_line(line3)
            
            # 4. Down to child
            line4 = slide.shapes.add_connector(
                2, Inches(child_center_x), Inches(route_y),
                Inches(child_center_x), Inches(child_top_y)
            )
            self._format_connection_line_with_arrow(line4)
        
        # Add ownership label
        if ownership != 1.0:
            label_y = child_top_y - 0.15
            self._add_simple_ownership_label(slide, child_center_x + 0.2, label_y, ownership)
    
    def _draw_simple_grid_distribution(self, slide, parent_pos, child_rels, positions, box_width, box_height):
        """Draw simple distribution using grid-based routing with proper vertical space allocation"""
        parent_center_x = parent_pos['center_x']
        parent_bottom_y = parent_pos['top'].inches + box_height.inches
        parent_level = parent_pos['level']
        
        # Group children by level
        children_by_level = defaultdict(list)
        for rel in child_rels:
            child_pos = positions[rel['child']]
            children_by_level[child_pos['level']].append({
                'center_x': child_pos['center_x'],
                'top_y': child_pos['top'].inches,
                'ownership': rel['ownership']
            })
        
        # Track how many distribution lines we need for this parent-child level pair
        distribution_count = 0
        for child_level, children in children_by_level.items():
            # Calculate proper Y position with space distribution
            child_top_y = min(child['top_y'] for child in children)
            available_white_space = child_top_y - parent_bottom_y
            
            # Check how many other distributions are crossing this same vertical space
            # For now, use the center of available space for distribution lines
            # but this could be enhanced to track multiple distributions
            route_y = parent_bottom_y + (available_white_space * 0.5)
            
            # If there are multiple distribution systems from different parents 
            # crossing the same space, we'd need to coordinate them
            # For now, use slight offset for each distribution within same parent
            if distribution_count > 0:
                route_y += distribution_count * 0.1  # Small offset for multiple distributions
            
            print(f"    Distribution routing Y for level {parent_level}->{child_level}: {route_y:.3f}")
            
            # Draw main drop from parent
            line1 = slide.shapes.add_connector(
                2, Inches(parent_center_x), Inches(parent_bottom_y),
                Inches(parent_center_x), Inches(route_y)
            )
            self._format_connection_line(line1)
            
            # Find distribution span
            child_x_positions = [child['center_x'] for child in children]
            leftmost_x = min(child_x_positions + [parent_center_x])
            rightmost_x = max(child_x_positions + [parent_center_x])
            
            # Draw horizontal distribution line
            line2 = slide.shapes.add_connector(
                2, Inches(leftmost_x), Inches(route_y),
                Inches(rightmost_x), Inches(route_y)
            )
            self._format_connection_line(line2)
            
            # Draw drops to each child
            for child in children:
                line3 = slide.shapes.add_connector(
                    2, Inches(child['center_x']), Inches(route_y),
                    Inches(child['center_x']), Inches(child['top_y'])
                )
                self._format_connection_line_with_arrow(line3)
                
                # Add ownership label
                if child['ownership'] != 1.0:
                    label_y = child['top_y'] - 0.15
                    self._add_simple_ownership_label(slide, child['center_x'] + 0.2, label_y, child['ownership'])
            
            distribution_count += 1
    
    def _draw_coordinated_grid_distribution(self, slide, parent_pos, child_rels, positions, box_width, box_height, parent_id):
        """Draw distribution using globally coordinated Y positions to prevent overlaps"""
        parent_center_x = parent_pos['center_x']
        parent_bottom_y = parent_pos['top'].inches + box_height.inches
        parent_level = parent_pos['level']
        
        # Group children by level
        children_by_level = defaultdict(list)
        for rel in child_rels:
            child_pos = positions[rel['child']]
            children_by_level[child_pos['level']].append({
                'center_x': child_pos['center_x'],
                'top_y': child_pos['top'].inches,
                'ownership': rel['ownership']
            })
        
        for child_level, children in children_by_level.items():
            # Use globally coordinated Y position
            if parent_id in self.global_distribution_routes and child_level in self.global_distribution_routes[parent_id]:
                route_y = self.global_distribution_routes[parent_id][child_level]
                print(f"    Using coordinated route Y for {parent_id}->{child_level}: {route_y:.3f}")
            else:
                # Fallback to center positioning
                child_top_y = min(child['top_y'] for child in children)
                available_white_space = child_top_y - parent_bottom_y
                route_y = parent_bottom_y + (available_white_space * 0.5)
                print(f"    Using fallback route Y for {parent_id}->{child_level}: {route_y:.3f}")
            
            # Draw main drop from parent
            line1 = slide.shapes.add_connector(
                2, Inches(parent_center_x), Inches(parent_bottom_y),
                Inches(parent_center_x), Inches(route_y)
            )
            self._format_connection_line(line1)
            
            # Find distribution span
            child_x_positions = [child['center_x'] for child in children]
            leftmost_x = min(child_x_positions + [parent_center_x])
            rightmost_x = max(child_x_positions + [parent_center_x])
            
            # Draw horizontal distribution line
            line2 = slide.shapes.add_connector(
                2, Inches(leftmost_x), Inches(route_y),
                Inches(rightmost_x), Inches(route_y)
            )
            self._format_connection_line(line2)
            
            # Draw drops to each child
            for child in children:
                line3 = slide.shapes.add_connector(
                    2, Inches(child['center_x']), Inches(route_y),
                    Inches(child['center_x']), Inches(child['top_y'])
                )
                self._format_connection_line_with_arrow(line3)
                
                # Add ownership label
                if child['ownership'] != 1.0:
                    label_y = child['top_y'] - 0.15
                    self._add_simple_ownership_label(slide, child['center_x'] + 0.2, label_y, child['ownership'])
    
    def _calculate_routing_spaces(self, positions, box_height):
        """Calculate available routing spaces between levels to prevent line overlaps"""
        # Group positions by level (Y coordinate)
        level_groups = defaultdict(list)
        for entity_id, pos in positions.items():
            level = pos['level']
            level_groups[level].append(pos)
        
        # Calculate routing spaces between consecutive levels
        self.routing_spaces = {}
        sorted_levels = sorted(level_groups.keys())
        
        for i in range(len(sorted_levels) - 1):
            current_level = sorted_levels[i]
            next_level = sorted_levels[i + 1]
            
            # Find the Y positions
            current_bottom = max(pos['top'].inches + box_height.inches for pos in level_groups[current_level])
            next_top = min(pos['top'].inches for pos in level_groups[next_level])
            
            # Calculate available space for routing
            available_space = next_top - current_bottom
            
            # Store routing space info
            self.routing_spaces[(current_level, next_level)] = {
                'start_y': current_bottom,
                'end_y': next_top,
                'available_space': available_space,
                'used_routes': []  # Track used routing lanes
            }
        
        print(f"Calculated routing spaces for {len(self.routing_spaces)} level transitions")
    
    def _build_obstacle_map(self, positions, box_width, box_height):
        """Build a map of all obstacles (entity boxes) for pathfinding"""
        self.obstacles = []
        
        for entity_id, pos in positions.items():
            # Define obstacle rectangle with small padding
            padding = 0.05  # Small padding around each box
            obstacle = {
                'left': pos['left'].inches - padding,
                'right': pos['left'].inches + box_width.inches + padding,
                'top': pos['top'].inches - padding,
                'bottom': pos['top'].inches + box_height.inches + padding,
                'entity_id': entity_id
            }
            self.obstacles.append(obstacle)
        
        print(f"Built obstacle map with {len(self.obstacles)} obstacles")
    
    def _point_in_obstacle(self, x, y, exclude_entities=None):
        """Check if a point is inside any obstacle"""
        if exclude_entities is None:
            exclude_entities = set()
        
        for obstacle in self.obstacles:
            if obstacle['entity_id'] in exclude_entities:
                continue
                
            if (obstacle['left'] <= x <= obstacle['right'] and 
                obstacle['top'] <= y <= obstacle['bottom']):
                return True
        return False
    
    def _line_intersects_obstacles(self, x1, y1, x2, y2, exclude_entities=None):
        """Check if a line segment intersects any obstacles"""
        if exclude_entities is None:
            exclude_entities = set()
        
        # Sample points along the line to check for intersections
        num_samples = max(10, int(abs(x2 - x1) + abs(y2 - y1)) * 10)
        
        for i in range(num_samples + 1):
            t = i / num_samples if num_samples > 0 else 0
            x = x1 + t * (x2 - x1)
            y = y1 + t * (y2 - y1)
            
            if self._point_in_obstacle(x, y, exclude_entities):
                return True
        return False
    
    def _find_safe_routing_path(self, parent_x, parent_y, child_x, child_y, parent_id, child_id):
        """Find a safe routing path that avoids all obstacles"""
        exclude_entities = {parent_id, child_id}
        
        # Try direct path first
        if not self._line_intersects_obstacles(parent_x, parent_y, child_x, child_y, exclude_entities):
            return [(parent_x, parent_y), (child_x, child_y)]
        
        # Find safe routing levels between parent and child
        safe_routes = []
        
        # Get all Y positions of obstacles between parent and child
        obstacle_y_positions = []
        for obstacle in self.obstacles:
            if obstacle['entity_id'] in exclude_entities:
                continue
            if parent_y < obstacle['top'] < child_y or parent_y < obstacle['bottom'] < child_y:
                obstacle_y_positions.extend([obstacle['top'], obstacle['bottom']])
        
        # Try routing at different Y levels
        potential_routes = []
        
        # Add some standard routing levels
        vertical_gap = child_y - parent_y
        for ratio in [0.2, 0.3, 0.4, 0.5, 0.6, 0.7, 0.8]:
            route_y = parent_y + (vertical_gap * ratio)
            potential_routes.append(route_y)
        
        # Add levels just above and below obstacles
        for obs_y in obstacle_y_positions:
            potential_routes.extend([obs_y - 0.1, obs_y + 0.1])
        
        # Test each potential route
        for route_y in sorted(set(potential_routes)):
            if route_y <= parent_y or route_y >= child_y:
                continue
            
            # Test L-shaped path: parent -> down -> across -> down -> child
            path_segments = [
                (parent_x, parent_y, parent_x, route_y),        # Down from parent
                (parent_x, route_y, child_x, route_y),          # Across
                (child_x, route_y, child_x, child_y)            # Down to child
            ]
            
            # Check if this path is safe
            path_safe = True
            for x1, y1, x2, y2 in path_segments:
                if self._line_intersects_obstacles(x1, y1, x2, y2, exclude_entities):
                    path_safe = False
                    break
            
            if path_safe:
                return [(parent_x, parent_y), (parent_x, route_y), (child_x, route_y), (child_x, child_y)]
        
        # If no safe L-path found, try stepped approach with multiple waypoints
        return self._find_stepped_path(parent_x, parent_y, child_x, child_y, exclude_entities)
    
    def _find_stepped_path(self, parent_x, parent_y, child_x, child_y, exclude_entities):
        """Find a stepped path that navigates around obstacles"""
        # This is a simplified pathfinding - could be enhanced with A* if needed
        
        # Try going around obstacles by finding clear horizontal corridors
        horizontal_corridors = []
        
        # Find horizontal spaces between obstacles
        y_start = parent_y
        y_end = child_y
        step = 0.1
        
        y = y_start + step
        while y < y_end - step:
            # Check if this horizontal level is clear for the X range we need
            x_min = min(parent_x, child_x)
            x_max = max(parent_x, child_x)
            
            corridor_clear = True
            # Sample points across the horizontal corridor
            for x in [x_min + i * 0.1 for i in range(int((x_max - x_min) / 0.1) + 1)]:
                if self._point_in_obstacle(x, y, exclude_entities):
                    corridor_clear = False
                    break
            
            if corridor_clear:
                horizontal_corridors.append(y)
            
            y += step
        
        # Use the middle corridor if available
        if horizontal_corridors:
            best_route_y = horizontal_corridors[len(horizontal_corridors) // 2]
            return [(parent_x, parent_y), (parent_x, best_route_y), (child_x, best_route_y), (child_x, child_y)]
        
        # Fallback: use original routing with offset to try to avoid obstacles
        vertical_gap = child_y - parent_y
        route_y = parent_y + (vertical_gap * 0.5)  # Middle route
        return [(parent_x, parent_y), (parent_x, route_y), (child_x, route_y), (child_x, child_y)]
    
    def _allocate_routing_lanes(self, parent_to_children, positions):
        """Allocate non-overlapping routing lanes for all connections"""
        # Analyze all connections that cross each level transition
        level_transitions = defaultdict(list)
        
        for parent_id, child_rels in parent_to_children.items():
            parent_pos = positions[parent_id]
            parent_level = parent_pos['level']
            
            for child_rel in child_rels:
                child_pos = positions[child_rel['child']]
                child_level = child_pos['level']
                
                # Record this connection for the level transition
                level_transitions[(parent_level, child_level)].append({
                    'parent_id': parent_id,
                    'child_id': child_rel['child'],
                    'parent_x': parent_pos['center_x'],
                    'child_x': child_pos['center_x']
                })
        
        # Allocate routing lanes for each level transition
        self.routing_lane_assignments = {}
        
        for (parent_level, child_level), connections in level_transitions.items():
            num_connections = len(connections)
            
            # Sort connections by parent X position for consistent lane assignment
            connections.sort(key=lambda x: x['parent_x'])
            
            # Assign lane indices
            for i, connection in enumerate(connections):
                route_key = (connection['parent_id'], connection['child_id'])
                self.routing_lane_assignments[route_key] = {
                    'lane_index': i,
                    'total_lanes': num_connections,
                    'parent_level': parent_level,
                    'child_level': child_level
                }
        
        print(f"Allocated routing lanes for {len(self.routing_lane_assignments)} connections")
    
    def _get_routing_y(self, parent_level, child_level, route_index, total_routes):
        """Get Y coordinate for routing line to avoid overlaps using intelligent space distribution"""
        if (parent_level, child_level) not in self.routing_spaces:
            # Fallback for missing routing space
            return None
        
        space_info = self.routing_spaces[(parent_level, child_level)]
        available_space = space_info['available_space']
        start_y = space_info['start_y']
        
        # Minimum gap between lines
        min_gap = 0.08
        
        # Implement the space distribution logic as requested
        if total_routes == 1:
            # Single line: place in center
            route_y = start_y + (available_space / 2)
        elif total_routes == 2:
            # Two lines: split space in thirds
            segment_size = available_space / 3
            if route_index == 0:
                route_y = start_y + segment_size  # First third
            else:
                route_y = start_y + (2 * segment_size)  # Second third
        else:
            # Multiple lines: divide space into (n+1) segments
            segments = total_routes + 1
            segment_size = available_space / segments
            
            # Place route in the center of its allocated segment
            route_y = start_y + (segment_size * (route_index + 1))
        
        # Ensure the route doesn't conflict with existing routes
        adjustment = 0
        while any(abs(route_y + adjustment - used_y) < min_gap for used_y in space_info['used_routes']):
            adjustment += min_gap
        
        final_route_y = route_y + adjustment
        
        # Ensure we don't go outside the available space
        if final_route_y > start_y + available_space - min_gap:
            final_route_y = start_y + available_space - min_gap
        elif final_route_y < start_y + min_gap:
            final_route_y = start_y + min_gap
        
        # Record this route as used
        space_info['used_routes'].append(final_route_y)
        
        print(f"Route {route_index+1}/{total_routes} at level {parent_level}->{child_level}: Y={final_route_y:.3f}")
        return final_route_y
    
    def _draw_intelligent_connection(self, slide, parent_pos, child_pos, box_width, box_height, ownership, parent_id, child_id):
        """Draw intelligent connection that avoids obstacles and overlaps"""
        parent_center_x = parent_pos['center_x']
        parent_bottom_y = parent_pos['top'].inches + box_height.inches
        child_center_x = child_pos['center_x']
        child_top_y = child_pos['top'].inches
        
        # Find safe path using intelligent pathfinding
        path_points = self._find_safe_routing_path(parent_center_x, parent_bottom_y, child_center_x, child_top_y, parent_id, child_id)
        
        # Draw the path segments
        for i in range(len(path_points) - 1):
            x1, y1 = path_points[i]
            x2, y2 = path_points[i + 1]
            
            # Create connector
            line = slide.shapes.add_connector(
                2, Inches(x1), Inches(y1),
                Inches(x2), Inches(y2)
            )
            
            # Add arrow to the last segment (connecting to child)
            if i == len(path_points) - 2:
                self._format_connection_line_with_arrow(line)
                print(f"Added arrow to final segment: {parent_id} -> {child_id}")
            else:
                self._format_connection_line(line)
        
        # Add ownership label near the child
        if ownership != 1.0:
            label_y = child_top_y - 0.15
            self._add_simple_ownership_label(slide, child_center_x + 0.2, label_y, ownership)
    
    def _draw_intelligent_multi_child_distribution(self, slide, parent_pos, child_rels, positions, box_width, box_height, parent_id):
        """Draw distribution system with intelligent routing to prevent overlaps and obstacles"""
        parent_center_x = parent_pos['center_x']
        parent_bottom_y = parent_pos['top'].inches + box_height.inches
        parent_level = parent_pos['level']
        
        # Get child information
        child_info = []
        child_ids = []
        for rel in child_rels:
            child_pos = positions[rel['child']]
            child_info.append({
                'id': rel['child'],
                'center_x': child_pos['center_x'],
                'top_y': child_pos['top'].inches,
                'level': child_pos['level'],
                'ownership': rel['ownership']
            })
            child_ids.append(rel['child'])
        
        # Group children by level to handle multi-level distributions
        children_by_level = defaultdict(list)
        for child in child_info:
            children_by_level[child['level']].append(child)
        
        # For multi-child distributions, we need to be more careful about obstacle avoidance
        exclude_entities = {parent_id} | set(child_ids)
        
        # Draw distribution for each level separately
        distribution_points = {}  # Track where we've drawn distribution lines
        
        for child_level, children_at_level in children_by_level.items():
            # Find a safe routing level for this distribution
            child_top_y = min(child['top_y'] for child in children_at_level)
            
            # Find safe horizontal corridor between parent and children
            potential_route_ys = []
            vertical_gap = child_top_y - parent_bottom_y
            
            # Try multiple routing levels
            for ratio in [0.2, 0.3, 0.4, 0.5, 0.6, 0.7]:
                test_route_y = parent_bottom_y + (vertical_gap * ratio)
                
                # Check if this level is clear for horizontal distribution
                child_x_positions = [child['center_x'] for child in children_at_level]
                leftmost_x = min(child_x_positions + [parent_center_x])
                rightmost_x = max(child_x_positions + [parent_center_x])
                
                # Test horizontal line at this level
                if not self._line_intersects_obstacles(leftmost_x, test_route_y, rightmost_x, test_route_y, exclude_entities):
                    # Also check vertical drops to children
                    all_drops_safe = True
                    for child in children_at_level:
                        if self._line_intersects_obstacles(child['center_x'], test_route_y, child['center_x'], child['top_y'], exclude_entities):
                            all_drops_safe = False
                            break
                    
                    if all_drops_safe:
                        potential_route_ys.append(test_route_y)
            
            # Use the best available route
            if potential_route_ys:
                route_y = potential_route_ys[len(potential_route_ys) // 2]  # Use middle option
            else:
                # Fallback to original method
                route_y = parent_bottom_y + (vertical_gap * 0.4)
            
            # Check if we already drew a vertical drop from parent to this level
            if parent_id not in distribution_points:
                # Draw main drop from parent
                if not self._line_intersects_obstacles(parent_center_x, parent_bottom_y, parent_center_x, route_y, exclude_entities):
                    line1 = slide.shapes.add_connector(
                        2, Inches(parent_center_x), Inches(parent_bottom_y),
                        Inches(parent_center_x), Inches(route_y)
                    )
                    self._format_connection_line(line1)
                    distribution_points[parent_id] = route_y
                else:
                    # Find alternative path for parent drop
                    alt_path = self._find_safe_routing_path(parent_center_x, parent_bottom_y, parent_center_x, route_y, parent_id, '')
                    for i in range(len(alt_path) - 1):
                        x1, y1 = alt_path[i]
                        x2, y2 = alt_path[i + 1]
                        line = slide.shapes.add_connector(2, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
                        self._format_connection_line(line)
                    distribution_points[parent_id] = route_y
            
            # Calculate horizontal distribution span
            child_x_positions = [child['center_x'] for child in children_at_level]
            leftmost_x = min(child_x_positions + [parent_center_x])
            rightmost_x = max(child_x_positions + [parent_center_x])
            
            # Draw horizontal distribution line (avoiding obstacles)
            if not self._line_intersects_obstacles(leftmost_x, route_y, rightmost_x, route_y, exclude_entities):
                line2 = slide.shapes.add_connector(
                    2, Inches(leftmost_x), Inches(route_y),
                    Inches(rightmost_x), Inches(route_y)
                )
                self._format_connection_line(line2)
            else:
                # Draw distribution line in segments to avoid obstacles
                segment_start = leftmost_x
                step = 0.1
                current_x = leftmost_x
                
                while current_x < rightmost_x:
                    next_x = min(current_x + step, rightmost_x)
                    
                    if not self._line_intersects_obstacles(current_x, route_y, next_x, route_y, exclude_entities):
                        line_seg = slide.shapes.add_connector(
                            2, Inches(current_x), Inches(route_y),
                            Inches(next_x), Inches(route_y)
                        )
                        self._format_connection_line(line_seg)
                    
                    current_x = next_x
            
            # Draw drops to each child using intelligent pathfinding
            for child in children_at_level:
                # Use intelligent pathfinding for drop to child
                drop_path = self._find_safe_routing_path(child['center_x'], route_y, child['center_x'], child['top_y'], parent_id, child['id'])
                
                for i in range(len(drop_path) - 1):
                    x1, y1 = drop_path[i]
                    x2, y2 = drop_path[i + 1]
                    
                    line = slide.shapes.add_connector(2, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
                    
                    # Add arrow to the last segment
                    if i == len(drop_path) - 2:
                        self._format_connection_line_with_arrow(line)
                    else:
                        self._format_connection_line(line)
                
                # Add ownership label
                if child['ownership'] != 1.0:
                    label_y = child['top_y'] - 0.15
                    self._add_simple_ownership_label(slide, child['center_x'] + 0.2, label_y, child['ownership'])
    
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
                2, Inches(parent_center_x), Inches(parent_bottom_y),  # Use connector type 2 for better arrow support
                Inches(child_center_x), Inches(child_top_y)
            )
            self._format_connection_line_with_arrow(line)
            print(f"Added arrow to direct connection: {parent_center_x:.2f} -> {child_center_x:.2f}")
            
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
                2, Inches(parent_center_x), Inches(parent_bottom_y),  # Use connector type 2
                Inches(parent_center_x), Inches(route_y)
            )
            self._format_connection_line(line1)
            
            # Second segment: horizontal across
            line2 = slide.shapes.add_connector(
                2, Inches(parent_center_x), Inches(route_y),  # Use connector type 2
                Inches(child_center_x), Inches(route_y)
            )
            self._format_connection_line(line2)
            
            # Third segment: vertical down to child (with arrow)
            line3 = slide.shapes.add_connector(
                2, Inches(child_center_x), Inches(route_y),  # Use connector type 2 for better arrow support
                Inches(child_center_x), Inches(child_top_y)
            )
            self._format_connection_line_with_arrow(line3)
            print(f"Added arrow to L-connection segment: {child_center_x:.2f} -> {child_top_y:.2f}")
            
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
            2, Inches(parent_center_x), Inches(parent_bottom_y),  # Use connector type 2
            Inches(parent_center_x), Inches(distribution_y)
        )
        self._format_connection_line(line1)
        
        # Draw horizontal distribution line
        line2 = slide.shapes.add_connector(
            2, Inches(leftmost_x), Inches(distribution_y),  # Use connector type 2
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
                2, Inches(child_center_x), Inches(distribution_y),  # Use connector type 2 for better arrow support
                Inches(child_center_x), Inches(child_top_y)
            )
            self._format_connection_line_with_arrow(line3)
            print(f"Added arrow to distribution connection: {child_center_x:.2f} -> {child_top_y:.2f}")
            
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
        
        # Add arrow head pointing to the end (child) using numeric values
        try:
            # Try different arrow head configurations
            line.line.end_arrow_type = 2  # Triangle arrow
            line.line.end_arrow_length = 3  # Long arrow
            line.line.end_arrow_width = 3   # Wide arrow
            print("Successfully added arrow head using configuration 1")
        except Exception as e:
            try:
                # Alternative configuration
                line.line.end_arrow_type = 1
                line.line.end_arrow_length = 2
                line.line.end_arrow_width = 2
                print("Successfully added arrow head using configuration 2")
            except Exception as e2:
                try:
                    # Third configuration
                    line.line.end_arrow_type = 3
                    line.line.end_arrow_length = 1
                    line.line.end_arrow_width = 1
                    print("Successfully added arrow head using configuration 3")
                except Exception as e3:
                    print(f"Warning: Could not add arrow head to connection line. Errors: {e}, {e2}, {e3}")
    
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
            
            # Handle multi-slide vs single slide presentations
            if isinstance(chart_data, dict) and chart_data.get('is_multiple_slides'):
                total_entities = sum(len(slide.get('entities', [])) for slide in chart_data['slides'])
                total_relationships = sum(len(slide.get('relationships', [])) for slide in chart_data['slides'])
                print(f"Total entities across {len(chart_data['slides'])} slides: {total_entities}")
                print(f"Total relationships: {total_relationships}")
            else:
                print(f"Entities: {len(chart_data.get('entities', []))}")
                print(f"Relationships: {len(chart_data.get('relationships', []))}")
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

# Alias for backward compatibility
FlexibleOrgChartGenerator = ImprovedOrgChartGenerator

if __name__ == "__main__":
    main()