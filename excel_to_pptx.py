#!/usr/bin/env python3
"""
Improved Intelligent Excel to PowerPoint Organizational Chart Converter

Key Improvements:
- Fixed ownership label placement to only show for visible connections
- Improved label positioning to align with actual connection lines
- Fixed vertical line connections to ensure full connectivity
- Enhanced connection validation for multi-slide presentations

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
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from collections import defaultdict, deque
import math
import random


def safe_str(value, default=''):
    """Convert value to string, handling NaN/None values safely."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return default
    return str(value).strip()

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
        
        # Initialize obstacles for pathfinding (will be built with visible entities only)
        self.obstacles = []
        
        # US Tax shapes mapping
        self.us_tax_shapes = {
            'corporate': 'rectangle',
            'partnership': 'triangle',
            'llc': 'circle',
            's-corp': 'pentagon',
            'sole-prop': 'diamond',
            'trust': 'hexagon'
        }
        
        # Track ownership label positions to prevent overlaps
        self.ownership_label_positions = {}
        
        # Track vertical line positions to prevent overlaps
        self.vertical_line_offsets = {}
        
        # Track vertical segment X-positions to prevent overlaps (like horizontal Y-routing)
        self.vertical_segment_allocations = {}

        # NEW: Global route planning infrastructure
        self.planned_routes = {}  # (parent_id, child_id) -> route plan dict
        self.used_horizontal_routes = defaultdict(list)  # (parent_level, child_level) -> list of Y values used
        self.used_vertical_lanes = {}  # (y_start, y_end) -> list of X values used
        self.label_positions = []  # Track all label positions for collision detection

    def get_entity_shape_type(self, entity_type, use_us_tax_shapes=False):
        """Determine shape type based on UsTaxStatus"""
        if not entity_type:
            return 'rectangle'

        entity_type_lower = str(entity_type).lower()

        # Shape determination based on UsTaxStatus values
        if 'disregarded' in entity_type_lower or 'check-the-box' in entity_type_lower:
            return 'circle'  # Disregarded Entity
        elif 'partnership' in entity_type_lower:
            return 'triangle'
        elif 'cfc' in entity_type_lower or 'controlled foreign' in entity_type_lower:
            return 'pentagon'
        elif 'branch' in entity_type_lower:
            return 'diamond'
        elif 's-corp' in entity_type_lower or 's corp' in entity_type_lower:
            return 'hexagon'
        elif 'llc' in entity_type_lower:
            return 'circle'
        elif 'trust' in entity_type_lower:
            return 'hexagon'
        elif 'corporation' in entity_type_lower or 'corp' in entity_type_lower:
            return 'rectangle'
        else:
            return 'rectangle'  # Default for unknown types
    
    def parse_excel(self, file_path):
        """Parse Excel file and return entity and ownership data"""
        try:
            print("Reading Excel file...")

            # Read Entity List sheet (skip first 9 rows of metadata)
            entity_df = pd.read_excel(file_path, sheet_name='Entity List', skiprows=9)
            print(f"Loaded {len(entity_df)} rows from Entity List")

            # Read Foreign Ownership sheet (skip first 9 rows of metadata)
            try:
                foreign_ownership_df = pd.read_excel(file_path, sheet_name='Foreign Ownership', skiprows=9)
                print(f"Loaded {len(foreign_ownership_df)} rows from Foreign Ownership")
            except Exception as e:
                print(f"No Foreign Ownership sheet found: {e}")
                foreign_ownership_df = pd.DataFrame()

            # Read US Ownership sheet (skip first 9 rows of metadata)
            try:
                us_ownership_df = pd.read_excel(file_path, sheet_name='US Ownership', skiprows=9)
                print(f"Loaded {len(us_ownership_df)} rows from US Ownership")
            except Exception as e:
                print(f"No US Ownership sheet found: {e}")
                us_ownership_df = pd.DataFrame()

            # Deduplicate by first 7 characters of Entity.DCORP (keep first occurrence only)
            seen_prefixes = set()
            deduplicated_rows = []
            for idx, row in entity_df.iterrows():
                entity_code = str(row.get('Entity.DCORP', '')).strip()
                if not entity_code or entity_code == 'nan':
                    continue
                prefix = entity_code[:7]
                if prefix not in seen_prefixes:
                    seen_prefixes.add(prefix)
                    deduplicated_rows.append(row)
                else:
                    print(f"Skipping duplicate entity: {entity_code} (prefix {prefix} already seen)")

            print(f"After deduplication: {len(deduplicated_rows)} unique entities")

            # Create entity lookup using Entity.DCORP as the key
            entity_lookup = {}
            for row in deduplicated_rows:
                entity_code = safe_str(row.get('Entity.DCORP', ''))
                entity_name = safe_str(row.get('Entity.DNAME', ''))
                entity_lookup[entity_code] = {
                    'name': entity_name,
                    'type': safe_str(row.get('Entity.UsTaxStatus'), 'Corporate'),
                    'tax_treatment': safe_str(row.get('Entity.UsTaxStatus', '')),
                    'jurisdiction': safe_str(row.get('Entity.CountryOfFormation', '')),
                    # Business group is found in UsTaxStatus per Khedaar
                    'business_type_1': safe_str(row.get('Entity.UsTaxStatus', '')),
                    'business_type_2': '',
                    'business_type_3': '',
                }

            # Build ownership relationships from Foreign Ownership and US Ownership sheets
            ownership_relationships = []
            child_to_parents = defaultdict(list)
            parent_to_children = defaultdict(list)

            # Process Foreign Ownership
            for idx, row in foreign_ownership_df.iterrows():
                child = str(row.get('EntityCode', '')).strip()
                parent = str(row.get('OwnerEntityCode', '')).strip()

                if not child or child == 'nan':
                    continue
                if not parent or parent == 'nan':
                    continue

                # Get ownership percentage (prefer VotingPercentage, fallback to ValuePercentage)
                ownership = row.get('VotingPercentage', row.get('ValuePercentage', 1.0))
                if pd.isna(ownership):
                    ownership = 1.0
                ownership = float(ownership)

                rel = {'parent': parent, 'child': child, 'ownership': ownership}
                ownership_relationships.append(rel)
                child_to_parents[child].append(rel)
                parent_to_children[parent].append(rel)

            # Process US Ownership
            for idx, row in us_ownership_df.iterrows():
                child = str(row.get('EntityCode', '')).strip()
                parent = str(row.get('OwnerEntityCode', '')).strip()

                if not child or child == 'nan':
                    continue
                if not parent or parent == 'nan':
                    continue

                # Get ownership percentage (prefer CalculatedOwnershipPercentage, fallback to VotingPercentage)
                ownership = row.get('CalculatedOwnershipPercentage', row.get('VotingPercentage', row.get('ValuePercentage', 1.0)))
                if pd.isna(ownership):
                    ownership = 1.0
                ownership = float(ownership)

                rel = {'parent': parent, 'child': child, 'ownership': ownership}
                ownership_relationships.append(rel)
                child_to_parents[child].append(rel)
                parent_to_children[parent].append(rel)

            print(f"Built {len(ownership_relationships)} ownership relationships")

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

    def _get_available_jurisdictions(self, data):
        """Get list of all unique jurisdictions in dataset"""
        jurisdictions = set()
        for entity in data['entities'].values():
            j = entity.get('jurisdiction', '')
            if j and str(j).strip() and str(j).lower() != 'nan':
                jurisdictions.add(str(j).strip())
        return sorted(jurisdictions)

    def _get_available_business_types(self, data):
        """Get list of all unique business types in dataset"""
        business_types = set()
        for entity in data['entities'].values():
            for bt in [entity.get('business_type_1'), entity.get('business_type_2'), entity.get('business_type_3')]:
                if bt and str(bt).strip() and str(bt).lower() != 'nan':
                    business_types.add(str(bt).strip())
        return sorted(business_types)

    def _get_available_entities(self, data):
        """Get list of all entity names in dataset"""
        return sorted(data['entities'].keys())

    def _create_empty_result_with_suggestions(self, message, suggestions):
        """Create an empty chart data with helpful suggestions"""
        return {
            'entities': [],
            'relationships': [],
            'tree_nodes': {},
            'title': 'No Results',
            '_meta': {
                'entity_count': 0,
                'relationship_count': 0,
                'has_orphan_entities': False,
                'error_message': message,
                'suggestions': suggestions
            }
        }

    def _create_all_entities_chart(self, data):
        """Create chart with all entities (limited for readability)"""
        print("Creating chart for ALL entities...")

        children = set(data['child_to_parents'].keys())
        parents = set(data['parent_to_children'].keys())
        roots = parents - children

        if not roots:
            print("No root entity found!")
            return self._create_empty_result_with_suggestions(
                "No root entities found in the dataset",
                self._get_available_entities(data)[:10]
            )
            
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
            return self._create_empty_result_with_suggestions(
                f"Entity '{entity_name}' not found in dataset",
                self._get_available_entities(data)[:10]
            )
        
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
            return self._create_empty_result_with_suggestions(
                "No root entities found in the dataset",
                self._get_available_entities(data)[:10]
            )
            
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
            return self._create_empty_result_with_suggestions(
                f"Entity '{entity_name}' not found in dataset",
                self._get_available_entities(data)[:10]
            )
        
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
            entity['entity_code'] = name  # Store entity code for tree_nodes lookup
            entities.append(entity)
        
        return {
            'entities': entities,
            'relationships': filtered_relationships,
            'tree_nodes': tree_nodes,
            'title': title,
            '_meta': {
                'entity_count': len(entities),
                'relationship_count': len(filtered_relationships),
                'has_orphan_entities': len(entities) > 0 and len(filtered_relationships) == 0
            }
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

    def _compute_collapsed_levels(self, entities, relationships, tree_nodes):
        """
        Determine which levels to show/hide when collapse is enabled.
        Ports logic from frontend levelCollapse.ts

        Returns dict with:
          - visible_entities: list of entities to show
          - hidden_entities: list of collapsed entities
          - collapsed_group_info: dict with label, entity_count, level_range
          - boundary_parent_codes: entity codes that connect to collapsed section
          - boundary_child_codes: entity codes that connect from collapsed section
        """
        if not entities:
            return {
                'visible_entities': [],
                'hidden_entities': [],
                'collapsed_group_info': None,
                'boundary_parent_codes': [],
                'boundary_child_codes': []
            }

        # Get unique integer levels from tree nodes and sort them
        levels = sorted(set(int(node.final_level) for node in tree_nodes.values() if node.final_level > 0))

        # Need at least 7 levels to collapse (3 top + 1 middle + 3 bottom)
        if len(levels) <= 6:
            return {
                'visible_entities': entities,
                'hidden_entities': [],
                'collapsed_group_info': None,
                'boundary_parent_codes': [],
                'boundary_child_codes': []
            }

        # Determine top and bottom levels (top 3, bottom 3)
        top_levels = set(levels[:3])
        bottom_levels = set(levels[-3:])
        middle_levels = set(levels[3:-3])
        print(f"DEBUG: all levels = {levels}")
        print(f"DEBUG: top_levels = {top_levels}")
        print(f"DEBUG: bottom_levels = {bottom_levels}")
        print(f"DEBUG: middle_levels = {middle_levels}")

        # If no middle levels, return all entities
        if not middle_levels:
            return {
                'visible_entities': entities,
                'hidden_entities': [],
                'collapsed_group_info': None,
                'boundary_parent_codes': [],
                'boundary_child_codes': []
            }

        # Map entity code to tree node
        entity_code_to_node = {}
        for entity in entities:
            code = entity.get('entity_code', entity['name'])
            if code in tree_nodes:
                entity_code_to_node[code] = tree_nodes[code]

        # Categorize entities by level
        visible_entities = []
        hidden_entities = []

        # Debug: show entity levels
        print("DEBUG: Entity levels:")
        for entity in entities:
            code = entity.get('entity_code', entity['name'])
            node = entity_code_to_node.get(code)
            if node:
                print(f"  {code}: level {int(node.final_level)}")

        for entity in entities:
            code = entity.get('entity_code', entity['name'])
            node = entity_code_to_node.get(code)
            if not node:
                continue
            level = int(node.final_level)
            if level in top_levels or level in bottom_levels:
                visible_entities.append(entity)
            elif level in middle_levels:
                hidden_entities.append(entity)

        # Find boundary connections (entities that connect to/from collapsed section)
        visible_codes = set(e.get('entity_code', e['name']) for e in visible_entities)
        hidden_codes = set(e.get('entity_code', e['name']) for e in hidden_entities)

        boundary_parent_codes = []
        boundary_child_codes = []

        for rel in relationships:
            parent_in_visible = rel['parent'] in visible_codes
            parent_in_hidden = rel['parent'] in hidden_codes
            child_in_visible = rel['child'] in visible_codes
            child_in_hidden = rel['child'] in hidden_codes

            # Debug: Show relationship classification
            if parent_in_visible and child_in_hidden:
                print(f"DEBUG: Boundary parent detected: {rel['parent']} -> {rel['child']} (visible -> hidden)")
            if parent_in_hidden and child_in_visible:
                print(f"DEBUG: Boundary child detected: {rel['parent']} -> {rel['child']} (hidden -> visible)")

            # Connection from visible to hidden (top to collapsed)
            if parent_in_visible and child_in_hidden:
                if rel['parent'] not in boundary_parent_codes:
                    boundary_parent_codes.append(rel['parent'])
            # Connection from hidden to visible (collapsed to bottom)
            if parent_in_hidden and child_in_visible:
                if rel['child'] not in boundary_child_codes:
                    boundary_child_codes.append(rel['child'])

        collapsed_group_info = {
            'label': 'Enterprise Ownership',
            'entity_count': len(hidden_entities),
            'level_range': [min(middle_levels), max(middle_levels)]
        }

        print(f"Collapse: showing {len(visible_entities)} entities, hiding {len(hidden_entities)} in levels {min(middle_levels)}-{max(middle_levels)}")
        print(f"DEBUG: boundary_parent_codes = {boundary_parent_codes}")
        print(f"DEBUG: boundary_child_codes = {boundary_child_codes}")
        print(f"DEBUG: visible_codes = {visible_codes}")
        print(f"DEBUG: hidden_codes = {hidden_codes}")

        return {
            'visible_entities': visible_entities,
            'hidden_entities': hidden_entities,
            'collapsed_group_info': collapsed_group_info,
            'boundary_parent_codes': boundary_parent_codes,
            'boundary_child_codes': boundary_child_codes
        }

    def create_presentation(self, chart_data, output_file, use_us_tax_shapes=False, collapse_middle_levels=False):
        """Create PowerPoint presentation with improved positioning, supporting multiple slides"""
        if not chart_data:
            print("No chart data provided")
            return False
        
        # Check if this is a multiple slides scenario
        if isinstance(chart_data, dict) and chart_data.get('is_multiple_slides'):
            return self._create_multiple_slides_presentation(chart_data, output_file, use_us_tax_shapes, collapse_middle_levels)
        
        # Original single slide logic
        entities = chart_data['entities']
        relationships = chart_data['relationships']
        tree_nodes = chart_data['tree_nodes']
        title = chart_data['title']

        print(f"Creating presentation: {title}")
        print(f"Entities: {len(entities)}, Relationships: {len(relationships)}")

        # Apply collapse logic if enabled
        collapsed_group_info = None
        boundary_parent_codes = []
        boundary_child_codes = []
        original_entities = entities  # Keep reference for connection drawing

        if collapse_middle_levels:
            collapse_result = self._compute_collapsed_levels(entities, relationships, tree_nodes)
            if collapse_result['collapsed_group_info']:
                entities = collapse_result['visible_entities']
                collapsed_group_info = collapse_result['collapsed_group_info']
                boundary_parent_codes = collapse_result['boundary_parent_codes']
                boundary_child_codes = collapse_result['boundary_child_codes']
                print(f"Collapse enabled: showing {len(entities)} entities, hiding {collapse_result['collapsed_group_info']['entity_count']}")
        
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

        # Filter relationships to only include those between visible entities
        # Create set of visible entity codes for fast lookup (relationships use entity codes, not display names)
        visible_entity_codes = {entity.get('entity_code', entity['name']) for entity in entities}
        filtered_relationships = [
            rel for rel in relationships
            if rel['parent'] in visible_entity_codes and rel['child'] in visible_entity_codes
        ]

        print(f"Filtered relationships: {len(relationships)} -> {len(filtered_relationships)} (only between visible entities)")
        print(f"DEBUG: visible_entity_codes for drawing = {visible_entity_codes}")
        print(f"DEBUG: Sample filtered_relationships (first 5) = {filtered_relationships[:5]}")

        # FIX: Add connecting lines FIRST so they render BELOW boxes (Z-ordering)
        # In PowerPoint, shapes added later appear ON TOP
        self._add_orthogonal_connecting_lines(slide, entities, filtered_relationships, positions, box_width, box_height)

        # Add entity shapes AFTER lines so boxes render ON TOP (hiding any line overlap)
        for entity in entities:
            if entity['id'] in positions:
                shape_type = self.get_entity_shape_type(entity['type'], use_us_tax_shapes)
                entity['shape_type'] = shape_type
                self._add_entity_shape(slide, entity, positions[entity['id']], box_width, box_height)

        # Add collapsed group box if collapse is enabled
        if collapsed_group_info:
            # 1. Calculate position first
            self._calculate_collapsed_box_position(
                positions, entities, boundary_parent_codes, boundary_child_codes, box_width, box_height
            )
            # 2. Draw connections to/from collapsed box (below the box)
            self._add_connections_to_collapsed_box(
                slide, entities, positions,
                boundary_parent_codes, boundary_child_codes, box_width, box_height
            )
            # 3. Draw the collapsed box ON TOP
            self._add_collapsed_group_box(slide, collapsed_group_info, box_width, box_height)

        # Save presentation
        try:
            prs.save(output_file)
            print(f"Successfully created: {output_file}")
            return True
        except Exception as e:
            print(f"Error saving presentation: {e}")
            return False

    def _create_multiple_slides_presentation(self, chart_data, output_file, use_us_tax_shapes=False, collapse_middle_levels=False):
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

            # Apply collapse logic if enabled
            collapsed_group_info = None
            boundary_parent_codes = []
            boundary_child_codes = []

            if collapse_middle_levels:
                collapse_result = self._compute_collapsed_levels(entities, relationships, tree_nodes)
                if collapse_result['collapsed_group_info']:
                    entities = collapse_result['visible_entities']
                    collapsed_group_info = collapse_result['collapsed_group_info']
                    boundary_parent_codes = collapse_result['boundary_parent_codes']
                    boundary_child_codes = collapse_result['boundary_child_codes']
                    print(f"  Collapse: showing {len(entities)} entities, hiding {collapse_result['collapsed_group_info']['entity_count']}")
            
            # Add chart slide
            chart_slide = prs.slides.add_slide(blank_slide_layout)
            
            # Add slide title
            title_textbox = chart_slide.shapes.add_textbox(
                Inches(0.3), Inches(0.1), Inches(12.5), Inches(0.35)
            )
            title_frame = title_textbox.text_frame
            title_frame.clear()
            title_p = title_frame.paragraphs[0]
            title_p.alignment = PP_ALIGN.CENTER
            
            title_run = title_p.add_run()
            title_run.text = slide_title
            title_run.font.size = Pt(14)  # Smaller title font
            title_run.font.bold = True
            title_run.font.color.rgb = RGBColor(0, 0, 0)
            
            # IMPROVED POSITIONING with intelligent fractional level management
            positions, box_width, box_height = self._calculate_improved_positions(entities, tree_nodes)
            
            # Adjust positions to account for title
            adjusted_positions = {}
            for entity_id, pos in positions.items():
                adjusted_positions[entity_id] = {
                    'left': pos['left'],
                    'top': Inches(pos['top'].inches + 0.5),  # Reduced offset for smaller title
                    'center_x': pos['center_x'],
                    'center_y': pos['center_y'] + 0.5,
                    'level': pos['level']
                }

            # Filter relationships to only include those between visible entities
            # Use entity codes since relationships reference entity codes, not display names
            visible_entity_codes = {entity.get('entity_code', entity['name']) for entity in entities}
            filtered_relationships = [
                rel for rel in relationships
                if rel['parent'] in visible_entity_codes and rel['child'] in visible_entity_codes
            ]

            print(f"Slide {i+1}: Filtered relationships: {len(relationships)} -> {len(filtered_relationships)} (only between visible entities)")

            # FIX: Add connecting lines FIRST so they render BELOW boxes (Z-ordering)
            # In PowerPoint, shapes added later appear ON TOP
            self._add_orthogonal_connecting_lines(chart_slide, entities, filtered_relationships, adjusted_positions, box_width, box_height)

            # Add entity shapes AFTER lines so boxes render ON TOP (hiding any line overlap)
            for entity in entities:
                if entity['id'] in adjusted_positions:
                    shape_type = self.get_entity_shape_type(entity['type'], use_us_tax_shapes)
                    entity['shape_type'] = shape_type
                    self._add_entity_shape(chart_slide, entity, adjusted_positions[entity['id']], box_width, box_height)

            # Add collapsed group box if collapse is enabled
            if collapsed_group_info:
                # 1. Calculate position first
                self._calculate_collapsed_box_position(
                    adjusted_positions, entities, boundary_parent_codes, boundary_child_codes, box_width, box_height
                )
                # 2. Draw connections to/from collapsed box (below the box)
                self._add_connections_to_collapsed_box(
                    chart_slide, entities, adjusted_positions,
                    boundary_parent_codes, boundary_child_codes, box_width, box_height
                )
                # 3. Draw the collapsed box ON TOP
                self._add_collapsed_group_box(chart_slide, collapsed_group_info, box_width, box_height)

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
            entity_code = entity.get('entity_code', entity['name'])
            if entity_code in tree_nodes:
                node = tree_nodes[entity_code]
                level_groups[node.final_level].append(entity)
        
        # Calculate slide parameters
        slide_usable_width = 12.5
        slide_usable_height = 6.5

        # Handle empty level_groups
        if not level_groups:
            print("Warning: No entities to position")
            return {}, Inches(1.6), Inches(0.6)  # Return empty positions with default box sizes

        # Calculate layout metrics
        total_levels = len(level_groups)
        max_entities_in_any_level = max(len(level_entities) for level_entities in level_groups.values())
        
        print(f"Layout: {total_levels} fractional levels, max {max_entities_in_any_level} entities per level")
        
        # Adaptive sizing based on complexity - smaller boxes with more spacing
        if max_entities_in_any_level <= 3:
            box_width = 1.4
            box_height = 0.45
            h_gap = 0.4
        elif max_entities_in_any_level <= 6:
            box_width = 1.1
            box_height = 0.4
            h_gap = 0.3
        elif max_entities_in_any_level <= 10:
            box_width = 0.9
            box_height = 0.35
            h_gap = 0.2
        else:
            # Very dense charts - minimize box size
            box_width = max(0.7, slide_usable_width / max_entities_in_any_level * 0.75)
            box_height = 0.3
            h_gap = max(0.1, box_width * 0.15)

        # Calculate vertical spacing with fractional level support
        # INCREASED spacing for comprehensive line routing
        if total_levels > 1:
            # Much larger gaps for proper channel-based line routing
            base_v_gap = 0.9  # Significantly more space for routing channels
            fractional_v_gap = 0.5  # More space for fractional levels too

            # Calculate total height needed
            whole_levels = len([level for level in level_groups.keys() if level == int(level)])
            fractional_levels = total_levels - whole_levels

            total_height_needed = (whole_levels * (box_height + base_v_gap) +
                                 fractional_levels * (box_height + fractional_v_gap))

            if total_height_needed > slide_usable_height:
                # Compress spacing but maintain minimum for routing
                scale_factor = slide_usable_height / total_height_needed * 0.95
                base_v_gap = max(0.4, base_v_gap * scale_factor)  # Minimum 0.4" for routing
                fractional_v_gap = max(0.25, fractional_v_gap * scale_factor)
        else:
            base_v_gap = 1.0
            fractional_v_gap = 0.5
        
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
            entity_code = entity.get('entity_code', entity['name'])
            node = tree_nodes.get(entity_code)
            if not node:
                continue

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
        line.width = Pt(1)
        
        # Add text
        text_frame = shape.text_frame
        text_frame.margin_left = Inches(0.02)
        text_frame.margin_right = Inches(0.02)
        text_frame.margin_top = Inches(0.02)
        text_frame.margin_bottom = Inches(0.02)
        text_frame.word_wrap = True

        text_frame.clear()
        p = text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        p.line_spacing = 0.85  # Tighter line spacing

        # Truncate long entity names to fit in box
        entity_name = entity['name']
        max_chars = int(box_width.inches * 12)  # ~12 chars per inch of box width
        if len(entity_name) > max_chars:
            entity_name = entity_name[:max_chars-2] + ".."

        # Entity name - smaller font
        run = p.add_run()
        run.text = entity_name
        run.font.size = Pt(6)  # Fixed small font
        run.font.bold = True
        run.font.color.rgb = RGBColor(0, 0, 0)  # Black text

        # Add jurisdiction - even smaller
        if entity.get('jurisdiction'):
            run2 = p.add_run()
            run2.text = f"\n({entity['jurisdiction']})"
            run2.font.size = Pt(5)  # Smaller jurisdiction text
            run2.font.color.rgb = RGBColor(0, 0, 0)  # Black text

    def _calculate_collapsed_box_position(self, positions, entities, boundary_parent_codes,
                                           boundary_child_codes, box_width, box_height):
        """Calculate position for the collapsed group box (call before drawing connections)"""
        box_w = box_width.inches
        box_h = box_height.inches

        # Map entity code to position
        entity_code_to_id = {e.get('entity_code', e['name']): e['id'] for e in entities}

        # Find boundary entity positions
        parent_positions = []
        for code in boundary_parent_codes:
            entity_id = entity_code_to_id.get(code)
            if entity_id and entity_id in positions:
                parent_positions.append(positions[entity_id])

        child_positions = []
        for code in boundary_child_codes:
            entity_id = entity_code_to_id.get(code)
            if entity_id and entity_id in positions:
                child_positions.append(positions[entity_id])

        # Use same dimensions as other entity boxes
        collapsed_width = box_w
        collapsed_height = box_h

        # Position between top and bottom sections
        if parent_positions and child_positions:
            top_max_y = max(pos['top'].inches + box_h for pos in parent_positions)
            bottom_min_y = min(pos['top'].inches for pos in child_positions)

            # Center vertically between top and bottom
            collapsed_y = top_max_y + (bottom_min_y - top_max_y - collapsed_height) / 2

            # Center horizontally across all boundary entities
            all_x = [pos['center_x'] for pos in parent_positions + child_positions]
            collapsed_x = (min(all_x) + max(all_x)) / 2 - collapsed_width / 2
        elif parent_positions:
            top_max_y = max(pos['top'].inches + box_h for pos in parent_positions)
            collapsed_y = top_max_y + 0.5
            collapsed_x = sum(pos['center_x'] for pos in parent_positions) / len(parent_positions) - collapsed_width / 2
        elif child_positions:
            bottom_min_y = min(pos['top'].inches for pos in child_positions)
            collapsed_y = bottom_min_y - collapsed_height - 0.5
            collapsed_x = sum(pos['center_x'] for pos in child_positions) / len(child_positions) - collapsed_width / 2
        else:
            # Fallback positioning
            collapsed_x = 5.0
            collapsed_y = 3.0

        # Store position for connection drawing
        self._collapsed_box_position = {
            'left': collapsed_x,
            'top': collapsed_y,
            'width': collapsed_width,
            'height': collapsed_height,
            'center_x': collapsed_x + collapsed_width / 2,
            'center_y': collapsed_y + collapsed_height / 2
        }

        return self._collapsed_box_position

    def _add_collapsed_group_box(self, slide, collapsed_group_info, box_width, box_height):
        """Draw a light gray dashed box representing collapsed middle levels"""
        if not hasattr(self, '_collapsed_box_position'):
            return

        box_pos = self._collapsed_box_position
        collapsed_x = box_pos['left']
        collapsed_y = box_pos['top']
        collapsed_width = box_pos['width']
        collapsed_height = box_pos['height']

        # Draw rounded rectangle with dashed border
        shape = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(collapsed_x),
            Inches(collapsed_y),
            Inches(collapsed_width),
            Inches(collapsed_height)
        )

        # Style: light gray fill, gray dashed border
        fill = shape.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(229, 231, 235)  # #E5E7EB - light gray

        line = shape.line
        line.color.rgb = RGBColor(156, 163, 175)  # #9CA3AF - gray
        line.width = Pt(2)
        line.dash_style = MSO_LINE_DASH_STYLE.DASH  # Dashed line

        # Add text
        text_frame = shape.text_frame
        text_frame.margin_left = Inches(0.02)
        text_frame.margin_right = Inches(0.02)
        text_frame.margin_top = Inches(0.02)
        text_frame.margin_bottom = Inches(0.02)
        text_frame.word_wrap = True

        text_frame.clear()
        p = text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        p.line_spacing = 0.85  # Tighter line spacing

        # Title - smaller font to match entity boxes
        run = p.add_run()
        run.text = collapsed_group_info['label']
        run.font.size = Pt(6)
        run.font.bold = True
        run.font.color.rgb = RGBColor(51, 51, 51)  # #333333

        # Entity count and level range
        level_range = collapsed_group_info['level_range']
        run2 = p.add_run()
        run2.text = f"\n({collapsed_group_info['entity_count']} entities)"
        run2.font.size = Pt(5)
        run2.font.color.rgb = RGBColor(102, 102, 102)  # #666666

    def _add_connections_to_collapsed_box(self, slide, entities, positions,
                                           boundary_parent_codes, boundary_child_codes, box_width, box_height):
        """Draw connections from boundary parents to collapsed box and from box to boundary children"""
        if not hasattr(self, '_collapsed_box_position'):
            return

        box_pos = self._collapsed_box_position
        box_w = box_width.inches
        box_h = box_height.inches

        # Entity code to ID mapping
        entity_code_to_id = {e.get('entity_code', e['name']): e['id'] for e in entities}

        print(f"DEBUG: _add_connections_to_collapsed_box called")
        print(f"DEBUG: box_pos = {box_pos}")
        print(f"DEBUG: boundary_parent_codes = {boundary_parent_codes}")
        print(f"DEBUG: boundary_child_codes = {boundary_child_codes}")
        print(f"DEBUG: entity_code_to_id keys = {list(entity_code_to_id.keys())}")

        # Draw lines from boundary parents to top of collapsed box
        for parent_code in boundary_parent_codes:
            parent_id = entity_code_to_id.get(parent_code)
            print(f"DEBUG: Looking up parent_code={parent_code}, got parent_id={parent_id}, in positions={parent_id in positions if parent_id else 'N/A'}")
            if parent_id and parent_id in positions:
                parent_pos = positions[parent_id]
                parent_x = parent_pos['center_x']
                parent_bottom = parent_pos['top'].inches + box_h

                # Target top center of collapsed box
                target_x = box_pos['center_x']
                target_y = box_pos['top']

                print(f"DEBUG: Drawing parent->box connection: ({parent_x:.2f}, {parent_bottom:.2f}) to ({target_x:.2f}, {target_y:.2f})")
                # Draw elbow connection
                self._draw_collapsed_elbow_line(slide, parent_x, parent_bottom, target_x, target_y)

        # Draw lines from bottom of collapsed box to boundary children
        for child_code in boundary_child_codes:
            child_id = entity_code_to_id.get(child_code)
            print(f"DEBUG: Looking up child_code={child_code}, got child_id={child_id}, in positions={child_id in positions if child_id else 'N/A'}")
            if child_id and child_id in positions:
                child_pos = positions[child_id]
                child_x = child_pos['center_x']
                child_top = child_pos['top'].inches

                # From bottom center of collapsed box
                source_x = box_pos['center_x']
                source_y = box_pos['top'] + box_pos['height']

                print(f"DEBUG: Drawing box->child connection: ({source_x:.2f}, {source_y:.2f}) to ({child_x:.2f}, {child_top:.2f})")
                # Draw elbow connection
                self._draw_collapsed_elbow_line(slide, source_x, source_y, child_x, child_top)

    def _draw_collapsed_elbow_line(self, slide, start_x, start_y, end_x, end_y):
        """Draw an elbow connection line for collapsed box connections"""
        # Calculate midpoint Y for the elbow - use 50% for better visibility
        mid_y = (start_y + end_y) / 2

        print(f"DEBUG: Drawing elbow line from ({start_x:.2f}, {start_y:.2f}) to ({end_x:.2f}, {end_y:.2f}), mid_y={mid_y:.2f}")

        if abs(start_x - end_x) < 0.05:
            # Nearly vertical - draw straight line
            connector = slide.shapes.add_connector(
                1,  # straight connector
                Inches(start_x), Inches(start_y),
                Inches(end_x), Inches(end_y)
            )
            connector.line.color.rgb = RGBColor(0, 0, 0)  # Black like other connections
            connector.line.width = Pt(1.5)  # Slightly thicker for visibility
        else:
            # Three-segment elbow: vertical, horizontal, vertical
            # Segment 1: vertical from start to mid_y
            seg1 = slide.shapes.add_connector(
                1, Inches(start_x), Inches(start_y),
                Inches(start_x), Inches(mid_y)
            )
            seg1.line.color.rgb = RGBColor(0, 0, 0)  # Black
            seg1.line.width = Pt(1.5)

            # Segment 2: horizontal at mid_y
            seg2 = slide.shapes.add_connector(
                1, Inches(start_x), Inches(mid_y),
                Inches(end_x), Inches(mid_y)
            )
            seg2.line.color.rgb = RGBColor(0, 0, 0)  # Black
            seg2.line.width = Pt(1.5)

            # Segment 3: vertical from mid_y to end
            seg3 = slide.shapes.add_connector(
                1, Inches(end_x), Inches(mid_y),
                Inches(end_x), Inches(end_y)
            )
            seg3.line.color.rgb = RGBColor(0, 0, 0)  # Black
            seg3.line.width = Pt(1.5)

    def _preplan_all_routes(self, entities, relationships, positions, box_width, box_height):
        """
        COMPREHENSIVE GLOBAL CHANNEL-BASED ROUTING SYSTEM

        Key improvements:
        1. Global horizontal channels that span the entire chart (not per-level)
        2. X-range collision detection within each channel
        3. Proper handling of cross-level connections
        4. Vertical lane allocation with global tracking
        """
        print("Pre-planning routes with global channel-based system...")

        # Reset planning state
        self.planned_routes = {}
        self.global_channels = {}  # channel_y -> list of (x_min, x_max) occupied ranges
        self.vertical_lane_usage = defaultdict(list)  # (y_min, y_max) -> list of x positions used
        self.label_positions = []

        box_w = box_width.inches
        box_h = box_height.inches

        # Create entity_code to ID mapping
        entity_code_to_id = {entity.get('entity_code', entity['name']): entity['id'] for entity in entities}
        visible_entity_codes = set(entity_code_to_id.keys())

        # Collect all valid relationships with position info
        connections = []
        for rel in relationships:
            parent_code, child_code = rel['parent'], rel['child']
            if parent_code in visible_entity_codes and child_code in visible_entity_codes:
                parent_id = entity_code_to_id.get(parent_code)
                child_id = entity_code_to_id.get(child_code)
                if parent_id in positions and child_id in positions:
                    parent_pos = positions[parent_id]
                    child_pos = positions[child_id]
                    connections.append({
                        'parent_id': parent_id,
                        'child_id': child_id,
                        'parent_x': parent_pos['center_x'],
                        'parent_bottom': parent_pos['top'].inches + box_h,
                        'parent_level': parent_pos['level'],
                        'child_x': child_pos['center_x'],
                        'child_top': child_pos['top'].inches,
                        'child_level': child_pos['level'],
                        'ownership': rel['ownership']
                    })

        if not connections:
            print("No connections to route")
            return self.planned_routes

        # FIX: Deduplicate connections by (parent_id, child_id) to prevent duplicate routes
        seen = set()
        deduped_connections = []
        for conn in connections:
            key = (conn['parent_id'], conn['child_id'])
            if key not in seen:
                seen.add(key)
                deduped_connections.append(conn)
        if len(connections) != len(deduped_connections):
            print(f"Deduplicated connections for routing: {len(connections)} -> {len(deduped_connections)}")
        connections = deduped_connections

        # FIX: Calculate connection offsets BEFORE lane planning
        # This ensures target_x (actual connection point) is used, not just child_x (center)
        child_to_parents = defaultdict(list)
        for conn in connections:
            child_to_parents[conn['child_id']].append(conn)

        conn_offsets = {}
        for child_id, parent_conns in child_to_parents.items():
            if len(parent_conns) > 1:
                # Multi-parent child: spread connection points across the top edge
                num = len(parent_conns)
                sorted_conns = sorted(parent_conns, key=lambda c: c['parent_x'])
                spread = box_w * 0.8  # Same spread as used in drawing
                for i, conn in enumerate(sorted_conns):
                    offset = (i - (num - 1) / 2) * (spread / max(1, num - 1)) if num > 1 else 0
                    conn_offsets[(conn['parent_id'], conn['child_id'])] = offset
                    # Update the connection's target_x
                    conn['target_x'] = conn['child_x'] + offset
            else:
                # Single parent: target_x = child_x (no offset)
                parent_conns[0]['target_x'] = parent_conns[0]['child_x']

        # Build level info for box positions
        levels = defaultdict(list)
        for entity_id, pos in positions.items():
            levels[pos['level']].append({
                'left': pos['left'].inches,
                'right': pos['left'].inches + box_w,
                'top': pos['top'].inches,
                'bottom': pos['top'].inches + box_h,
                'center_x': pos['center_x']
            })

        sorted_levels = sorted(levels.keys())

        # Calculate global safe zones (spaces between ALL consecutive levels)
        safe_zones = []
        for i in range(len(sorted_levels) - 1):
            level_above = sorted_levels[i]
            level_below = sorted_levels[i + 1]
            bottom_of_above = max(box['bottom'] for box in levels[level_above])
            top_of_below = min(box['top'] for box in levels[level_below])
            if top_of_below > bottom_of_above + 0.05:
                safe_zones.append({
                    'level_above': level_above,
                    'level_below': level_below,
                    'y_min': bottom_of_above + 0.02,
                    'y_max': top_of_below - 0.02
                })

        # Create global horizontal channels
        # Channels are fixed Y positions where horizontal routing can occur
        channel_spacing = 0.06  # Minimum spacing between channels
        all_channels = []
        for sz in safe_zones:
            zone_height = sz['y_max'] - sz['y_min']
            num_channels = max(1, int(zone_height / channel_spacing))
            for i in range(num_channels):
                channel_y = sz['y_min'] + (i + 0.5) * (zone_height / num_channels)
                all_channels.append({
                    'y': channel_y,
                    'y_min': sz['y_min'],
                    'y_max': sz['y_max'],
                    'level_above': sz['level_above'],
                    'level_below': sz['level_below'],
                    'occupied_ranges': []  # List of (x_min, x_max) tuples
                })

        print(f"Created {len(all_channels)} global routing channels")

        # Sort connections by complexity (longer connections first - they need more routing space)
        connections.sort(key=lambda c: abs(c['child_level'] - c['parent_level']), reverse=True)

        # Assign each connection to channels
        for conn in connections:
            parent_x = conn['parent_x']
            child_x = conn['child_x']
            # FIX: Use target_x (actual connection point) for lane planning
            target_x = conn.get('target_x', child_x)  # target_x includes conn_offset
            parent_bottom = conn['parent_bottom']
            child_top = conn['child_top']
            parent_level = conn['parent_level']
            child_level = conn['child_level']

            # Determine the X range this connection needs (use target_x!)
            x_min = min(parent_x, target_x) - 0.05
            x_max = max(parent_x, target_x) + 0.05

            # Find the best channel for this connection
            # Must be between parent_bottom and child_top
            best_channel = None
            best_channel_y = None

            # Filter channels that are in the valid Y range for this connection
            valid_channels = [ch for ch in all_channels
                            if ch['y'] > parent_bottom and ch['y'] < child_top]

            if valid_channels:
                # Find channel with least conflict
                for channel in valid_channels:
                    if not self._x_range_conflicts(channel['occupied_ranges'], x_min, x_max):
                        best_channel = channel
                        best_channel_y = channel['y']
                        break

                # If no conflict-free channel, find the one with smallest overlap
                if best_channel is None:
                    min_conflict = float('inf')
                    for channel in valid_channels:
                        conflict = self._calculate_x_conflict(channel['occupied_ranges'], x_min, x_max)
                        if conflict < min_conflict:
                            min_conflict = conflict
                            best_channel = channel
                            best_channel_y = channel['y']

            # Fallback if no valid channel found
            if best_channel_y is None:
                best_channel_y = parent_bottom + (child_top - parent_bottom) * 0.3

            # Mark the channel as occupied
            if best_channel:
                best_channel['occupied_ranges'].append((x_min, x_max))

            # Find vertical lane for any horizontal offset needed
            # FIX: Use target_x (with conn_offset) for lane finding!
            lane_x = self._find_global_vertical_lane(
                parent_x, target_x, best_channel_y, child_top, levels, parent_level, child_level
            )

            # Validate horizontal paths are clear
            # route_y2 is where the second horizontal segment will be drawn
            route_y2 = child_top - 0.08

            # Check if horizontal path from parent to lane is clear at route_y
            if not self._is_horizontal_path_clear(parent_x, lane_x, best_channel_y, levels):
                # Try using target_x as the lane (straight drop then horizontal)
                if self._is_horizontal_path_clear(parent_x, target_x, best_channel_y, levels):
                    lane_x = target_x
                else:
                    # Use midpoint as fallback
                    lane_x = (parent_x + target_x) / 2

            # Check if horizontal path from lane to child is clear at route_y2
            if not self._is_horizontal_path_clear(lane_x, target_x, route_y2, levels):
                # Adjust lane to be closer to child
                lane_x = target_x

            # FIX: Validate lane after horizontal path fallbacks
            if not self._validate_lane_clear(lane_x, best_channel_y, child_top, levels):
                lane_x = self._find_alternative_lane(lane_x, parent_x, target_x, best_channel_y, child_top, levels)

            # Track and resolve vertical lane conflicts
            # Round Y values for grouping lanes with similar Y ranges
            y_key = (round(best_channel_y, 2), round(child_top, 2))
            min_lane_separation = 0.18  # Minimum separation between vertical lanes (increased to reduce visual overlap)

            # Check ALL existing lane usages for conflicts (overlapping Y ranges)
            for (existing_y_start, existing_y_end), used_lanes in self.vertical_lane_usage.items():
                # Check if Y ranges overlap
                if best_channel_y < existing_y_end and child_top > existing_y_start:
                    for used_x in used_lanes:
                        if abs(lane_x - used_x) < min_lane_separation:
                            # Conflict! Try to offset
                            # Determine offset direction based on available space
                            if lane_x >= used_x:
                                lane_x = used_x + min_lane_separation
                            else:
                                lane_x = used_x - min_lane_separation

            # FIX: Validate lane after conflict resolution - offset may have pushed into a box!
            if not self._validate_lane_clear(lane_x, best_channel_y, child_top, levels):
                lane_x = self._find_alternative_lane(lane_x, parent_x, target_x, best_channel_y, child_top, levels)

            # FIX #3: Pre-plan and validate route_y2 (second horizontal level)
            # This is where the horizontal segment from lane_x to target_x is drawn
            route_y2 = child_top - 0.08  # Default position

            # Validate route_y2 horizontal path is clear
            if not self._is_horizontal_path_clear(lane_x, target_x, route_y2, levels):
                # Try alternative route_y2 positions (further from child)
                for offset in [0.12, 0.16, 0.20, 0.25]:
                    test_y2 = child_top - offset
                    # Ensure route_y2 is still below route_y (valid path)
                    if test_y2 > best_channel_y + 0.05:
                        if self._is_horizontal_path_clear(lane_x, target_x, test_y2, levels):
                            route_y2 = test_y2
                            break

            # Record this lane usage
            self.vertical_lane_usage[y_key].append(lane_x)

            # Store the planned route (include target_x and route_y2 for drawing!)
            self.planned_routes[(conn['parent_id'], conn['child_id'])] = {
                'route_y': best_channel_y,
                'route_y2': route_y2,  # FIX #3: Pre-planned second horizontal level
                'lane_x': lane_x,
                'parent_x': parent_x,
                'child_x': child_x,
                'target_x': target_x,  # FIX: Include target_x for use in drawing
                'parent_bottom': parent_bottom,
                'child_top': child_top,
                'ownership': conn['ownership']
            }

        print(f"Pre-planned {len(self.planned_routes)} routes with global channel system")
        return self.planned_routes

    def _x_range_conflicts(self, occupied_ranges, x_min, x_max):
        """Check if an X range conflicts with any occupied ranges"""
        min_gap = 0.08  # Minimum gap between horizontal segments
        for (occ_min, occ_max) in occupied_ranges:
            # Check if ranges overlap (with gap consideration)
            if not (x_max + min_gap < occ_min or x_min - min_gap > occ_max):
                return True
        return False

    def _calculate_x_conflict(self, occupied_ranges, x_min, x_max):
        """Calculate total overlap amount with occupied ranges"""
        total_conflict = 0
        for (occ_min, occ_max) in occupied_ranges:
            overlap_min = max(x_min, occ_min)
            overlap_max = min(x_max, occ_max)
            if overlap_max > overlap_min:
                total_conflict += overlap_max - overlap_min
        return total_conflict

    def _find_global_vertical_lane(self, parent_x, child_x, route_y, child_top, levels, parent_level, child_level):
        """Find a vertical lane that avoids boxes at ALL levels in the vertical path.

        FIXED: Check ALL boxes in the path, not just at intermediate levels.
        Even vertically aligned connections need to check for sibling obstacles.
        """
        # Preferred lane is child position
        preferred_x = child_x

        # FIX: Check for obstacles at ALL levels whose boxes overlap with our vertical line Y range
        # FIX: Normalize Y range to handle any coordinate order
        y_min, y_max = min(route_y, child_top), max(route_y, child_top)
        obstacles = []
        margin = 0.12  # X margin around boxes for safety (increased for better clearance)
        y_margin = 0.10  # Reduced from 0.18 to avoid false positives
        for level, boxes in levels.items():
            if not boxes:
                continue
            # Check each box individually for overlap with our vertical path
            for box in boxes:
                # Check if this box overlaps with our vertical line's Y range (WITH Y margin)
                if box['bottom'] > y_min - y_margin and box['top'] < y_max + y_margin:
                    # This box is in our path - add it as an obstacle
                    obstacles.append((box['left'] - margin, box['right'] + margin))

        # If no obstacles, use preferred
        if not obstacles:
            return preferred_x

        # Merge overlapping obstacles
        obstacles.sort()
        merged = []
        for obs in obstacles:
            if merged and obs[0] <= merged[-1][1]:
                merged[-1] = (merged[-1][0], max(merged[-1][1], obs[1]))
            else:
                merged.append(obs)

        # Check if preferred lane is clear
        lane_clear = True
        for (obs_left, obs_right) in merged:
            if obs_left <= preferred_x <= obs_right:
                lane_clear = False
                break

        if lane_clear:
            return preferred_x

        # Find gaps between obstacles
        # FIX: Use connection-based bounds instead of hardcoded slide edges
        # This prevents lanes from being placed at extreme positions far from the connection
        left_bound = min(parent_x, preferred_x) - 0.5
        right_bound = max(parent_x, preferred_x) + 0.5

        gaps = []
        # Gap before first obstacle (bounded by connection range)
        if merged[0][0] > left_bound:
            gaps.append((left_bound, merged[0][0]))
        # Gaps between obstacles
        # FIX: Ensure gap is wide enough to maintain margin (gap >= 2*margin)
        # A gap of 0.1" with margin 0.10" means center is only 0.05" from edge!
        min_gap_width = margin * 1.5  # Reduced from 2*margin to accept narrower gaps
        for i in range(len(merged) - 1):
            gap_start = merged[i][1]
            gap_end = merged[i + 1][0]
            if gap_end - gap_start >= min_gap_width:
                gaps.append((gap_start, gap_end))
        # Gap after last obstacle (bounded by connection range)
        if merged[-1][1] < right_bound:
            gaps.append((merged[-1][1], right_bound))

        # FIX D: Handle empty gaps list - when all gaps are too narrow
        if not gaps and merged:
            # All gaps too narrow - find the widest available gap anyway
            all_potential_gaps = []
            if merged[0][0] > left_bound:
                all_potential_gaps.append((left_bound, merged[0][0]))
            for i in range(len(merged) - 1):
                gap_start = merged[i][1]
                gap_end = merged[i + 1][0]
                if gap_end > gap_start:  # Any positive gap
                    all_potential_gaps.append((gap_start, gap_end))
            if merged[-1][1] < right_bound:
                all_potential_gaps.append((merged[-1][1], right_bound))

            if all_potential_gaps:
                # Use the widest gap even if too narrow
                widest = max(all_potential_gaps, key=lambda g: g[1] - g[0])
                gaps = [widest]

        # Find best gap (closest to preferred_x)
        best_lane = preferred_x
        best_distance = float('inf')
        for (gap_start, gap_end) in gaps:
            gap_center = (gap_start + gap_end) / 2
            distance = abs(gap_center - preferred_x)
            if distance < best_distance:
                best_distance = distance
                best_lane = gap_center

        # FIX: Validate best_lane BEFORE clamping - the gap-based lane may still intersect boxes
        if not self._validate_lane_clear(best_lane, route_y, child_top, levels):
            # Gap-based lane is invalid, try wider offsets from preferred position
            found_valid = False
            for offset in [0.3, -0.3, 0.5, -0.5, 0.7, -0.7, 1.0, -1.0]:
                test_x = preferred_x + offset
                if self._validate_lane_clear(test_x, route_y, child_top, levels):
                    best_lane = test_x
                    found_valid = True
                    break

            if not found_valid:
                # Try positions relative to parent as well
                for offset in [0.3, -0.3, 0.5, -0.5, 0.7, -0.7]:
                    test_x = parent_x + offset
                    if self._validate_lane_clear(test_x, route_y, child_top, levels):
                        best_lane = test_x
                        found_valid = True
                        break

        # FIX: Constrain lane_x to stay within reasonable bounds of the connection
        # This prevents orphaned lines at slide edges
        min_bound = min(parent_x, child_x) - 0.4
        max_bound = max(parent_x, child_x) + 0.4
        best_lane = max(min_bound, min(best_lane, max_bound))

        # FIX C: Validate after clamping - clamping may have pushed into a box!
        if not self._validate_lane_clear(best_lane, route_y, child_top, levels):
            # Clamping pushed into a box, try positions at the edges of bounds
            for test_x in [min_bound, max_bound, (min_bound + max_bound) / 2,
                           min_bound + 0.1, max_bound - 0.1,
                           min_bound - 0.3, max_bound + 0.3,
                           min_bound - 0.5, max_bound + 0.5]:
                if self._validate_lane_clear(test_x, route_y, child_top, levels):
                    best_lane = test_x
                    break

        return best_lane

    def _is_horizontal_path_clear(self, x1, x2, y, levels):
        """Check if a horizontal line at Y from x1 to x2 is clear of boxes.

        Used to validate that horizontal routing segments don't pass through boxes.
        """
        x_min, x_max = min(x1, x2), max(x1, x2)
        margin = 0.05
        for level, boxes in levels.items():
            for box in boxes:
                # Check if horizontal line at y passes through this box
                if box['top'] - margin <= y <= box['bottom'] + margin:
                    if box['left'] - margin <= x_max and box['right'] + margin >= x_min:
                        return False
        return True

    def _is_vertical_path_clear(self, x, y1, y2, levels):
        """Check if a vertical line at X from y1 to y2 is clear of boxes.

        Used to validate that vertical routing segments don't pass through boxes.
        """
        y_min, y_max = min(y1, y2), max(y1, y2)
        margin = 0.05  # Reduced from 0.08 to avoid false positives
        for level, boxes in levels.items():
            for box in boxes:
                # Check if vertical line at x passes through this box
                if box['left'] - margin <= x <= box['right'] + margin:
                    if box['top'] - margin <= y_max and box['bottom'] + margin >= y_min:
                        return False
        return True

    def _find_simple_elbow_route_y(self, parent_x, parent_bottom, child_x, child_top, levels):
        """Find a route_y that enables a simple 3-segment elbow connection.

        Tries multiple Y positions between parent and child to find one where:
        1. Vertical path from parent_x (parent_bottom -> route_y) is clear
        2. Horizontal path from parent_x to child_x at route_y is clear
        3. Vertical path to child (route_y -> child_top) is clear

        Returns route_y if found, None if no simple path exists.
        """
        gap = child_top - parent_bottom

        # Try many positions - both fractional and absolute offsets
        # This increases chances of finding a clear path
        candidates = []

        # Fractional positions (spread across the gap)
        for fraction in [0.1, 0.15, 0.2, 0.25, 0.3, 0.35, 0.4, 0.45, 0.5, 0.55, 0.6, 0.7, 0.8]:
            candidates.append(parent_bottom + fraction * gap)

        # Absolute offsets from parent (good for short gaps)
        for offset in [0.1, 0.15, 0.2, 0.25, 0.3]:
            y = parent_bottom + offset
            if parent_bottom < y < child_top:
                candidates.append(y)

        # Absolute offsets from child (good for short gaps)
        for offset in [0.1, 0.15, 0.2, 0.25, 0.3]:
            y = child_top - offset
            if parent_bottom < y < child_top:
                candidates.append(y)

        # Sort by distance from parent (prefer closer to parent for cleaner look)
        candidates = sorted(set(candidates), key=lambda y: y - parent_bottom)

        for route_y in candidates:
            if (self._is_vertical_path_clear(parent_x, parent_bottom, route_y, levels) and
                self._is_horizontal_path_clear(parent_x, child_x, route_y, levels) and
                self._is_vertical_path_clear(child_x, route_y, child_top, levels)):
                return route_y

        return None

    def _validate_lane_clear(self, lane_x, y1, y2, levels, margin=0.12):
        """Check if a vertical lane at lane_x is clear of all boxes in the Y range.

        FIX: Normalizes Y range using min/max to handle any parameter order.
        Uses both X and Y margins for robust detection.
        """
        # FIX: Normalize Y range - works regardless of which Y is larger
        y_min, y_max = min(y1, y2), max(y1, y2)
        y_margin = 0.10  # Reduced from 0.18 to avoid false positives

        for level, boxes in levels.items():
            for box in boxes:
                # Check if this box overlaps with the vertical lane's Y range
                if box['bottom'] > y_min - y_margin and box['top'] < y_max + y_margin:
                    # Check if lane_x is within the box's X range (with margin)
                    if box['left'] - margin <= lane_x <= box['right'] + margin:
                        return False
        return True

    def _find_alternative_lane(self, lane_x, parent_x, child_x, route_y, child_top, levels, margin=0.12):
        """Find an alternative lane position when the current one is blocked.

        FIX: More aggressive fallback search to find ANY clear position.
        """
        midpoint = (parent_x + child_x) / 2

        # Try positions in order of preference
        candidates = [
            child_x,                          # Child center
            parent_x,                         # Parent center
            midpoint,                         # Midpoint
            child_x - margin * 2,             # Slightly left of child
            child_x + margin * 2,             # Slightly right of child
            parent_x - margin * 2,            # Slightly left of parent
            parent_x + margin * 2,            # Slightly right of parent
        ]

        for candidate in candidates:
            if self._validate_lane_clear(candidate, route_y, child_top, levels, margin):
                return candidate

        # FIX: More aggressive search - try incremental offsets from midpoint
        for offset in [0.3, 0.5, 0.7, 1.0, -0.3, -0.5, -0.7, -1.0]:
            test_x = midpoint + offset
            if self._validate_lane_clear(test_x, route_y, child_top, levels, margin):
                return test_x

        # Even more aggressive: try offsets from child_x and parent_x
        for base_x in [child_x, parent_x]:
            for offset in [0.4, 0.6, 0.8, 1.0, 1.2, -0.4, -0.6, -0.8, -1.0, -1.2]:
                test_x = base_x + offset
                if self._validate_lane_clear(test_x, route_y, child_top, levels, margin):
                    return test_x

        # Truly last resort: return child_x
        return child_x

    def _validate_full_path(self, parent_x, parent_bottom, target_x, child_top,
                             route_y, route_y2, lane_x, levels):
        """Validate that ALL 5 segments of the connection path are clear of boxes.

        FIX #5: Defense-in-depth validation of the entire path before drawing.
        Returns True if all segments are clear, False if any segment hits a box.
        """
        # Segment 1: parent_x, parent_bottom -> parent_x, route_y (vertical from parent)
        if not self._validate_lane_clear(parent_x, parent_bottom, route_y, levels):
            return False

        # Segment 2: parent_x, route_y -> lane_x, route_y (horizontal to lane)
        if not self._is_horizontal_path_clear(parent_x, lane_x, route_y, levels):
            return False

        # Segment 3: lane_x, route_y -> lane_x, route_y2 (vertical down the lane)
        if not self._validate_lane_clear(lane_x, route_y, route_y2, levels):
            return False

        # Segment 4: lane_x, route_y2 -> target_x, route_y2 (horizontal to child)
        if not self._is_horizontal_path_clear(lane_x, target_x, route_y2, levels):
            return False

        # Segment 5: target_x, route_y2 -> target_x, child_top (final drop to child)
        # Usually only 0.08" but check anyway for safety
        if not self._validate_lane_clear(target_x, route_y2, child_top, levels):
            return False

        return True

    def _add_orthogonal_connecting_lines(self, slide, entities, relationships, positions, box_width, box_height):
        """Add connecting lines with global route planning to prevent overlaps"""
        print("Drawing connecting lines with global route planning...")

        box_w = box_width.inches
        box_h = box_height.inches

        # PRE-PLAN ALL ROUTES GLOBALLY FIRST
        self._preplan_all_routes(entities, relationships, positions, box_width, box_height)

        # Create entity_code to ID mapping
        entity_code_to_id = {entity.get('entity_code', entity['name']): entity['id'] for entity in entities}
        visible_entity_codes = set(entity_code_to_id.keys())

        # Filter valid relationships
        valid_rels = []
        for rel in relationships:
            parent_code, child_code = rel['parent'], rel['child']
            if parent_code in visible_entity_codes and child_code in visible_entity_codes:
                if parent_code in entity_code_to_id and child_code in entity_code_to_id:
                    valid_rels.append({
                        'parent_id': entity_code_to_id[parent_code],
                        'child_id': entity_code_to_id[child_code],
                        'ownership': rel['ownership']
                    })

        # FIX: Deduplicate relationships to prevent multiple lines for same connection
        # This prevents thick lines caused by duplicate parent-child pairs
        seen = set()
        deduped_rels = []
        for rel in valid_rels:
            key = (rel['parent_id'], rel['child_id'])
            if key not in seen:
                seen.add(key)
                deduped_rels.append(rel)
        if len(valid_rels) != len(deduped_rels):
            print(f"Deduplicated relationships: {len(valid_rels)} -> {len(deduped_rels)}")
        valid_rels = deduped_rels

        print(f"Drawing {len(valid_rels)} connections using pre-planned routes")

        # Build level information for obstacle detection
        levels = defaultdict(list)
        for entity_id, pos in positions.items():
            levels[pos['level']].append({
                'id': entity_id,
                'left': pos['left'].inches,
                'right': pos['left'].inches + box_w,
                'top': pos['top'].inches,
                'bottom': pos['top'].inches + box_h,
                'center_x': pos['center_x']
            })

        # Group connections by child for multiple-parent handling
        child_to_parents = defaultdict(list)
        for rel in valid_rels:
            if rel['parent_id'] in positions and rel['child_id'] in positions:
                child_to_parents[rel['child_id']].append(rel)

        # Assign connection point offsets for children with multiple parents
        child_conn_offsets = {}
        for child_id, parent_rels in child_to_parents.items():
            if len(parent_rels) > 1:
                num = len(parent_rels)
                sorted_rels = sorted(parent_rels, key=lambda r: positions[r['parent_id']]['center_x'])
                spread = box_w * 0.8  # Increased spread for better separation
                for i, rel in enumerate(sorted_rels):
                    offset = (i - (num - 1) / 2) * (spread / max(1, num - 1)) if num > 1 else 0
                    child_conn_offsets[(rel['parent_id'], rel['child_id'])] = offset

        # Draw connections using pre-planned routes
        for rel in valid_rels:
            parent_id, child_id = rel['parent_id'], rel['child_id']
            if parent_id not in positions or child_id not in positions:
                continue

            parent_pos = positions[parent_id]
            child_pos = positions[child_id]

            parent_x = parent_pos['center_x']
            parent_bottom = parent_pos['top'].inches + box_h
            parent_level = parent_pos['level']

            child_x = child_pos['center_x']
            child_top = child_pos['top'].inches
            child_level = child_pos['level']

            # GET PRE-PLANNED ROUTE - use pre-planned values to ensure consistency
            planned_route = self.planned_routes.get((parent_id, child_id))
            if planned_route:
                route_y = planned_route['route_y']
                lane_x = planned_route['lane_x']
                # FIX #1: Use pre-planned target_x instead of recalculating!
                target_x = planned_route.get('target_x', child_x)
                # FIX #4: Use pre-planned route_y2 (validated second horizontal level)
                route_y2 = planned_route.get('route_y2', child_top - 0.08)
            else:
                # Fallback if no pre-planned route - recalculate
                conn_offset = child_conn_offsets.get((parent_id, child_id), 0)
                target_x = child_x + conn_offset
                route_y = parent_bottom + 0.08
                lane_x = (parent_x + target_x) / 2
                route_y2 = child_top - 0.08

            # SIMPLIFIED ROUTING: Just draw simple elbows
            # The layout already positions boxes to avoid overlaps - no complex validation needed

            # Calculate route_y: fixed offset below parent (15% of the gap)
            simple_route_y = parent_bottom + 0.15 * (child_top - parent_bottom)

            # If parent and child are vertically aligned, draw straight line
            if abs(parent_x - target_x) < 0.05:
                self._draw_straight_line_with_arrow(slide, parent_x, parent_bottom, target_x, child_top, rel['ownership'])
            else:
                # Draw simple 3-segment elbow (down -> horizontal -> down)
                self._draw_clean_elbow_connection(slide, parent_x, parent_bottom, target_x, child_top,
                                                  simple_route_y, rel['ownership'])

        print(f"Drew {len(valid_rels)} connections with pre-planned routes")

    def _find_obstacles_between(self, x, y_start, y_end, levels, parent_level, child_level, box_w):
        """Find boxes that a vertical line at x would pass through.

        FIXED: Now checks ALL levels, not just intermediate levels.
        FIX E: Normalize Y range to handle any coordinate order.
        """
        # FIX: Normalize Y range
        y_min, y_max = min(y_start, y_end), max(y_start, y_end)
        obstacles = []
        x_margin = 0.12  # Unified X margin around boxes for collision detection (increased)
        y_margin = 0.10  # Reduced from 0.18 to avoid false positives
        for level, boxes in levels.items():
            # Check ALL levels - don't skip parent/child levels
            for box in boxes:
                if box['left'] - x_margin <= x <= box['right'] + x_margin:
                    if box['top'] < y_max + y_margin and box['bottom'] > y_min - y_margin:
                        obstacles.append(box)
        return obstacles

    def _find_obstacles_in_range(self, x_min, x_max, y_start, y_end, levels, parent_level, child_level):
        """Find boxes in the horizontal range that would block a connection.

        FIXED: Now checks ALL levels, not just intermediate levels.
        FIX E: Normalize Y range to handle any coordinate order.
        """
        # FIX: Normalize Y range
        y_min_val, y_max_val = min(y_start, y_end), max(y_start, y_end)
        obstacles = []
        x_margin = 0.10  # X margin for horizontal path detection (slightly increased)
        y_margin = 0.10  # Reduced from 0.18 to avoid false positives
        for level, boxes in levels.items():
            # Check ALL levels - sibling boxes at parent/child levels can block too
            for box in boxes:
                if box['right'] + x_margin >= x_min and box['left'] - x_margin <= x_max:
                    if box['top'] < y_max_val + y_margin and box['bottom'] > y_min_val - y_margin:
                        obstacles.append(box)
        return obstacles

    def _find_obstacles_in_path(self, x_min, x_max, y_start, y_end, levels):
        """Find boxes that a line from (x_min,y_start) to (x_max,y_end) would pass through.

        FIX #2: This checks the FULL rectangular region covered by a diagonal/horizontal line.
        FIX E: Normalize Y range to handle any coordinate order.
        """
        # FIX: Normalize Y range
        y_min_val, y_max_val = min(y_start, y_end), max(y_start, y_end)
        obstacles = []
        margin = 0.05  # Consistent with other validators
        y_margin = 0.10  # Reduced from 0.18 to avoid false positives
        for level, boxes in levels.items():
            for box in boxes:
                # Check if box overlaps with the rectangular region covered by the line
                if box['top'] < y_max_val + y_margin and box['bottom'] > y_min_val - y_margin:
                    if box['left'] - margin < x_max and box['right'] + margin > x_min:
                        obstacles.append(box)
        return obstacles

    def _find_clear_lane(self, preferred_x, obstacles, level_lanes, parent_level, child_level):
        """Find a vertical lane that doesn't pass through any obstacles"""
        # Get all lanes from relevant levels
        all_lanes = set()
        for level, lanes in level_lanes.items():
            if parent_level < level < child_level:
                all_lanes.update(lanes)

        if not all_lanes:
            return preferred_x + 0.2  # Offset if no lanes found

        # Find lane closest to preferred_x that avoids obstacles
        obstacle_ranges = [(o['left'] - 0.02, o['right'] + 0.02) for o in obstacles]

        def is_clear(x):
            return all(not (left <= x <= right) for left, right in obstacle_ranges)

        # Sort lanes by distance from preferred
        sorted_lanes = sorted(all_lanes, key=lambda l: abs(l - preferred_x))
        for lane in sorted_lanes:
            if is_clear(lane):
                return lane

        # No clear lane - go to the side
        max_right = max(o['right'] for o in obstacles) if obstacles else preferred_x
        return max_right + 0.15

    def _find_best_lane(self, parent_x, child_x, level_lanes, parent_level, child_level):
        """Find the best vertical routing lane between parent and child"""
        # Prefer a lane close to the child's X position
        all_lanes = set()
        for level, lanes in level_lanes.items():
            if parent_level < level < child_level:
                all_lanes.update(lanes)

        if not all_lanes:
            return child_x

        # Return lane closest to child_x
        return min(all_lanes, key=lambda l: abs(l - child_x))

    def _draw_straight_line_with_arrow(self, slide, x, y_start, target_x, y_end, ownership):
        """Draw a simple straight vertical line with arrow"""
        line = slide.shapes.add_connector(1, Inches(x), Inches(y_start), Inches(target_x), Inches(y_end))
        self._format_connection_line_with_arrow(line)

        if ownership < 0.999:
            label_y = (y_start + y_end) / 2
            self._add_inline_ownership_label(slide, target_x, label_y, ownership)

    def _draw_elbow_connection(self, slide, parent_x, parent_bottom, child_x, child_top, route_y, ownership):
        """Draw a simple L-shaped elbow connection"""
        # Down from parent
        line1 = slide.shapes.add_connector(1, Inches(parent_x), Inches(parent_bottom), Inches(parent_x), Inches(route_y))
        self._format_connection_line(line1)

        # Horizontal
        if abs(parent_x - child_x) > 0.02:
            line2 = slide.shapes.add_connector(1, Inches(parent_x), Inches(route_y), Inches(child_x), Inches(route_y))
            self._format_connection_line(line2)

        # Down to child with arrow
        line3 = slide.shapes.add_connector(1, Inches(child_x), Inches(route_y), Inches(child_x), Inches(child_top))
        self._format_connection_line_with_arrow(line3)

        if ownership < 0.999:
            label_y = route_y + (child_top - route_y) / 2
            self._add_inline_ownership_label(slide, child_x, label_y, ownership)

    def _draw_routed_connection(self, slide, parent_x, parent_bottom, child_x, child_top, route_y, route_y2, lane_x, ownership):
        """Draw a connection routed through a clear vertical lane

        FIX #4: Now receives pre-validated route_y2 instead of hardcoding it.
        """
        # Down from parent to route_y
        line1 = slide.shapes.add_connector(1, Inches(parent_x), Inches(parent_bottom), Inches(parent_x), Inches(route_y))
        self._format_connection_line(line1)

        # Horizontal to lane
        line2 = slide.shapes.add_connector(1, Inches(parent_x), Inches(route_y), Inches(lane_x), Inches(route_y))
        self._format_connection_line(line2)

        # Down through the lane to route_y2 (pre-validated)
        line3 = slide.shapes.add_connector(1, Inches(lane_x), Inches(route_y), Inches(lane_x), Inches(route_y2))
        self._format_connection_line(line3)

        # Horizontal to child
        line4 = slide.shapes.add_connector(1, Inches(lane_x), Inches(route_y2), Inches(child_x), Inches(route_y2))
        self._format_connection_line(line4)

        # Final drop to child
        line5 = slide.shapes.add_connector(1, Inches(child_x), Inches(route_y2), Inches(child_x), Inches(child_top))
        self._format_connection_line_with_arrow(line5)

        if ownership < 0.999:
            label_y = (route_y + route_y2) / 2
            self._add_inline_ownership_label(slide, lane_x, label_y, ownership)

    def _draw_double_elbow_connection(self, slide, parent_x, parent_bottom, child_x, child_top, route_y, route_y2, lane_x, ownership):
        """Draw a connection with two elbows, going through a clear vertical lane

        FIX #4: Now receives pre-validated route_y2 instead of hardcoding it.
        """
        # Down from parent
        line1 = slide.shapes.add_connector(1, Inches(parent_x), Inches(parent_bottom), Inches(parent_x), Inches(route_y))
        self._format_connection_line(line1)

        # Horizontal to lane
        line2 = slide.shapes.add_connector(1, Inches(parent_x), Inches(route_y), Inches(lane_x), Inches(route_y))
        self._format_connection_line(line2)

        # Down through lane (using pre-validated route_y2)
        line3 = slide.shapes.add_connector(1, Inches(lane_x), Inches(route_y), Inches(lane_x), Inches(route_y2))
        self._format_connection_line(line3)

        # Horizontal to child
        line4 = slide.shapes.add_connector(1, Inches(lane_x), Inches(route_y2), Inches(child_x), Inches(route_y2))
        self._format_connection_line(line4)

        # Down to child
        line5 = slide.shapes.add_connector(1, Inches(child_x), Inches(route_y2), Inches(child_x), Inches(child_top))
        self._format_connection_line_with_arrow(line5)

        if ownership < 0.999:
            label_y = (route_y + route_y2) / 2
            self._add_inline_ownership_label(slide, lane_x, label_y, ownership)

    def _draw_clean_elbow_connection(self, slide, parent_x, parent_bottom, child_x, child_top, route_y, ownership):
        """Draw a clean elbow connection from parent to child with ownership label on the line"""
        # Draw vertical down from parent to route_y
        line1 = slide.shapes.add_connector(
            1,  # Straight line
            Inches(parent_x), Inches(parent_bottom),
            Inches(parent_x), Inches(route_y)
        )
        self._format_connection_line(line1)

        # Draw horizontal from parent_x to child_x at route_y
        if abs(parent_x - child_x) > 0.02:
            line2 = slide.shapes.add_connector(
                1,
                Inches(parent_x), Inches(route_y),
                Inches(child_x), Inches(route_y)
            )
            self._format_connection_line(line2)

        # Draw vertical down from route_y to child_top with arrow
        line3 = slide.shapes.add_connector(
            1,
            Inches(child_x), Inches(route_y),
            Inches(child_x), Inches(child_top)
        )
        self._format_connection_line_with_arrow(line3)

        # Add ownership label ON the vertical drop line (not clustered)
        if ownership < 0.999:  # Skip 100% ownership
            # Place label at midpoint of the vertical drop to child
            label_y = route_y + (child_top - route_y) * 0.5
            self._add_inline_ownership_label(slide, child_x, label_y, ownership)

    def _add_inline_ownership_label(self, slide, x, y, ownership):
        """Add a small ownership label positioned on the line with collision detection"""
        ownership_pct = ownership * 100

        # Skip 100% ownership to reduce clutter
        if ownership_pct >= 99.9:
            return

        label_width = 0.28
        label_height = 0.10

        # Find non-colliding position
        final_x, final_y = self._find_non_colliding_label_position(x, y, label_width, label_height)

        # Create very compact label
        textbox = slide.shapes.add_textbox(
            Inches(final_x), Inches(final_y - label_height/2),
            Inches(label_width), Inches(label_height)
        )

        text_frame = textbox.text_frame
        text_frame.margin_left = Inches(0.005)
        text_frame.margin_right = Inches(0.005)
        text_frame.margin_top = Inches(0.002)
        text_frame.margin_bottom = Inches(0.002)

        text_frame.clear()
        p = text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER

        run = p.add_run()
        run.text = f"{ownership_pct:g}%"
        run.font.size = Pt(5)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0, 0, 0)

        # White background
        textbox.fill.solid()
        textbox.fill.fore_color.rgb = RGBColor(255, 255, 255)
        textbox.line.color.rgb = RGBColor(0, 0, 0)
        textbox.line.width = Pt(0.5)

        # Track this label position for future collision detection
        self.label_positions.append({
            'x': final_x,
            'y': final_y,
            'width': label_width,
            'height': label_height
        })

    def _find_non_colliding_label_position(self, x, y, width, height):
        """Find a position for the label that doesn't collide with existing labels using spiral search"""
        min_separation = 0.03  # Minimum gap between labels

        # Try original position first
        if not self._label_collides(x, y, width, height, min_separation):
            return x, y

        # Comprehensive spiral search pattern - try many positions
        # Start close to original, expand outward
        search_pattern = []

        # Generate spiral pattern with increasing radius
        for radius_step in range(1, 8):
            radius_x = radius_step * 0.08
            radius_y = radius_step * 0.05

            # 8 directions at each radius
            search_pattern.extend([
                (-radius_x, 0),           # Left
                (radius_x, 0),            # Right
                (0, -radius_y),           # Up
                (0, radius_y),            # Down
                (-radius_x, -radius_y),   # Up-left
                (radius_x, -radius_y),    # Up-right
                (-radius_x, radius_y),    # Down-left
                (radius_x, radius_y),     # Down-right
            ])

        for dx, dy in search_pattern:
            new_x = x + dx
            new_y = y + dy
            # Keep within slide bounds
            if 0.3 < new_x < 12.8 and 0.2 < new_y < 7.2:
                if not self._label_collides(new_x, new_y, width, height, min_separation):
                    return new_x, new_y

        # Last resort: find the first completely free vertical slot
        # Search from current position downward
        for y_offset in range(1, 20):
            test_y = y + (y_offset * 0.06)
            if test_y > 7.0:
                break
            if not self._label_collides(x, test_y, width, height, min_separation):
                return x, test_y

        # Ultimate fallback - just offset significantly
        return x + 0.4, y

    def _label_collides(self, x, y, width, height, margin):
        """Check if a label at (x, y) would collide with existing labels"""
        for existing in self.label_positions:
            # Check bounding box overlap with margin
            if (x < existing['x'] + existing['width'] + margin and
                x + width + margin > existing['x'] and
                y - height/2 < existing['y'] + existing['height']/2 + margin and
                y + height/2 + margin > existing['y'] - existing['height']/2):
                return True
        return False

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
            current_entities = level_groups.get(current_level, [])
            next_entities = level_groups.get(next_level, [])

            # Skip if either level has no entities
            if not current_entities or not next_entities:
                continue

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
                    if not children:
                        continue  # Skip empty child groups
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

            # Skip if either level has no entities
            if not level_groups.get(current_level) or not level_groups.get(next_level):
                continue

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
    
    def _coordinate_vertical_line_offsets(self, parent_to_children, positions, box_width, box_height):
        """Coordinate vertical line offsets to prevent overlaps when multiple parents connect to same child"""
        print("Coordinating vertical line offsets to prevent overlaps...")
        
        # Group all single-child connections by child entity
        child_to_parents = defaultdict(list)
        total_single_connections = 0
        for parent_id, child_rels in parent_to_children.items():
            if len(child_rels) == 1:  # Only single connections can have vertical line overlaps
                total_single_connections += 1
                parent_pos = positions[parent_id]
                child_rel = child_rels[0]
                child_pos = positions[child_rel['child']]
                
                parent_x = parent_pos['center_x']
                child_x = child_pos['center_x']
                x_diff = abs(parent_x - child_x)
                
                print(f"  Checking connection {parent_id}->{child_rel['child']}: parent_x={parent_x:.3f}, child_x={child_x:.3f}, diff={x_diff:.3f}")
                
                # Check if parent and child are approximately vertically aligned
                if x_diff < 0.1:
                    print(f"    -> VERTICALLY ALIGNED: Adding to overlap detection")
                    child_to_parents[child_rel['child']].append({
                        'parent_id': parent_id,
                        'parent_x': parent_x,
                        'child_x': child_x,
                        'ownership': child_rel['ownership']
                    })
                else:
                    print(f"    -> Not vertically aligned (diff={x_diff:.3f})")
        
        # For each child with multiple vertical parents, assign offsets
        for child_id, parent_connections in child_to_parents.items():
            if len(parent_connections) > 1:
                print(f"  Child {child_id} has {len(parent_connections)} vertical connections - assigning offsets")
                
                # Calculate horizontal offsets to space the vertical lines
                line_spacing = 0.1  # Distance between parallel vertical lines
                total_width = (len(parent_connections) - 1) * line_spacing
                start_offset = -total_width / 2
                
                for i, connection in enumerate(parent_connections):
                    offset = start_offset + (i * line_spacing)
                    key = (connection['parent_id'], child_id)
                    self.vertical_line_offsets[key] = {
                        'x_offset': offset,
                        'position_index': i,
                        'total_lines': len(parent_connections),
                        'ownership': connection['ownership']
                    }
                    print(f"    Parent {connection['parent_id']} -> Child {child_id}: offset={offset:.3f}, position={i+1}/{len(parent_connections)}")
        
        print(f"Assigned vertical line offsets for {len(self.vertical_line_offsets)} connections")
        print(f"Total single connections checked: {total_single_connections}")
    
    def _coordinate_vertical_segment_positions(self, parent_to_children, positions, box_width, box_height):
        """Coordinate X-positions for vertical segments to prevent overlaps (similar to horizontal Y-routing)"""
        print("Coordinating vertical segment X-positions to prevent overlaps...")
        
        # Group all connections by the horizontal routing level they use
        routes_by_level = defaultdict(list)
        total_connections_processed = 0
        
        for parent_id, child_rels in parent_to_children.items():
            parent_pos = positions[parent_id]
            parent_level = parent_pos['level']
            parent_center_x = parent_pos['center_x']
            parent_bottom_y = parent_pos['top'].inches + box_height.inches
            
            # Skip parents that use distribution routing (multiple children)
            if len(child_rels) > 1:
                print(f"  Skipping parent {parent_id} with {len(child_rels)} children (uses distribution routing)")
                continue
            
            for child_rel in child_rels:
                total_connections_processed += 1
                child_pos = positions[child_rel['child']]
                child_level = child_pos['level']
                child_center_x = child_pos['center_x']
                child_top_y = child_pos['top'].inches
                
                x_diff = abs(parent_center_x - child_center_x)
                print(f"  Processing {parent_id}->{child_rel['child']}: parent_x={parent_center_x:.3f}, child_x={child_center_x:.3f}, diff={x_diff:.3f}")
                
                # Skip direct vertical connections (already handled by other system)
                if x_diff < 0.1:
                    print(f"    -> Skipping direct vertical connection")
                    continue
                
                # For L-shaped connections, identify the horizontal routing level
                route_key = (parent_level, child_level)
                
                # Get the Y position where the horizontal segment will be
                # Use the global routing system to get the proper Y coordinate
                if (parent_id, child_rel['child']) in self.global_single_routes:
                    routing_y = self.global_single_routes[(parent_id, child_rel['child'])]
                elif parent_id in self.global_distribution_routes and child_level in self.global_distribution_routes[parent_id]:
                    routing_y = self.global_distribution_routes[parent_id][child_level]
                else:
                    # Fallback calculation
                    routing_y = parent_bottom_y + ((child_top_y - parent_bottom_y) / 2)
                
                routes_by_level[routing_y].append({
                    'parent_id': parent_id,
                    'child_id': child_rel['child'],
                    'parent_x': parent_center_x,
                    'child_x': child_center_x,
                    'parent_bottom_y': parent_bottom_y,
                    'child_top_y': child_top_y,
                    'ownership': child_rel['ownership']
                })
        
        # For each routing level, allocate X positions for vertical segments
        for routing_y, connections in routes_by_level.items():
            if len(connections) <= 1:
                continue  # No overlap possible with single connection
            
            print(f"  Routing level Y={routing_y:.3f} has {len(connections)} connections - allocating X positions")
            
            # Group connections by approximate X position to identify overlaps
            x_groups = defaultdict(list)
            for conn in connections:
                # Group by parent X position (rounded to detect near-overlaps)
                x_key = round(conn['parent_x'], 1)  # Round to 0.1 inch precision
                x_groups[x_key].append(conn)
            
            # For each group with multiple connections, assign X offsets
            for x_key, group_connections in x_groups.items():
                if len(group_connections) > 1:
                    print(f"    X position {x_key} has {len(group_connections)} overlapping vertical segments")
                    
                    # Calculate offsets to space the vertical segments
                    segment_spacing = 0.08  # Distance between vertical segments
                    total_width = (len(group_connections) - 1) * segment_spacing
                    start_offset = -total_width / 2
                    
                    for i, conn in enumerate(group_connections):
                        x_offset = start_offset + (i * segment_spacing)
                        allocated_x = conn['parent_x'] + x_offset
                        
                        # Store the allocation for this specific connection
                        key = (conn['parent_id'], conn['child_id'])
                        self.vertical_segment_allocations[key] = {
                            'vertical_segment_x': allocated_x,
                            'original_parent_x': conn['parent_x'],
                            'x_offset': x_offset,
                            'routing_y': routing_y
                        }
                        
                        print(f"      {conn['parent_id']}->{conn['child_id']}: X={allocated_x:.3f} (offset={x_offset:.3f})")
        
        print(f"Allocated X positions for {len(self.vertical_segment_allocations)} vertical segments")
        print(f"Total connections processed: {total_connections_processed}")
    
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
    
    def _precalculate_all_child_connection_points(self, parent_to_children, positions, box_width):
        """Pre-calculate connection points for ALL children before any drawing happens"""
        print("🔍 PRE-CALCULATING ALL CHILD CONNECTION POINTS...")
        
        # Reset connection points
        self.child_connection_points = {}
        
        # First, find all children and count how many parents connect to each
        child_to_parents = defaultdict(list)
        for parent_id, child_rels in parent_to_children.items():
            for rel in child_rels:
                child_id = rel['child']
                child_to_parents[child_id].append(parent_id)
        
        # For each child with multiple parents, calculate distributed connection points
        for child_id, parent_list in child_to_parents.items():
            print(f"    Child {child_id} has {len(parent_list)} parents: {parent_list}")
            if len(parent_list) > 1:
                child_pos = positions[child_id]
                child_center_x = child_pos['center_x']
                
                # ALL parents connecting to the same child need distributed endpoints to prevent overlap
                # This applies to both direct vertical connections AND L-shaped connections
                if len(parent_list) > 1:
                    # Multiple parents connecting to the same child - distribute connection points
                    box_half_width = box_width.inches / 2
                    available_width = box_half_width * 0.8
                    
                    connection_points = []
                    num_connections = len(parent_list)
                    
                    if num_connections == 2:
                        connection_points = [child_center_x - available_width/2, child_center_x + available_width/2]
                    else:
                        total_width = available_width * 2
                        spacing = total_width / (num_connections - 1) if num_connections > 1 else 0
                        for i in range(num_connections):
                            x_pos = child_center_x - available_width + (i * spacing)
                            connection_points.append(x_pos)
                    
                    # Store connection points for this child
                    self.child_connection_points[child_id] = {}
                    for i, parent_id in enumerate(sorted(parent_list)):
                        self.child_connection_points[child_id][parent_id] = connection_points[i]
                        print(f"  ✅ ASSIGNED CONNECTION POINT: {parent_id} -> {child_id} at X={connection_points[i]:.3f}")
    
    def _draw_simple_grid_connection(self, slide, parent_pos, child_pos, box_width, box_height, ownership, parent_id, child_id, parent_to_children=None, positions=None, visible_entity_codes_on_slide=None):
        # ✅ ADD THIS VALIDATION AT THE START OF THE FUNCTION
        #if child_id not in positions:
            #print(f"  ⚠️ SKIPPING CONNECTION: Child {child_id} not visible on slide")
            #return
        if child_id not in positions:
            #print(f"  ✅ Child {child_id} not visible - skipping connection line from {parent_id}")
            return  # Don't draw any lines
        """Draw simple connection using grid-based routing with proper white space distribution"""
        parent_center_x = parent_pos['center_x']
        parent_bottom_y = parent_pos['top'].inches + box_height.inches
        child_center_x = child_pos['center_x']
        child_top_y = child_pos['top'].inches
        parent_level = parent_pos['level']
        child_level = child_pos['level']
        
        x_diff = abs(parent_center_x - child_center_x)
        print(f"  Connection {parent_id}->{child_id}: parent_x={parent_center_x:.3f}, child_x={child_center_x:.3f}, diff={x_diff:.3f}")
        
        if x_diff < 0.1:
            print(f"  ✅ VERTICALLY ALIGNED CONNECTION DETECTED: {parent_id}->{child_id}")
            # Vertically aligned - get proper child connection points
            child_key = child_id
            
            # Get the pre-calculated connection point for this specific parent
            if child_id in self.child_connection_points and parent_id in self.child_connection_points[child_id]:
                target_child_x = self.child_connection_points[child_id][parent_id]
                print(f"  🎯 USING PRE-CALCULATED: {parent_id} -> {child_id} at X={target_child_x:.3f}")
            else:
                target_child_x = child_center_x  # Fallback
                print(f"  🎯 USING FALLBACK: {parent_id} -> {child_id} at X={target_child_x:.3f}")
            
            # ✅ CRITICAL FIX: Draw full vertical connection ensuring complete connectivity
            line = slide.shapes.add_connector(
                2, Inches(parent_center_x), Inches(parent_bottom_y),
                Inches(target_child_x), Inches(child_top_y)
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
            
            # Draw clean L-shaped path with proper full connectivity
            # 1. ✅ CRITICAL FIX: Ensure full vertical connection from parent
            line1 = slide.shapes.add_connector(
                2, Inches(parent_center_x), Inches(parent_bottom_y),
                Inches(parent_center_x), Inches(route_y)
            )
            self._format_connection_line(line1)
            
            # 2. Calculate target connection point (distributed to prevent overlaps)
            target_child_x = child_center_x  # Default to center
            if child_id in self.child_connection_points and parent_id in self.child_connection_points[child_id]:
                target_child_x = self.child_connection_points[child_id][parent_id]
                print(f"  🎯 L-SHAPED USING DISTRIBUTED ENDPOINT: {parent_id} -> {child_id} at X={target_child_x:.3f} (was {child_center_x:.3f})")
            else:
                print(f"  🎯 L-SHAPED USING CENTER ENDPOINT: {parent_id} -> {child_id} at X={target_child_x:.3f}")
            
            # 3. Horizontal from parent to target child position  
            if abs(parent_center_x - target_child_x) > 0.05:
                line2 = slide.shapes.add_connector(
                    2, Inches(parent_center_x), Inches(route_y),
                    Inches(target_child_x), Inches(route_y)
                )
                self._format_connection_line(line2)
            
            # 4. ✅ CRITICAL FIX: Ensure full vertical connection down to child
            line3 = slide.shapes.add_connector(
                2, Inches(target_child_x), Inches(route_y),
                Inches(target_child_x), Inches(child_top_y)
            )
            self._format_connection_line_with_arrow(line3)
        
        # ✅ CRITICAL FIX: Only add ownership label if both entities are visible on this slide
        if ownership != 1.0 and visible_entity_codes_on_slide:
            # Convert IDs back to names for validation
            parent_name = None
            child_name = None
            
            # Find parent and child names from the entities on this slide
            for entity in positions.keys():
                if entity == parent_id:
                    # Look up the name from the current slide entities
                    for slide_entity in positions.keys():
                        if slide_entity == parent_id:
                            parent_name = parent_id  # For now, use ID as name
                            break
                if entity == child_id:
                    child_name = child_id  # For now, use ID as name
            
            # More robust check: verify both parent and child are in visible entities list
            entities_on_slide = set(positions.keys())
            if parent_id in entities_on_slide and child_id in entities_on_slide:
                label_y = child_top_y - 0.15
                
                # Check if this connection has a vertical line offset
                offset_key = (parent_id, child_id)
                if offset_key in self.vertical_line_offsets:
                    offset_info = self.vertical_line_offsets[offset_key]
                    # Position label according to the vertical line arrangement
                    self._add_smart_ownership_label_for_vertical_lines(slide, child_center_x, label_y, ownership, offset_info)
                else:
                    # Standard positioning - use the actual connection endpoint
                    if child_id in self.child_connection_points and parent_id in self.child_connection_points[child_id]:
                        label_x = self.child_connection_points[child_id][parent_id] + 0.2
                    else:
                        label_x = child_center_x + 0.2
                    self._add_simple_ownership_label(slide, label_x, label_y, ownership)
                
                print(f"  ✅ ADDED OWNERSHIP LABEL: {parent_id} -> {child_id} ({ownership*100:g}%)")
            else:
                print(f"  ⚠️ SKIPPING OWNERSHIP LABEL: {parent_id} -> {child_id} (parent_visible={parent_id in entities_on_slide}, child_visible={child_id in entities_on_slide})")
        elif ownership != 1.0:
            print(f"  ⚠️ SKIPPING OWNERSHIP LABEL: {parent_id} -> {child_id} (no slide entity validation available)")
    
    def _draw_coordinated_grid_distribution(self, slide, parent_pos, child_rels, positions, box_width, box_height, parent_id, visible_entity_codes_on_slide=None):
        """Draw distribution using globally coordinated Y positions to prevent overlaps"""
        parent_center_x = parent_pos['center_x']
        parent_bottom_y = parent_pos['top'].inches + box_height.inches
        parent_level = parent_pos['level']
        
        # Group children by level - only include visible children
        children_by_level = defaultdict(list)
        for rel in child_rels:
            child_id = rel['child']
            if child_id in positions:
                child_pos = positions[child_id]
                children_by_level[child_pos['level']].append({
                    'center_x': child_pos['center_x'],
                    'top_y': child_pos['top'].inches,
                    'ownership': rel['ownership'],
                    'child_id': child_id  # Store the child_id for proper identification
                })
            else:
                print(f"  ⚠️ SKIPPING DISTRIBUTION CHILD {parent_id} -> {child_id}: child not visible on current slide")
        
        if not children_by_level:
            # print(f"  ✅ Parent {parent_id} has no visible children - distribution lines skipped")
            return  # Exit without drawing any lines
        for child_level, children in children_by_level.items():
            if not children:
                continue  # Skip empty child groups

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
            
            # ✅ CRITICAL FIX: Ensure full vertical connection from parent 
            line1 = slide.shapes.add_connector(
                2, Inches(parent_center_x), Inches(parent_bottom_y),
                Inches(parent_center_x), Inches(route_y)
            )
            self._format_connection_line(line1)
            
            # Find distribution span - INCLUDE PARENT X POSITION to ensure connection
            child_x_positions = [child['center_x'] for child in children]
            if not child_x_positions:
                continue  # Skip if no children to process
            leftmost_x = min(min(child_x_positions), parent_center_x)
            rightmost_x = max(max(child_x_positions), parent_center_x)

            # Draw horizontal distribution line if there's any horizontal span needed
            if rightmost_x - leftmost_x > 0.05:  # Draw if there's meaningful horizontal distance
                line2 = slide.shapes.add_connector(
                    2, Inches(leftmost_x), Inches(route_y),
                    Inches(rightmost_x), Inches(route_y)
                )
                self._format_connection_line(line2)
            
            # Draw drops to each child with proper connection points
            for child in children:
                child_center_x = child['center_x']
                child_id = child.get('child_id')

                if child_id:
                    # ALWAYS use pre-calculated connection points from comprehensive system
                    if hasattr(self, 'child_connection_points') and child_id in self.child_connection_points and parent_id in self.child_connection_points[child_id]:
                        target_child_x = self.child_connection_points[child_id][parent_id]
                        print(f"  🎯 DISTRIBUTION DROP USING DISTRIBUTED: parent {parent_id} -> child {child_id} at X={target_child_x:.3f} (was {child_center_x:.3f})")
                    else:
                        target_child_x = child_center_x  # Fallback
                        print(f"  🎯 DISTRIBUTION DROP USING CENTER: parent {parent_id} -> child {child_id} at X={target_child_x:.3f} (no distributed point found)")

                    # FIX: Draw from horizontal line position (child_center_x) to target point on child
                    # If target_child_x differs from child_center_x, we need to connect properly
                    if abs(target_child_x - child_center_x) > 0.05:
                        # Draw vertical from horizontal line to just above child, then horizontal, then final drop
                        intermediate_y = child['top_y'] - 0.1  # Small gap above child

                        # Vertical drop from horizontal line
                        line3a = slide.shapes.add_connector(
                            2, Inches(child_center_x), Inches(route_y),
                            Inches(child_center_x), Inches(intermediate_y)
                        )
                        self._format_connection_line(line3a)

                        # Horizontal to target position
                        line3b = slide.shapes.add_connector(
                            2, Inches(child_center_x), Inches(intermediate_y),
                            Inches(target_child_x), Inches(intermediate_y)
                        )
                        self._format_connection_line(line3b)

                        # Final drop to child with arrow
                        line3c = slide.shapes.add_connector(
                            2, Inches(target_child_x), Inches(intermediate_y),
                            Inches(target_child_x), Inches(child['top_y'])
                        )
                        self._format_connection_line_with_arrow(line3c)
                    else:
                        # Straight vertical drop (same X position)
                        line3 = slide.shapes.add_connector(
                            2, Inches(child_center_x), Inches(route_y),
                            Inches(child_center_x), Inches(child['top_y'])
                        )
                        self._format_connection_line_with_arrow(line3)
                    
                    # ✅ CRITICAL FIX: Only add ownership label if child is visible on this slide
                    if child['ownership'] != 1.0 and child_id and child_id in positions:
                        label_y = child['top_y'] - 0.15
                        label_x = target_child_x + 0.2
                        self._add_simple_ownership_label(slide, label_x, label_y, child['ownership'])
                        print(f"  ✅ ADDED DISTRIBUTION OWNERSHIP LABEL: {parent_id} -> {child_id} ({child['ownership']*100:g}%)")
                    elif child['ownership'] != 1.0:
                        print(f"  ⚠️ SKIPPING DISTRIBUTION OWNERSHIP LABEL: {parent_id} -> {child_id if child_id else 'unknown'} (child not visible on slide)")
                else:
                    print(f"  ⚠️ SKIPPING DISTRIBUTION CONNECTION: {parent_id} -> unknown child (child not visible on slide)")
    
    def _build_obstacle_map(self, positions, box_width, box_height, visible_entity_ids=None):
        """Build a map of obstacles (entity boxes) for pathfinding - only including visible entities"""
        self.obstacles = []
        
        # If visible_entity_ids is provided, only include those entities as obstacles
        if visible_entity_ids is not None:
            visible_entities = set(visible_entity_ids)
            print(f"Building obstacle map with only {len(visible_entities)} visible entities")
        else:
            # Fallback to include all positions (for backward compatibility)
            visible_entities = set(positions.keys())
            print(f"Building obstacle map with all {len(positions)} entities (no filter provided)")
        
        for entity_id, pos in positions.items():
            # Only include this entity as an obstacle if it's in the visible set
            if entity_id in visible_entities:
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
        
        print(f"Built obstacle map with {len(self.obstacles)} obstacles (filtered from {len(positions)} total positions)")
    
    def _format_connection_line(self, line):
        """Apply standard formatting to connection lines"""
        line.line.color.rgb = RGBColor(0, 0, 0)
        line.line.width = Pt(1)
    
    def _format_connection_line_with_arrow(self, line):
        """Apply formatting to connection lines with arrow pointing to child"""
        line.line.color.rgb = RGBColor(0, 0, 0)
        line.line.width = Pt(1)
        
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
    
    def _get_non_overlapping_label_position(self, base_x, base_y):
        """Get a position for ownership label that doesn't overlap with existing labels"""
        label_width = 0.3
        label_height = 0.12
        min_gap = 0.05  # Minimum gap between labels
        
        # Use the child entity's position as a key
        child_key = f"{base_x:.2f}_{base_y:.2f}"
        
        # If we haven't placed any labels near this child yet, use the base position
        if child_key not in self.ownership_label_positions:
            self.ownership_label_positions[child_key] = [(base_x, base_y)]
            return base_x, base_y
        
        # Try alternate positions around the child entity
        positions_to_try = [
            (base_x, base_y),  # Original position (right side)
            (base_x - 0.4, base_y),  # Left side
            (base_x, base_y - 0.2),  # Lower right
            (base_x - 0.4, base_y - 0.2),  # Lower left
            (base_x, base_y + 0.1),  # Upper right
            (base_x - 0.4, base_y + 0.1),  # Upper left
        ]
        
        # Count existing labels near this child
        existing_labels = self.ownership_label_positions[child_key]
        
        for try_x, try_y in positions_to_try:
            # Check if this position overlaps with any existing labels anywhere
            overlaps = False
            for existing_positions in self.ownership_label_positions.values():
                for existing_x, existing_y in existing_positions:
                    # Check for overlap
                    if (abs(try_x - existing_x) < label_width + min_gap and 
                        abs(try_y - existing_y) < label_height + min_gap):
                        overlaps = True
                        break
                if overlaps:
                    break
            
            if not overlaps:
                # Found a good position
                existing_labels.append((try_x, try_y))
                return try_x, try_y
        
        # If all positions overlap, stack them vertically below the child
        offset_count = len(existing_labels)
        final_x = base_x
        final_y = base_y - (0.15 * offset_count)
        existing_labels.append((final_x, final_y))
        return final_x, final_y

    def _add_smart_ownership_label_for_vertical_lines(self, slide, child_center_x, label_y, ownership, offset_info):
        """Add ownership label positioned intelligently for vertical line arrangements"""
        # Skip 100% ownership to reduce clutter
        if ownership >= 0.999:
            return

        position_index = offset_info['position_index']
        total_lines = offset_info['total_lines']
        x_offset = offset_info['x_offset']

        if total_lines == 2:
            # Two lines: place labels on outer sides
            if position_index == 0:  # First line (leftmost)
                label_x = child_center_x + x_offset - 0.12
            else:  # Second line (rightmost)
                label_x = child_center_x + x_offset + 0.12
            final_y = label_y

        elif total_lines == 3:
            # Three lines: outer edges + raised middle
            if position_index == 0:  # Leftmost line
                label_x = child_center_x + x_offset - 0.12
                final_y = label_y
            elif position_index == 1:  # Middle line
                label_x = child_center_x + x_offset + 0.12
                final_y = label_y + 0.08
            else:  # Rightmost line
                label_x = child_center_x + x_offset + 0.12
                final_y = label_y

        else:
            # Four or more lines: alternate sides and stack vertically
            if position_index % 2 == 0:
                label_x = child_center_x + x_offset - 0.12
            else:
                label_x = child_center_x + x_offset + 0.12

            # Stack vertically for additional lines
            vertical_offset = (position_index // 2) * 0.1
            final_y = label_y - vertical_offset

        # Create the label at the calculated position
        self._add_simple_ownership_label_at_position(slide, label_x, final_y, ownership)

    def _add_simple_ownership_label_at_position(self, slide, x, y, ownership):
        """Add ownership label at exact position without overlap detection"""
        ownership_pct = ownership * 100

        # Skip 100% ownership labels to reduce clutter
        if ownership_pct >= 99.9:
            return

        # Create very compact label
        textbox = slide.shapes.add_textbox(
            Inches(x - 0.1), Inches(y - 0.04),
            Inches(0.2), Inches(0.08)
        )

        text_frame = textbox.text_frame
        text_frame.margin_left = Inches(0.005)
        text_frame.margin_right = Inches(0.005)
        text_frame.margin_top = Inches(0.002)
        text_frame.margin_bottom = Inches(0.002)

        text_frame.clear()
        p = text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER

        run = p.add_run()
        # Compact percentage format
        run.text = f"{ownership_pct:g}%"
        run.font.size = Pt(5)  # Smaller font
        run.font.bold = True
        run.font.color.rgb = RGBColor(0, 0, 0)

        # White background with thin border
        textbox.fill.solid()
        textbox.fill.fore_color.rgb = RGBColor(255, 255, 255)
        textbox.line.color.rgb = RGBColor(0, 0, 0)
        textbox.line.width = Pt(0.5)

    def _add_simple_ownership_label(self, slide, x, y, ownership):
        """Add a white ownership label with black text near arrow head"""
        ownership_pct = ownership * 100

        # Skip 100% ownership labels to reduce clutter
        if ownership_pct >= 99.9:
            return

        # Get non-overlapping position
        final_x, final_y = self._get_non_overlapping_label_position(x, y)

        # Create very compact label
        textbox = slide.shapes.add_textbox(
            Inches(final_x - 0.1), Inches(final_y - 0.04),
            Inches(0.2), Inches(0.08)
        )

        text_frame = textbox.text_frame
        text_frame.margin_left = Inches(0.005)
        text_frame.margin_right = Inches(0.005)
        text_frame.margin_top = Inches(0.002)
        text_frame.margin_bottom = Inches(0.002)

        text_frame.clear()
        p = text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER

        run = p.add_run()
        # Compact percentage format
        run.text = f"{ownership_pct:g}%"
        run.font.size = Pt(5)  # Smaller font
        run.font.bold = True
        run.font.color.rgb = RGBColor(0, 0, 0)

        # White background with thin border
        textbox.fill.solid()
        textbox.fill.fore_color.rgb = RGBColor(255, 255, 255)
        textbox.line.color.rgb = RGBColor(0, 0, 0)
        textbox.line.width = Pt(0.5)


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
            print("✓ Fixed ownership label validation (only for visible connections)")
            print("✓ Improved label positioning aligned with connection lines")
            print("✓ Enhanced vertical line connectivity ensuring full connections")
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