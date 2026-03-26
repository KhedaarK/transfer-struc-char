"""Collapse calculator for hiding middle levels."""

from typing import Dict, List, Any, Optional, Set
from ..domain.entities import TreeNode


class CollapseCalculator:
    """
    Calculates which levels to collapse in large charts.

    Single Responsibility: Determine visible/hidden entities for collapsed view.
    """

    def __init__(self, top_levels: int = 3, bottom_levels: int = 3):
        """
        Initialize collapse calculator.

        Args:
            top_levels: Number of top levels to show
            bottom_levels: Number of bottom levels to show
        """
        self.top_levels = top_levels
        self.bottom_levels = bottom_levels

    def compute_collapsed_levels(
        self,
        entities: List[Dict[str, Any]],
        relationships: List[Dict[str, Any]],
        tree_nodes: Dict[str, TreeNode],
    ) -> Dict[str, Any]:
        """
        Determine which levels to show/hide when collapse is enabled.

        Args:
            entities: List of entity dictionaries
            relationships: List of relationships
            tree_nodes: Dictionary of tree nodes

        Returns:
            Dictionary with:
                - visible_entities: list of entities to show
                - hidden_entities: list of collapsed entities
                - collapsed_group_info: dict with label, count, level range
                - boundary_parent_codes: codes connecting to collapsed section
                - boundary_child_codes: codes connecting from collapsed section
        """
        if not entities:
            return self._empty_result()

        # Get unique integer levels
        levels = sorted(
            set(
                int(node.final_level)
                for node in tree_nodes.values()
                if node.final_level > 0
            )
        )

        # Need at least 7 levels to collapse
        min_levels_needed = self.top_levels + self.bottom_levels + 1
        if len(levels) <= min_levels_needed - 1:
            return self._no_collapse_result(entities)

        # Determine top, middle, and bottom levels
        top_levels_set = set(levels[: self.top_levels])
        bottom_levels_set = set(levels[-self.bottom_levels :])
        middle_levels_set = set(levels[self.top_levels : -self.bottom_levels])

        if not middle_levels_set:
            return self._no_collapse_result(entities)

        # Map entity code to tree node
        entity_code_to_node = self._build_entity_node_map(entities, tree_nodes)

        # Categorize entities
        visible_entities, hidden_entities = self._categorize_entities(
            entities, entity_code_to_node, top_levels_set, bottom_levels_set, middle_levels_set
        )

        # Find boundary connections
        boundary_parent_codes, boundary_child_codes = self._find_boundary_connections(
            relationships, visible_entities, hidden_entities
        )

        collapsed_group_info = {
            "label": "Enterprise Ownership",
            "entity_count": len(hidden_entities),
            "level_range": [min(middle_levels_set), max(middle_levels_set)],
        }

        return {
            "visible_entities": visible_entities,
            "hidden_entities": hidden_entities,
            "collapsed_group_info": collapsed_group_info,
            "boundary_parent_codes": boundary_parent_codes,
            "boundary_child_codes": boundary_child_codes,
        }

    def _empty_result(self) -> Dict[str, Any]:
        """Return empty collapse result."""
        return {
            "visible_entities": [],
            "hidden_entities": [],
            "collapsed_group_info": None,
            "boundary_parent_codes": [],
            "boundary_child_codes": [],
        }

    def _no_collapse_result(self, entities: List[Dict[str, Any]]) -> Dict[str, Any]:
        """Return result when no collapse is needed."""
        return {
            "visible_entities": entities,
            "hidden_entities": [],
            "collapsed_group_info": None,
            "boundary_parent_codes": [],
            "boundary_child_codes": [],
        }

    def _build_entity_node_map(
        self, entities: List[Dict[str, Any]], tree_nodes: Dict[str, TreeNode]
    ) -> Dict[str, TreeNode]:
        """Build mapping from entity code to tree node."""
        entity_code_to_node: Dict[str, TreeNode] = {}
        for entity in entities:
            code = entity.get("entity_code", entity.get("name", ""))
            if code in tree_nodes:
                entity_code_to_node[code] = tree_nodes[code]
        return entity_code_to_node

    def _categorize_entities(
        self,
        entities: List[Dict[str, Any]],
        entity_code_to_node: Dict[str, TreeNode],
        top_levels: Set[int],
        bottom_levels: Set[int],
        middle_levels: Set[int],
    ) -> tuple:
        """Categorize entities into visible and hidden."""
        visible_entities = []
        hidden_entities = []

        for entity in entities:
            code = entity.get("entity_code", entity.get("name", ""))
            node = entity_code_to_node.get(code)

            if not node:
                continue

            level = int(node.final_level)
            if level in top_levels or level in bottom_levels:
                visible_entities.append(entity)
            elif level in middle_levels:
                hidden_entities.append(entity)

        return visible_entities, hidden_entities

    def _find_boundary_connections(
        self,
        relationships: List[Dict[str, Any]],
        visible_entities: List[Dict[str, Any]],
        hidden_entities: List[Dict[str, Any]],
    ) -> tuple:
        """Find entities that connect to/from collapsed section."""
        visible_codes = set(
            e.get("entity_code", e.get("name", "")) for e in visible_entities
        )
        hidden_codes = set(
            e.get("entity_code", e.get("name", "")) for e in hidden_entities
        )

        boundary_parent_codes = []
        boundary_child_codes = []

        for rel in relationships:
            parent_in_visible = rel["parent"] in visible_codes
            parent_in_hidden = rel["parent"] in hidden_codes
            child_in_visible = rel["child"] in visible_codes
            child_in_hidden = rel["child"] in hidden_codes

            # Connection from visible to hidden (top to collapsed)
            if parent_in_visible and child_in_hidden:
                if rel["parent"] not in boundary_parent_codes:
                    boundary_parent_codes.append(rel["parent"])

            # Connection from hidden to visible (collapsed to bottom)
            if parent_in_hidden and child_in_visible:
                if rel["child"] not in boundary_child_codes:
                    boundary_child_codes.append(rel["child"])

        return boundary_parent_codes, boundary_child_codes
