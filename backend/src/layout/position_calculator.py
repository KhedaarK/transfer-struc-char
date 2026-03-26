"""Position calculator for entity layout."""

from typing import Dict, List, Any, Tuple
from collections import defaultdict

from ..domain.entities import TreeNode
from ..domain.value_objects import Position, BoxDimensions, Bounds, LayoutResult
from ..config.layout_config import LayoutConfiguration


class PositionCalculator:
    """
    Calculates positions for entities on a slide.

    Single Responsibility: Determine X,Y coordinates for each entity.
    """

    def __init__(self, config: LayoutConfiguration = None):
        """
        Initialize position calculator.

        Args:
            config: Layout configuration (uses defaults if None)
        """
        self.config = config or LayoutConfiguration()

    def calculate(
        self,
        entities: List[Dict[str, Any]],
        tree_nodes: Dict[str, TreeNode],
    ) -> LayoutResult:
        """
        Calculate positions for all entities.

        Args:
            entities: List of entity dictionaries
            tree_nodes: Dictionary of tree nodes with level assignments

        Returns:
            LayoutResult with positions and dimensions
        """
        # Group entities by their fractional level
        level_groups: Dict[float, List[Dict[str, Any]]] = defaultdict(list)
        for entity in entities:
            entity_code = entity.get("entity_code", entity.get("name", ""))
            if entity_code in tree_nodes:
                node = tree_nodes[entity_code]
                level_groups[node.final_level].append(entity)

        # Handle empty level_groups
        if not level_groups:
            return LayoutResult(
                positions={},
                box_dimensions=BoxDimensions(
                    width=self.config.min_box_width, height=self.config.min_box_height
                ),
                bounds=Bounds(0, 0, 0, 0),
                horizontal_gap=self.config.min_horizontal_gap,
                vertical_gap=self.config.min_vertical_gap,
            )

        # Calculate layout metrics
        total_levels = len(level_groups)
        max_entities_in_level = max(
            len(level_entities) for level_entities in level_groups.values()
        )

        # Adaptive sizing based on complexity
        box_width, box_height, h_gap = self._calculate_box_dimensions(
            max_entities_in_level
        )
        base_v_gap, fractional_v_gap = self._calculate_vertical_gaps(
            total_levels, level_groups, box_height
        )

        # Calculate positions
        positions: Dict[str, Position] = {}
        current_y = 0.3
        min_x, min_y = float("inf"), float("inf")
        max_x, max_y = float("-inf"), float("-inf")

        # Process levels in sorted order
        for level_num in sorted(level_groups.keys()):
            entities_in_level = level_groups[level_num]

            # Position entities in this level
            level_positions = self._position_entities_in_row(
                entities_in_level,
                tree_nodes,
                current_y,
                self.config.slide_usable_width,
                box_width,
                box_height,
                h_gap,
            )
            positions.update(level_positions)

            # Update bounds
            for pos in level_positions.values():
                min_x = min(min_x, pos.left)
                min_y = min(min_y, pos.top)
                max_x = max(max_x, pos.left + box_width)
                max_y = max(max_y, pos.top + box_height)

            # Calculate gap to next level
            if level_num == int(level_num):
                v_gap = base_v_gap
            else:
                v_gap = fractional_v_gap

            current_y += box_height + v_gap

        # Handle case where no entities were positioned
        if min_x == float("inf"):
            bounds = Bounds(0, 0, 0, 0)
        else:
            bounds = Bounds(min_x, min_y, max_x, max_y)

        return LayoutResult(
            positions=positions,
            box_dimensions=BoxDimensions(width=box_width, height=box_height),
            bounds=bounds,
            horizontal_gap=h_gap,
            vertical_gap=base_v_gap,
        )

    def _calculate_box_dimensions(
        self, max_entities_in_level: int
    ) -> Tuple[float, float, float]:
        """Calculate box width, height, and horizontal gap based on entity count."""
        if max_entities_in_level <= 3:
            return 1.4, 0.45, 0.4
        elif max_entities_in_level <= 6:
            return 1.1, 0.4, 0.3
        elif max_entities_in_level <= 10:
            return 0.9, 0.35, 0.2
        else:
            box_width = max(
                0.7, self.config.slide_usable_width / max_entities_in_level * 0.75
            )
            return box_width, 0.3, max(0.1, box_width * 0.15)

    def _calculate_vertical_gaps(
        self,
        total_levels: int,
        level_groups: Dict[float, List[Dict[str, Any]]],
        box_height: float,
    ) -> Tuple[float, float]:
        """Calculate vertical gaps between levels."""
        if total_levels <= 1:
            return 1.0, 0.5

        base_v_gap = 0.9
        fractional_v_gap = 0.5

        # Calculate total height needed
        whole_levels = len([level for level in level_groups.keys() if level == int(level)])
        fractional_levels = total_levels - whole_levels

        total_height_needed = whole_levels * (box_height + base_v_gap) + fractional_levels * (
            box_height + fractional_v_gap
        )

        if total_height_needed > self.config.slide_usable_height:
            scale_factor = self.config.slide_usable_height / total_height_needed * 0.95
            base_v_gap = max(0.4, base_v_gap * scale_factor)
            fractional_v_gap = max(0.25, fractional_v_gap * scale_factor)

        return base_v_gap, fractional_v_gap

    def _position_entities_in_row(
        self,
        entities_in_row: List[Dict[str, Any]],
        tree_nodes: Dict[str, TreeNode],
        y_pos: float,
        slide_width: float,
        box_width: float,
        box_height: float,
        h_gap: float,
    ) -> Dict[str, Position]:
        """Position entities in a single row with no overlaps."""
        positions: Dict[str, Position] = {}

        if not entities_in_row:
            return positions

        num_entities = len(entities_in_row)
        total_width = num_entities * box_width + (num_entities - 1) * h_gap

        # Center the row on the slide
        if total_width <= slide_width:
            start_x = 0.5 + (slide_width - total_width) / 2
            actual_gap = h_gap
        else:
            # Compress if necessary
            start_x = 0.5
            actual_gap = (slide_width - num_entities * box_width) / max(1, num_entities - 1)
            actual_gap = max(0.1, actual_gap)

        # Position each entity
        current_x = start_x
        for entity in entities_in_row:
            entity_code = entity.get("entity_code", entity.get("name", ""))
            entity_id = entity.get("id", entity_code)
            node = tree_nodes.get(entity_code)

            if not node:
                continue

            positions[entity_id] = Position(
                left=current_x,
                top=y_pos,
                center_x=current_x + box_width / 2,
                center_y=y_pos + box_height / 2,
                level=node.final_level,
            )

            # Store position in node for connection line calculations
            node.x_position = current_x + box_width / 2
            node.y_position = y_pos + box_height / 2

            current_x += box_width + actual_gap

        return positions
