"""Route planner for connection lines."""

from typing import Dict, List, Any, Tuple, Set
from collections import defaultdict

from ..domain.value_objects import Position, PlannedRoute


class RoutePlanner:
    """
    Plans routes for connection lines between entities.

    Single Responsibility: Determine path for each connection line.
    """

    def __init__(self, channel_spacing: float = 0.06, min_lane_separation: float = 0.18):
        """
        Initialize route planner.

        Args:
            channel_spacing: Minimum spacing between horizontal channels
            min_lane_separation: Minimum separation between vertical lanes
        """
        self.channel_spacing = channel_spacing
        self.min_lane_separation = min_lane_separation

        # Planning state
        self.planned_routes: Dict[Tuple[str, str], PlannedRoute] = {}
        self.global_channels: List[Dict[str, Any]] = []
        self.vertical_lane_usage: Dict[Tuple[float, float], List[float]] = defaultdict(list)

    def plan_routes(
        self,
        entities: List[Dict[str, Any]],
        relationships: List[Dict[str, Any]],
        positions: Dict[str, Position],
        box_width: float,
        box_height: float,
    ) -> Dict[Tuple[str, str], PlannedRoute]:
        """
        Plan routes for all connections.

        Args:
            entities: List of entity dictionaries
            relationships: List of ownership relationships
            positions: Dictionary of entity positions
            box_width: Width of entity boxes
            box_height: Height of entity boxes

        Returns:
            Dictionary mapping (parent_id, child_id) to PlannedRoute
        """
        # Reset planning state
        self.planned_routes = {}
        self.global_channels = []
        self.vertical_lane_usage = defaultdict(list)

        # Create entity_code to ID mapping
        entity_code_to_id = {
            entity.get("entity_code", entity.get("name", "")): entity.get(
                "id", entity.get("entity_code", entity.get("name", ""))
            )
            for entity in entities
        }
        visible_entity_codes = set(entity_code_to_id.keys())

        # Collect valid connections
        connections = self._collect_connections(
            relationships,
            visible_entity_codes,
            entity_code_to_id,
            positions,
            box_width,
            box_height,
        )

        if not connections:
            return self.planned_routes

        # Deduplicate connections
        connections = self._deduplicate_connections(connections)

        # Calculate connection offsets for multi-parent children
        self._calculate_connection_offsets(connections, box_width)

        # Build level info for collision detection
        levels = self._build_level_info(positions, box_width, box_height)
        sorted_levels = sorted(levels.keys())

        # Create global routing channels
        self.global_channels = self._create_channels(levels, sorted_levels, box_height)

        # Sort connections by complexity (longer connections first)
        connections.sort(
            key=lambda c: abs(c["child_level"] - c["parent_level"]), reverse=True
        )

        # Plan each connection
        for conn in connections:
            self._plan_single_route(conn, levels)

        return self.planned_routes

    def _collect_connections(
        self,
        relationships: List[Dict[str, Any]],
        visible_codes: Set[str],
        code_to_id: Dict[str, str],
        positions: Dict[str, Position],
        box_width: float,
        box_height: float,
    ) -> List[Dict[str, Any]]:
        """Collect all valid connections with position info."""
        connections = []

        for rel in relationships:
            parent_code, child_code = rel["parent"], rel["child"]

            if parent_code in visible_codes and child_code in visible_codes:
                parent_id = code_to_id.get(parent_code)
                child_id = code_to_id.get(child_code)

                if parent_id in positions and child_id in positions:
                    parent_pos = positions[parent_id]
                    child_pos = positions[child_id]

                    connections.append(
                        {
                            "parent_id": parent_id,
                            "child_id": child_id,
                            "parent_x": parent_pos.center_x,
                            "parent_bottom": parent_pos.top + box_height,
                            "parent_level": parent_pos.level,
                            "child_x": child_pos.center_x,
                            "child_top": child_pos.top,
                            "child_level": child_pos.level,
                            "ownership": rel["ownership"],
                        }
                    )

        return connections

    def _deduplicate_connections(
        self, connections: List[Dict[str, Any]]
    ) -> List[Dict[str, Any]]:
        """Remove duplicate connections."""
        seen: Set[Tuple[str, str]] = set()
        deduped = []

        for conn in connections:
            key = (conn["parent_id"], conn["child_id"])
            if key not in seen:
                seen.add(key)
                deduped.append(conn)

        return deduped

    def _calculate_connection_offsets(
        self, connections: List[Dict[str, Any]], box_width: float
    ) -> None:
        """Calculate target_x offsets for multi-parent children."""
        child_to_parents: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
        for conn in connections:
            child_to_parents[conn["child_id"]].append(conn)

        for child_id, parent_conns in child_to_parents.items():
            if len(parent_conns) > 1:
                # Multi-parent: spread connection points
                num = len(parent_conns)
                sorted_conns = sorted(parent_conns, key=lambda c: c["parent_x"])
                spread = box_width * 0.8

                for i, conn in enumerate(sorted_conns):
                    offset = (
                        (i - (num - 1) / 2) * (spread / max(1, num - 1))
                        if num > 1
                        else 0
                    )
                    conn["target_x"] = conn["child_x"] + offset
            else:
                parent_conns[0]["target_x"] = parent_conns[0]["child_x"]

    def _build_level_info(
        self, positions: Dict[str, Position], box_width: float, box_height: float
    ) -> Dict[float, List[Dict[str, float]]]:
        """Build level info for collision detection."""
        levels: Dict[float, List[Dict[str, float]]] = defaultdict(list)

        for entity_id, pos in positions.items():
            levels[pos.level].append(
                {
                    "left": pos.left,
                    "right": pos.left + box_width,
                    "top": pos.top,
                    "bottom": pos.top + box_height,
                    "center_x": pos.center_x,
                }
            )

        return levels

    def _create_channels(
        self,
        levels: Dict[float, List[Dict[str, float]]],
        sorted_levels: List[float],
        box_height: float,
    ) -> List[Dict[str, Any]]:
        """Create global horizontal routing channels."""
        channels = []

        for i in range(len(sorted_levels) - 1):
            level_above = sorted_levels[i]
            level_below = sorted_levels[i + 1]

            bottom_of_above = max(box["bottom"] for box in levels[level_above])
            top_of_below = min(box["top"] for box in levels[level_below])

            if top_of_below > bottom_of_above + 0.05:
                y_min = bottom_of_above + 0.02
                y_max = top_of_below - 0.02
                zone_height = y_max - y_min

                num_channels = max(1, int(zone_height / self.channel_spacing))
                for j in range(num_channels):
                    channel_y = y_min + (j + 0.5) * (zone_height / num_channels)
                    channels.append(
                        {
                            "y": channel_y,
                            "y_min": y_min,
                            "y_max": y_max,
                            "level_above": level_above,
                            "level_below": level_below,
                            "occupied_ranges": [],
                        }
                    )

        return channels

    def _plan_single_route(
        self, conn: Dict[str, Any], levels: Dict[float, List[Dict[str, float]]]
    ) -> None:
        """Plan route for a single connection."""
        parent_x = conn["parent_x"]
        target_x = conn.get("target_x", conn["child_x"])
        parent_bottom = conn["parent_bottom"]
        child_top = conn["child_top"]

        # Determine X range
        x_min = min(parent_x, target_x) - 0.05
        x_max = max(parent_x, target_x) + 0.05

        # Find best channel
        best_channel_y = self._find_best_channel(
            parent_bottom, child_top, x_min, x_max
        )

        # Find vertical lane
        lane_x = self._find_vertical_lane(
            parent_x, target_x, best_channel_y, child_top, levels
        )

        # Calculate route_y2
        route_y2 = child_top - 0.08

        # Track lane usage
        y_key = (round(best_channel_y, 2), round(child_top, 2))
        self.vertical_lane_usage[y_key].append(lane_x)

        # Store planned route
        self.planned_routes[(conn["parent_id"], conn["child_id"])] = PlannedRoute(
            parent_id=conn["parent_id"],
            child_id=conn["child_id"],
            route_y=best_channel_y,
            route_y2=route_y2,
            lane_x=lane_x,
            parent_x=parent_x,
            child_x=conn["child_x"],
            target_x=target_x,
            parent_bottom=parent_bottom,
            child_top=child_top,
            ownership=conn["ownership"],
            parent_level=conn["parent_level"],
            child_level=conn["child_level"],
        )

    def _find_best_channel(
        self, parent_bottom: float, child_top: float, x_min: float, x_max: float
    ) -> float:
        """Find the best horizontal channel for a connection."""
        valid_channels = [
            ch
            for ch in self.global_channels
            if ch["y"] > parent_bottom and ch["y"] < child_top
        ]

        if valid_channels:
            # Find channel with no conflict
            for channel in valid_channels:
                if not self._x_range_conflicts(channel["occupied_ranges"], x_min, x_max):
                    channel["occupied_ranges"].append((x_min, x_max))
                    return channel["y"]

            # Use channel with smallest conflict
            min_conflict = float("inf")
            best_channel = valid_channels[0]
            for channel in valid_channels:
                conflict = self._calculate_x_conflict(
                    channel["occupied_ranges"], x_min, x_max
                )
                if conflict < min_conflict:
                    min_conflict = conflict
                    best_channel = channel

            best_channel["occupied_ranges"].append((x_min, x_max))
            return best_channel["y"]

        # Fallback
        return parent_bottom + (child_top - parent_bottom) * 0.3

    def _find_vertical_lane(
        self,
        parent_x: float,
        target_x: float,
        route_y: float,
        child_top: float,
        levels: Dict[float, List[Dict[str, float]]],
    ) -> float:
        """Find a vertical lane that avoids obstacles."""
        # Start with target_x as preferred lane
        lane_x = target_x

        # Check for conflicts with existing lanes
        y_key = (round(route_y, 2), round(child_top, 2))
        for (existing_y_start, existing_y_end), used_lanes in self.vertical_lane_usage.items():
            if route_y < existing_y_end and child_top > existing_y_start:
                for used_x in used_lanes:
                    if abs(lane_x - used_x) < self.min_lane_separation:
                        if lane_x >= used_x:
                            lane_x = used_x + self.min_lane_separation
                        else:
                            lane_x = used_x - self.min_lane_separation

        return lane_x

    def _x_range_conflicts(
        self, occupied_ranges: List[Tuple[float, float]], x_min: float, x_max: float
    ) -> bool:
        """Check if an X range conflicts with occupied ranges."""
        min_gap = 0.08
        for occ_min, occ_max in occupied_ranges:
            if not (x_max + min_gap < occ_min or x_min - min_gap > occ_max):
                return True
        return False

    def _calculate_x_conflict(
        self, occupied_ranges: List[Tuple[float, float]], x_min: float, x_max: float
    ) -> float:
        """Calculate total overlap with occupied ranges."""
        total_conflict = 0.0
        for occ_min, occ_max in occupied_ranges:
            overlap_min = max(x_min, occ_min)
            overlap_max = min(x_max, occ_max)
            if overlap_max > overlap_min:
                total_conflict += overlap_max - overlap_min
        return total_conflict
