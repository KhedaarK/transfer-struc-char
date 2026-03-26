"""Level assignment for tree nodes."""

import math
from typing import Dict, List, Set
from collections import defaultdict
from ..domain.entities import TreeNode


class LevelAssigner:
    """
    Assigns hierarchical levels to tree nodes.

    Single Responsibility: Determine the vertical level of each node in the tree.
    """

    def __init__(self, max_entities_per_level: int = 6):
        """
        Initialize level assigner.

        Args:
            max_entities_per_level: Maximum entities allowed per level row
        """
        self.max_entities_per_level = max_entities_per_level
        self._nodes: Dict[str, TreeNode] = {}

    def assign_levels(
        self,
        nodes: Dict[str, TreeNode],
        roots: List[TreeNode],
    ) -> None:
        """
        Assign levels to all nodes using intelligent fractional approach.

        Args:
            nodes: Dictionary of all tree nodes
            roots: List of root nodes
        """
        self._nodes = nodes

        # Phase 1: Assign level 1 to all roots
        for root in roots:
            root.level = 1.0
            root.final_level = 1.0

        # Phase 2: Process level by level with intelligent space filling
        processed_levels: Set[float] = {1.0}
        max_iterations = 20
        iteration = 0

        while iteration < max_iterations:
            iteration += 1

            # Find all unprocessed nodes that can be assigned
            ready_nodes = [
                node
                for node in nodes.values()
                if node.final_level == 0 and self._can_assign_level(node)
            ]

            if not ready_nodes:
                break

            # Group nodes by their calculated target level
            target_level_groups: Dict[float, List[TreeNode]] = defaultdict(list)
            for node in ready_nodes:
                target_level = self._calculate_node_level_fractional(node)
                target_level_groups[target_level].append(node)

            # Process each target level
            for target_level in sorted(target_level_groups.keys()):
                nodes_for_level = target_level_groups[target_level]
                self._assign_nodes_with_space_optimization(
                    nodes_for_level, target_level, processed_levels
                )
                processed_levels.add(target_level)

        # Handle any remaining unprocessed nodes (fallback)
        for node in nodes.values():
            if node.final_level == 0:
                level = self._calculate_node_level_fallback(node)
                node.level = level
                node.final_level = level

    def _can_assign_level(self, node: TreeNode) -> bool:
        """Check if a node can have its level assigned (all parents have levels)."""
        return all(parent["node"].final_level > 0 for parent in node.parents)

    def _calculate_node_level_fractional(self, node: TreeNode) -> float:
        """Calculate target level based on parent's fractional levels."""
        if not node.parents:
            return 1.0

        parent_levels = [
            parent["node"].final_level
            for parent in node.parents
            if parent["node"].final_level > 0
        ]

        if not parent_levels:
            return 1.0

        if len(node.parents) == 1:
            # Single parent: target one level below parent
            parent_level = parent_levels[0]
            return math.floor(parent_level) + 1.0
        else:
            # Multiple parents: target one level below the lowest parent
            lowest_parent_level = max(parent_levels)
            return math.floor(lowest_parent_level) + 1.0

    def _calculate_node_level_fallback(self, node: TreeNode) -> float:
        """Fallback level calculation for nodes with unprocessed parents."""
        if not node.parents:
            return 1.0

        parent_levels = []
        for parent in node.parents:
            if parent["node"].final_level > 0:
                parent_levels.append(parent["node"].final_level)
            else:
                parent_levels.append(1.0)

        if len(node.parents) == 1:
            parent_level = parent_levels[0]
            return math.floor(parent_level) + 1.0
        else:
            lowest_parent_level = max(parent_levels)
            return math.floor(lowest_parent_level) + 1.0

    def _count_nodes_at_level(self, level: float) -> int:
        """Count how many nodes are already assigned to a specific level."""
        count = 0
        for node in self._nodes.values():
            if abs(node.final_level - level) < 0.01:
                count += 1
        return count

    def _assign_nodes_with_space_optimization(
        self,
        nodes_for_level: List[TreeNode],
        target_level: float,
        processed_levels: Set[float],
    ) -> None:
        """Assign nodes to levels with intelligent space optimization."""
        current_count = self._count_nodes_at_level(target_level)
        available_space = self.max_entities_per_level - current_count

        if len(nodes_for_level) <= available_space:
            # All nodes fit at target level
            for node in nodes_for_level:
                node.level = target_level
                node.final_level = target_level
        else:
            # Need to split nodes across levels
            nodes_to_assign = list(nodes_for_level)

            # First, fill remaining space at target level
            if available_space > 0:
                for node in nodes_to_assign[:available_space]:
                    node.level = target_level
                    node.final_level = target_level
                nodes_to_assign = nodes_to_assign[available_space:]

            # Assign remaining nodes to fractional levels
            if nodes_to_assign:
                self._assign_to_fractional_levels(nodes_to_assign, target_level)

    def _assign_to_fractional_levels(
        self, nodes: List[TreeNode], base_level: float
    ) -> None:
        """Assign nodes to fractional levels starting from base_level + 0.5."""
        current_fractional_level = base_level + 0.5
        nodes_to_assign = list(nodes)

        while nodes_to_assign:
            current_count = self._count_nodes_at_level(current_fractional_level)
            available_space = self.max_entities_per_level - current_count

            # Assign nodes to this fractional level
            count_to_assign = min(available_space, len(nodes_to_assign))
            for node in nodes_to_assign[:count_to_assign]:
                node.level = current_fractional_level
                node.final_level = current_fractional_level

            nodes_to_assign = nodes_to_assign[count_to_assign:]

            # Move to next fractional level if needed
            if nodes_to_assign:
                current_fractional_level += 0.25
