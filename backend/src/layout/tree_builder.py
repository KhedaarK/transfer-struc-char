"""Tree structure builder for organizational charts."""

from typing import Dict, List, Any, Tuple
from ..domain.entities import TreeNode


class TreeBuilder:
    """
    Builds hierarchical tree structures from entities and relationships.

    Single Responsibility: Convert flat entity/relationship data into tree structure.
    """

    def build(
        self,
        entities: Dict[str, Dict[str, Any]],
        relationships: List[Dict[str, Any]],
    ) -> Dict[str, TreeNode]:
        """
        Build tree structure from entities and relationships.

        Args:
            entities: Dictionary of entity code -> entity data
            relationships: List of ownership relationships

        Returns:
            Dictionary of entity code -> TreeNode
        """
        # Create tree nodes for all entities
        nodes: Dict[str, TreeNode] = {}
        for entity_code, entity_data in entities.items():
            nodes[entity_code] = TreeNode(entity_code, entity_data)

        # Build parent-child relationships
        for rel in relationships:
            parent_code = rel["parent"]
            child_code = rel["child"]

            if parent_code in nodes and child_code in nodes:
                parent_node = nodes[parent_code]
                child_node = nodes[child_code]

                # Add to parent's children list
                if child_node not in parent_node.children:
                    parent_node.children.append(child_node)

                # Add to child's parents list with ownership info
                parent_info = {"node": parent_node, "ownership": rel["ownership"]}
                if not any(p["node"] == parent_node for p in child_node.parents):
                    child_node.parents.append(parent_info)

        return nodes

    def find_roots(self, nodes: Dict[str, TreeNode]) -> List[TreeNode]:
        """
        Find root nodes (entities with no parents).

        Args:
            nodes: Dictionary of tree nodes

        Returns:
            List of root TreeNodes
        """
        return [node for node in nodes.values() if len(node.parents) == 0]

    def build_with_roots(
        self,
        entities: Dict[str, Dict[str, Any]],
        relationships: List[Dict[str, Any]],
    ) -> Tuple[Dict[str, TreeNode], List[TreeNode]]:
        """
        Build tree structure and find roots in one call.

        Args:
            entities: Dictionary of entity code -> entity data
            relationships: List of ownership relationships

        Returns:
            Tuple of (nodes dict, list of root nodes)
        """
        nodes = self.build(entities, relationships)
        roots = self.find_roots(nodes)
        return nodes, roots
