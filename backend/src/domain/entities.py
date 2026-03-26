"""Domain entities for organizational chart generator."""

from dataclasses import dataclass, field
from typing import List, Dict, Optional, Any
from enum import Enum


class EntityType(Enum):
    """Types of organizational entities based on US Tax Status."""
    CORPORATE = "corporate"
    PARTNERSHIP = "partnership"
    LLC = "llc"
    DISREGARDED = "disregarded"
    CFC = "cfc"
    BRANCH = "branch"
    S_CORP = "s_corp"
    TRUST = "trust"
    UNKNOWN = "unknown"

    @classmethod
    def from_tax_status(cls, tax_status: str) -> "EntityType":
        """Determine entity type from US Tax Status string."""
        if not tax_status:
            return cls.CORPORATE

        status_lower = str(tax_status).lower()

        if "disregarded" in status_lower or "check-the-box" in status_lower:
            return cls.DISREGARDED
        elif "partnership" in status_lower:
            return cls.PARTNERSHIP
        elif "cfc" in status_lower or "controlled foreign" in status_lower:
            return cls.CFC
        elif "branch" in status_lower:
            return cls.BRANCH
        elif "s-corp" in status_lower or "s corp" in status_lower:
            return cls.S_CORP
        elif "llc" in status_lower:
            return cls.LLC
        elif "trust" in status_lower:
            return cls.TRUST
        elif "corporation" in status_lower or "corp" in status_lower:
            return cls.CORPORATE
        else:
            return cls.CORPORATE


@dataclass
class Entity:
    """Represents a single organizational entity."""
    entity_code: str
    name: str
    entity_type: EntityType
    jurisdiction: str
    tax_treatment: str = ""
    business_types: List[str] = field(default_factory=list)
    raw_data: Dict[str, Any] = field(default_factory=dict)

    @property
    def id(self) -> str:
        """Alias for entity_code for compatibility."""
        return self.entity_code

    @classmethod
    def from_dict(cls, entity_code: str, data: Dict[str, Any]) -> "Entity":
        """Create Entity from dictionary data."""
        business_types = []
        for key in ["business_type_1", "business_type_2", "business_type_3"]:
            bt = str(data.get(key, "")).strip()
            if bt and bt.lower() not in ["", "nan", "none"]:
                business_types.append(bt)

        return cls(
            entity_code=entity_code,
            name=data.get("name", ""),
            entity_type=EntityType.from_tax_status(data.get("type", "")),
            jurisdiction=data.get("jurisdiction", ""),
            tax_treatment=data.get("tax_treatment", ""),
            business_types=business_types,
            raw_data=data,
        )

    def to_dict(self) -> Dict[str, Any]:
        """Convert to dictionary for serialization."""
        return {
            "entity_code": self.entity_code,
            "name": self.name,
            "type": self.raw_data.get("type", ""),
            "jurisdiction": self.jurisdiction,
            "tax_treatment": self.tax_treatment,
            "business_type_1": self.business_types[0] if len(self.business_types) > 0 else "",
            "business_type_2": self.business_types[1] if len(self.business_types) > 1 else "",
            "business_type_3": self.business_types[2] if len(self.business_types) > 2 else "",
        }


@dataclass
class Relationship:
    """Represents an ownership relationship between entities."""
    parent_code: str
    child_code: str
    ownership_percentage: float = 1.0

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "Relationship":
        """Create Relationship from dictionary data."""
        return cls(
            parent_code=data.get("parent", ""),
            child_code=data.get("child", ""),
            ownership_percentage=float(data.get("ownership", 1.0)),
        )

    def to_dict(self) -> Dict[str, Any]:
        """Convert to dictionary for serialization."""
        return {
            "parent": self.parent_code,
            "child": self.child_code,
            "ownership": self.ownership_percentage,
        }


@dataclass
class TreeNode:
    """Node in the hierarchical tree structure with multi-parent support."""
    entity_id: str
    entity_data: Dict[str, Any]
    children: List["TreeNode"] = field(default_factory=list)
    parents: List[Dict[str, Any]] = field(default_factory=list)
    x_position: float = 0.0
    y_position: float = 0.0
    subtree_width: float = 0.0
    level: float = 0.0
    final_level: float = 0.0
    sub_level: float = 0.0

    def add_child(self, child: "TreeNode") -> None:
        """Add a child node."""
        if child not in self.children:
            self.children.append(child)

    def add_parent(self, parent: "TreeNode", ownership: float = 1.0) -> None:
        """Add a parent node with ownership percentage."""
        parent_entry = {"node": parent, "ownership": ownership}
        if not any(p["node"] == parent for p in self.parents):
            self.parents.append(parent_entry)

    @property
    def is_root(self) -> bool:
        """Check if this node is a root (no parents)."""
        return len(self.parents) == 0

    @property
    def is_leaf(self) -> bool:
        """Check if this node is a leaf (no children)."""
        return len(self.children) == 0

    def to_dict(self) -> Dict[str, Any]:
        """Convert to dictionary for serialization (without circular references)."""
        return {
            "entity_id": self.entity_id,
            "entity_data": self.entity_data,
            "x_position": self.x_position,
            "y_position": self.y_position,
            "subtree_width": self.subtree_width,
            "level": self.level,
            "final_level": self.final_level,
            "sub_level": self.sub_level,
            "children_ids": [c.entity_id for c in self.children],
            "parent_ids": [p["node"].entity_id for p in self.parents],
        }
