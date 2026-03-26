"""Value objects for organizational chart generator."""

from dataclasses import dataclass, field
from typing import Dict, List, Any, Optional


@dataclass(frozen=True)
class Position:
    """Immutable position value object for entity placement."""
    left: float
    top: float
    center_x: float
    center_y: float
    level: float

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "Position":
        """Create Position from dictionary."""
        return cls(
            left=float(data.get("left", 0)),
            top=float(data.get("top", 0)),
            center_x=float(data.get("center_x", 0)),
            center_y=float(data.get("center_y", 0)),
            level=float(data.get("level", 0)),
        )

    def to_dict(self) -> Dict[str, float]:
        """Convert to dictionary."""
        return {
            "left": self.left,
            "top": self.top,
            "center_x": self.center_x,
            "center_y": self.center_y,
            "level": self.level,
        }


@dataclass(frozen=True)
class BoxDimensions:
    """Box sizing value object."""
    width: float
    height: float

    def to_dict(self) -> Dict[str, float]:
        """Convert to dictionary."""
        return {"width": self.width, "height": self.height}


@dataclass(frozen=True)
class Bounds:
    """Bounding box for a region."""
    min_x: float
    min_y: float
    max_x: float
    max_y: float

    @property
    def width(self) -> float:
        """Calculate width of bounds."""
        return self.max_x - self.min_x

    @property
    def height(self) -> float:
        """Calculate height of bounds."""
        return self.max_y - self.min_y

    @property
    def center_x(self) -> float:
        """Calculate center X of bounds."""
        return (self.min_x + self.max_x) / 2

    @property
    def center_y(self) -> float:
        """Calculate center Y of bounds."""
        return (self.min_y + self.max_y) / 2

    def to_dict(self) -> Dict[str, float]:
        """Convert to dictionary."""
        return {
            "minX": self.min_x,
            "minY": self.min_y,
            "maxX": self.max_x,
            "maxY": self.max_y,
            "width": self.width,
            "height": self.height,
        }


@dataclass
class LayoutResult:
    """Result of layout calculation."""
    positions: Dict[str, Position]
    box_dimensions: BoxDimensions
    bounds: Bounds
    horizontal_gap: float
    vertical_gap: float

    def to_dict(self) -> Dict[str, Any]:
        """Convert to dictionary."""
        return {
            "positions": {k: v.to_dict() for k, v in self.positions.items()},
            "box_dimensions": self.box_dimensions.to_dict(),
            "bounds": self.bounds.to_dict(),
            "horizontal_gap": self.horizontal_gap,
            "vertical_gap": self.vertical_gap,
        }


@dataclass
class PlannedRoute:
    """Pre-planned connection route between entities."""
    parent_id: str
    child_id: str
    route_y: float
    route_y2: float
    lane_x: float
    parent_x: float
    child_x: float
    target_x: float
    parent_bottom: float
    child_top: float
    ownership: float
    parent_level: float = 0.0
    child_level: float = 0.0

    def to_dict(self) -> Dict[str, Any]:
        """Convert to dictionary."""
        return {
            "parent_id": self.parent_id,
            "child_id": self.child_id,
            "route_y": self.route_y,
            "route_y2": self.route_y2,
            "lane_x": self.lane_x,
            "parent_x": self.parent_x,
            "child_x": self.child_x,
            "target_x": self.target_x,
            "parent_bottom": self.parent_bottom,
            "child_top": self.child_top,
            "ownership": self.ownership,
            "parent_level": self.parent_level,
            "child_level": self.child_level,
        }


@dataclass
class ChartData:
    """Complete chart data for rendering."""
    entities: List[Dict[str, Any]]
    relationships: List[Dict[str, Any]]
    tree_nodes: Dict[str, Any]
    title: str = ""
    is_multiple_slides: bool = False
    slides: List["ChartData"] = field(default_factory=list)
    base_title: str = ""

    def to_dict(self) -> Dict[str, Any]:
        """Convert to dictionary."""
        if self.is_multiple_slides:
            return {
                "is_multiple_slides": True,
                "slides": [s.to_dict() for s in self.slides],
                "base_title": self.base_title,
            }
        return {
            "entities": self.entities,
            "relationships": self.relationships,
            "tree_nodes": self.tree_nodes,
            "title": self.title,
        }


@dataclass
class ParsedData:
    """Result of parsing Excel file."""
    entities: Dict[str, Dict[str, Any]]
    ownership_relationships: List[Dict[str, Any]]
    child_to_parents: Dict[str, List[Dict[str, Any]]]
    parent_to_children: Dict[str, List[Dict[str, Any]]]

    def to_dict(self) -> Dict[str, Any]:
        """Convert to dictionary."""
        return {
            "entities": self.entities,
            "ownership_relationships": self.ownership_relationships,
            "child_to_parents": dict(self.child_to_parents),
            "parent_to_children": dict(self.parent_to_children),
        }


@dataclass
class FilterOptions:
    """Available filter options extracted from parsed data."""
    jurisdictions: List[str]
    business_types: List[str]
    entity_names: List[str]
    total_entities: int
    total_relationships: int

    def to_dict(self) -> Dict[str, Any]:
        """Convert to dictionary."""
        return {
            "jurisdictions": self.jurisdictions,
            "business_types": self.business_types,
            "entities": self.entity_names,
            "total_entities": self.total_entities,
            "total_relationships": self.total_relationships,
        }
