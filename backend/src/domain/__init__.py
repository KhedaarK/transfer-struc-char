"""Domain layer - entities, value objects, and interfaces."""

from .entities import Entity, Relationship, TreeNode, EntityType
from .value_objects import Position, BoxDimensions, LayoutResult, PlannedRoute, Bounds
from .interfaces import (
    ExcelParserProtocol,
    FilterStrategyProtocol,
    LayoutEngineProtocol,
    RendererProtocol,
    ShapeRendererProtocol,
    ConnectionRendererProtocol,
    TreeBuilderProtocol,
    RoutePlannerProtocol,
)

__all__ = [
    # Entities
    "Entity",
    "Relationship",
    "TreeNode",
    "EntityType",
    # Value Objects
    "Position",
    "BoxDimensions",
    "LayoutResult",
    "PlannedRoute",
    "Bounds",
    # Interfaces
    "ExcelParserProtocol",
    "FilterStrategyProtocol",
    "LayoutEngineProtocol",
    "RendererProtocol",
    "ShapeRendererProtocol",
    "ConnectionRendererProtocol",
    "TreeBuilderProtocol",
    "RoutePlannerProtocol",
]
