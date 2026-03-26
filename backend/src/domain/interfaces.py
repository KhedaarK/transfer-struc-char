"""Protocol definitions for dependency inversion."""

from typing import Protocol, Dict, List, Any, Tuple, Optional
from pathlib import Path

from .value_objects import (
    ParsedData,
    FilterOptions,
    ChartData,
    LayoutResult,
    PlannedRoute,
    Position,
    BoxDimensions,
)
from .entities import TreeNode


class ExcelParserProtocol(Protocol):
    """Protocol for Excel parsing implementations."""

    def parse(self, file_path: Path) -> ParsedData:
        """Parse Excel file and return structured data."""
        ...

    def get_available_options(self, data: ParsedData) -> FilterOptions:
        """Extract available filter options from parsed data."""
        ...


class FilterStrategyProtocol(Protocol):
    """Protocol for chart filtering strategies."""

    def get_chart_type(self) -> str:
        """Return the chart type this strategy handles."""
        ...

    def filter(self, data: ParsedData, **kwargs) -> ChartData:
        """Filter data according to strategy-specific criteria."""
        ...


class TreeBuilderProtocol(Protocol):
    """Protocol for building tree structures from entities."""

    def build(
        self,
        entities: Dict[str, Dict[str, Any]],
        relationships: List[Dict[str, Any]],
    ) -> Dict[str, TreeNode]:
        """Build tree structure from entities and relationships."""
        ...

    def find_roots(self, nodes: Dict[str, TreeNode]) -> List[TreeNode]:
        """Find root nodes in the tree."""
        ...


class LevelAssignerProtocol(Protocol):
    """Protocol for assigning levels to tree nodes."""

    def assign_levels(
        self,
        nodes: Dict[str, TreeNode],
        roots: List[TreeNode],
    ) -> None:
        """Assign levels to all nodes starting from roots."""
        ...


class PositionCalculatorProtocol(Protocol):
    """Protocol for calculating entity positions."""

    def calculate(
        self,
        entities: List[Dict[str, Any]],
        tree_nodes: Dict[str, TreeNode],
    ) -> LayoutResult:
        """Calculate positions for all entities."""
        ...


class RoutePlannerProtocol(Protocol):
    """Protocol for planning connection routes."""

    def plan_routes(
        self,
        entities: List[Dict[str, Any]],
        relationships: List[Dict[str, Any]],
        positions: Dict[str, Position],
        box_width: float,
        box_height: float,
    ) -> Dict[Tuple[str, str], PlannedRoute]:
        """Plan routes for all connections."""
        ...


class LayoutEngineProtocol(Protocol):
    """Protocol for complete layout calculation."""

    def calculate_layout(
        self,
        entities: List[Dict[str, Any]],
        relationships: List[Dict[str, Any]],
    ) -> Tuple[LayoutResult, Dict[Tuple[str, str], PlannedRoute]]:
        """Calculate complete layout including positions and routes."""
        ...


class ShapeRendererProtocol(Protocol):
    """Protocol for rendering entity shapes."""

    def render(
        self,
        slide: Any,
        entity: Dict[str, Any],
        position: Position,
        box_width: float,
        box_height: float,
    ) -> Any:
        """Render shape on slide and return the shape object."""
        ...


class ConnectionRendererProtocol(Protocol):
    """Protocol for rendering connection lines."""

    def render(
        self,
        slide: Any,
        parent_position: Position,
        child_position: Position,
        planned_route: PlannedRoute,
        box_width: float,
        box_height: float,
    ) -> None:
        """Render connection line between entities."""
        ...


class RendererProtocol(Protocol):
    """Protocol for complete presentation rendering."""

    def render(
        self,
        chart_data: ChartData,
        output_path: Path,
        use_us_tax_shapes: bool = False,
        collapse_middle_levels: bool = False,
    ) -> bool:
        """Render chart data to output file."""
        ...


class SessionManagerProtocol(Protocol):
    """Protocol for managing user sessions."""

    def create_session(self, session_id: str, data: Dict[str, Any]) -> None:
        """Create a new session."""
        ...

    def get_session(self, session_id: str) -> Optional[Dict[str, Any]]:
        """Get session data by ID."""
        ...

    def update_session(self, session_id: str, data: Dict[str, Any]) -> None:
        """Update session data."""
        ...

    def delete_session(self, session_id: str) -> None:
        """Delete a session."""
        ...

    def cleanup_old_sessions(self, max_age_seconds: int) -> int:
        """Cleanup sessions older than max_age_seconds. Returns count deleted."""
        ...
