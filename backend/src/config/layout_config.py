"""Layout configuration settings."""

from dataclasses import dataclass


@dataclass
class LayoutConfiguration:
    """
    Configuration for chart layout calculations.

    This class externalizes all the magic numbers that were previously
    hard-coded throughout the layout code (OCP improvement).
    """

    # Slide dimensions (in inches)
    slide_width: float = 13.33
    slide_height: float = 7.5
    margin: float = 0.5
    slide_usable_width: float = 12.5
    slide_usable_height: float = 6.5

    # Box sizing constraints
    min_box_width: float = 1.2
    max_box_width: float = 2.0
    min_box_height: float = 0.6
    max_box_height: float = 0.8

    # Gap constraints
    min_horizontal_gap: float = 0.3
    min_vertical_gap: float = 0.8

    # Entity limits
    max_entities_per_level: int = 6

    # Routing parameters
    channel_spacing: float = 0.06
    min_lane_separation: float = 0.18
    min_gap_between_segments: float = 0.08

    # Font sizing
    entity_name_font_size: int = 6
    jurisdiction_font_size: int = 5

    @classmethod
    def from_dict(cls, config_dict: dict) -> "LayoutConfiguration":
        """Create configuration from dictionary."""
        return cls(**{k: v for k, v in config_dict.items() if hasattr(cls, k)})

    def to_dict(self) -> dict:
        """Convert configuration to dictionary."""
        return {
            "slide_width": self.slide_width,
            "slide_height": self.slide_height,
            "margin": self.margin,
            "slide_usable_width": self.slide_usable_width,
            "slide_usable_height": self.slide_usable_height,
            "min_box_width": self.min_box_width,
            "max_box_width": self.max_box_width,
            "min_box_height": self.min_box_height,
            "max_box_height": self.max_box_height,
            "min_horizontal_gap": self.min_horizontal_gap,
            "min_vertical_gap": self.min_vertical_gap,
            "max_entities_per_level": self.max_entities_per_level,
            "channel_spacing": self.channel_spacing,
            "min_lane_separation": self.min_lane_separation,
            "min_gap_between_segments": self.min_gap_between_segments,
            "entity_name_font_size": self.entity_name_font_size,
            "jurisdiction_font_size": self.jurisdiction_font_size,
        }
