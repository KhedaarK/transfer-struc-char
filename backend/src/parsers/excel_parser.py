"""Excel file parser combining entity and ownership readers."""

from typing import Dict, List, Any, Optional
from pathlib import Path
from collections import defaultdict

from ..domain.value_objects import ParsedData, FilterOptions
from .sheet_readers import EntitySheetReader, OwnershipSheetReader


class ExcelParser:
    """
    Parser for Excel files containing organizational chart data.

    Single Responsibility: Parse Excel files into domain objects.
    """

    def __init__(
        self,
        entity_reader: Optional[EntitySheetReader] = None,
        ownership_reader: Optional[OwnershipSheetReader] = None,
    ):
        """
        Initialize parser with sheet readers.

        Args:
            entity_reader: Reader for entity sheet (uses default if None)
            ownership_reader: Reader for ownership sheets (uses default if None)
        """
        self.entity_reader = entity_reader or EntitySheetReader()
        self.ownership_reader = ownership_reader or OwnershipSheetReader()

    def parse(self, file_path: Path) -> ParsedData:
        """
        Parse Excel file and return structured data.

        Args:
            file_path: Path to Excel file

        Returns:
            ParsedData with entities and relationships

        Raises:
            ValueError: If file cannot be parsed
        """
        try:
            # Read entities
            entities = self.entity_reader.read(file_path)

            # Read ownership relationships
            ownership_data = self.ownership_reader.read(file_path)

            return ParsedData(
                entities=entities,
                ownership_relationships=ownership_data["ownership_relationships"],
                child_to_parents=defaultdict(list, ownership_data["child_to_parents"]),
                parent_to_children=defaultdict(list, ownership_data["parent_to_children"]),
            )

        except Exception as e:
            raise ValueError(f"Error parsing Excel file: {e}") from e

    def get_available_options(self, data: ParsedData) -> FilterOptions:
        """
        Extract available filter options from parsed data.

        Args:
            data: Parsed data from Excel file

        Returns:
            FilterOptions with available jurisdictions, business types, etc.
        """
        if not data or not data.entities:
            return FilterOptions(
                jurisdictions=[],
                business_types=[],
                entity_names=[],
                total_entities=0,
                total_relationships=0,
            )

        jurisdictions = set()
        business_types = set()
        entity_names = []

        for name, entity in data.entities.items():
            # Collect jurisdictions
            jurisdiction = str(entity.get("jurisdiction", "")).strip()
            if jurisdiction and jurisdiction.lower() not in ["none", "", "nan"]:
                jurisdictions.add(jurisdiction)

            # Collect business types
            for i in range(1, 4):
                bt = str(entity.get(f"business_type_{i}", "")).strip()
                if bt and bt.lower() not in ["none", "", "nan"]:
                    business_types.add(bt)

            # Collect entity names
            entity_names.append(name)

        return FilterOptions(
            jurisdictions=sorted(list(jurisdictions)),
            business_types=sorted(list(business_types)),
            entity_names=sorted(entity_names),
            total_entities=len(data.entities),
            total_relationships=len(data.ownership_relationships),
        )

    def parse_to_dict(self, file_path: Path) -> Dict[str, Any]:
        """
        Parse Excel file and return as dictionary (for backward compatibility).

        Args:
            file_path: Path to Excel file

        Returns:
            Dictionary with entities and ownership data
        """
        parsed = self.parse(file_path)
        return parsed.to_dict()
