"""Sheet readers for parsing specific Excel sheets."""

from typing import Dict, List, Any, Optional
from pathlib import Path
from abc import ABC, abstractmethod
from collections import defaultdict

import pandas as pd


def safe_str(value: Any, default: str = "") -> str:
    """Convert value to string, handling NaN/None values safely."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return default
    return str(value).strip()


class SheetReader(ABC):
    """Abstract base class for sheet readers."""

    @abstractmethod
    def read(self, file_path: Path) -> Any:
        """Read and parse the sheet."""
        ...


class EntitySheetReader(SheetReader):
    """Reader for Entity List sheet."""

    def __init__(
        self,
        sheet_name: str = "Entity List",
        skip_rows: int = 9,
        deduplicate_prefix_length: int = 7,
    ):
        self.sheet_name = sheet_name
        self.skip_rows = skip_rows
        self.deduplicate_prefix_length = deduplicate_prefix_length

    def read(self, file_path: Path) -> Dict[str, Dict[str, Any]]:
        """
        Read Entity List sheet and return entity lookup dictionary.

        Args:
            file_path: Path to Excel file

        Returns:
            Dictionary mapping entity codes to entity data
        """
        entity_df = pd.read_excel(
            file_path, sheet_name=self.sheet_name, skiprows=self.skip_rows
        )

        # Deduplicate by first N characters of Entity.DCORP
        seen_prefixes = set()
        deduplicated_rows = []

        for _, row in entity_df.iterrows():
            entity_code = str(row.get("Entity.DCORP", "")).strip()
            if not entity_code or entity_code == "nan":
                continue

            prefix = entity_code[: self.deduplicate_prefix_length]
            if prefix not in seen_prefixes:
                seen_prefixes.add(prefix)
                deduplicated_rows.append(row)

        # Create entity lookup
        entity_lookup: Dict[str, Dict[str, Any]] = {}
        for row in deduplicated_rows:
            entity_code = safe_str(row.get("Entity.DCORP", ""))
            entity_name = safe_str(row.get("Entity.DNAME", ""))

            entity_lookup[entity_code] = {
                "name": entity_name,
                "type": safe_str(row.get("Entity.UsTaxStatus"), "Corporate"),
                "tax_treatment": safe_str(row.get("Entity.UsTaxStatus", "")),
                "jurisdiction": safe_str(row.get("Entity.CountryOfFormation", "")),
                "business_type_1": safe_str(row.get("Entity.UsTaxStatus", "")),
                "business_type_2": "",
                "business_type_3": "",
            }

        return entity_lookup


class OwnershipSheetReader(SheetReader):
    """Reader for Foreign Ownership and US Ownership sheets."""

    def __init__(
        self,
        foreign_sheet_name: str = "Foreign Ownership",
        us_sheet_name: str = "US Ownership",
        skip_rows: int = 9,
    ):
        self.foreign_sheet_name = foreign_sheet_name
        self.us_sheet_name = us_sheet_name
        self.skip_rows = skip_rows

    def read(self, file_path: Path) -> Dict[str, Any]:
        """
        Read ownership sheets and return ownership data.

        Args:
            file_path: Path to Excel file

        Returns:
            Dictionary with ownership relationships and lookup tables
        """
        ownership_relationships: List[Dict[str, Any]] = []
        child_to_parents: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
        parent_to_children: Dict[str, List[Dict[str, Any]]] = defaultdict(list)

        # Process Foreign Ownership sheet
        try:
            foreign_df = pd.read_excel(
                file_path, sheet_name=self.foreign_sheet_name, skiprows=self.skip_rows
            )
            self._process_ownership_df(
                foreign_df,
                ownership_relationships,
                child_to_parents,
                parent_to_children,
                is_foreign=True,
            )
        except Exception:
            pass  # Sheet may not exist

        # Process US Ownership sheet
        try:
            us_df = pd.read_excel(
                file_path, sheet_name=self.us_sheet_name, skiprows=self.skip_rows
            )
            self._process_ownership_df(
                us_df,
                ownership_relationships,
                child_to_parents,
                parent_to_children,
                is_foreign=False,
            )
        except Exception:
            pass  # Sheet may not exist

        return {
            "ownership_relationships": ownership_relationships,
            "child_to_parents": dict(child_to_parents),
            "parent_to_children": dict(parent_to_children),
        }

    def _process_ownership_df(
        self,
        df: pd.DataFrame,
        ownership_relationships: List[Dict[str, Any]],
        child_to_parents: Dict[str, List[Dict[str, Any]]],
        parent_to_children: Dict[str, List[Dict[str, Any]]],
        is_foreign: bool = True,
    ) -> None:
        """Process a single ownership DataFrame."""
        for _, row in df.iterrows():
            child = str(row.get("EntityCode", "")).strip()
            parent = str(row.get("OwnerEntityCode", "")).strip()

            if not child or child == "nan":
                continue
            if not parent or parent == "nan":
                continue

            # Get ownership percentage based on sheet type
            if is_foreign:
                ownership = row.get(
                    "VotingPercentage", row.get("ValuePercentage", 1.0)
                )
            else:
                ownership = row.get(
                    "CalculatedOwnershipPercentage",
                    row.get("VotingPercentage", row.get("ValuePercentage", 1.0)),
                )

            if pd.isna(ownership):
                ownership = 1.0
            ownership = float(ownership)

            rel = {"parent": parent, "child": child, "ownership": ownership}
            ownership_relationships.append(rel)
            child_to_parents[child].append(rel)
            parent_to_children[parent].append(rel)
