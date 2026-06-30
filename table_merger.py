"""
table_merger.py — Groups and merges tables that share identical column headers.

Algorithm
---------
1. Build a mapping from *header signature* (frozen tuple of lower-cased header
   strings) to a list of :class:`~table_extractor.RawTable` objects that share
   that signature.
2. For each group concatenate the DataFrames in page/table order.
3. Assign unique, sanitised worksheet names derived from the shared headers.

The output is a list of :class:`MergedTable` objects ready to be written to
Excel by :mod:`excel_writer`.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Dict, List, Tuple

import pandas as pd

from table_extractor import RawTable
from utils import build_sheet_name, get_logger, unique_sheet_name

logger = get_logger(__name__)


# ─── Public data structure ────────────────────────────────────────────────────

@dataclass
class MergedTable:
    """
    A single worksheet's worth of data, produced after merging.

    Attributes:
        sheet_name:    Sanitised Excel worksheet name (≤ 31 chars).
        headers:       Column names in display order.
        dataframe:     Combined rows from all source tables.
        source_tables: The individual :class:`RawTable` objects that were merged.
        table_count:   Number of source tables that were combined.
    """

    sheet_name:    str
    headers:       List[str]
    dataframe:     pd.DataFrame
    source_tables: List[RawTable] = field(default_factory=list)

    @property
    def table_count(self) -> int:
        """Number of raw tables combined into this merged table."""
        return len(self.source_tables)

    @property
    def row_count(self) -> int:
        """Total data rows (excluding header)."""
        return len(self.dataframe)

    def __repr__(self) -> str:
        return (
            f"MergedTable(sheet={self.sheet_name!r}, "
            f"tables={self.table_count}, rows={self.row_count})"
        )


# ─── Merging statistics ───────────────────────────────────────────────────────

@dataclass
class MergeStats:
    """Summary statistics returned alongside the merged tables."""

    total_raw_tables:   int = 0
    total_merged:       int = 0   # groups where ≥ 2 tables were merged
    worksheets_created: int = 0


# ─── TableMerger ─────────────────────────────────────────────────────────────

class TableMerger:
    """
    Merges raw tables that share identical column headers into one worksheet.

    Tables with different headers remain separate.  Worksheet names are derived
    from the shared column headers and guaranteed to be unique and valid.

    Args:
        raw_tables: List of :class:`~table_extractor.RawTable` objects returned
                    by :class:`~table_extractor.TableExtractor`.
    """

    def __init__(self, raw_tables: List[RawTable]) -> None:
        self._raw = raw_tables

    # ── Public API ────────────────────────────────────────────────────────────

    def merge(self) -> Tuple[List[MergedTable], MergeStats]:
        """
        Group tables by header signature and merge each group.

        Returns:
            A tuple of:
              - List of :class:`MergedTable` in the order their first member
                appears in the PDF.
              - :class:`MergeStats` summary.
        """
        stats = MergeStats(total_raw_tables=len(self._raw))

        if not self._raw:
            logger.warning("No tables to merge.")
            return [], stats

        # ── Step 1: group by header signature ──────────────────────────────
        # Use an ordered dict so we preserve insertion (= page) order.
        groups: Dict[tuple, List[RawTable]] = {}
        for rt in self._raw:
            key = rt.header_key
            groups.setdefault(key, []).append(rt)

        logger.info(
            "Grouping %d raw table(s) into %d unique header signature(s).",
            len(self._raw),
            len(groups),
        )

        # ── Step 2: merge each group ────────────────────────────────────────
        merged_tables: List[MergedTable] = []
        used_names: set[str] = set()

        for key, group in groups.items():
            mt = self._merge_group(group, used_names)
            if mt is None:
                continue

            used_names.add(mt.sheet_name)
            merged_tables.append(mt)

            if len(group) > 1:
                stats.total_merged += 1
                logger.info(
                    "Merged %d table(s) → sheet '%s'.",
                    len(group),
                    mt.sheet_name,
                )
            else:
                logger.debug(
                    "Single table → sheet '%s'.",
                    mt.sheet_name,
                )

        stats.worksheets_created = len(merged_tables)
        logger.info(
            "Merge complete — %d worksheet(s) will be created "
            "(%d merge operation(s)).",
            stats.worksheets_created,
            stats.total_merged,
        )
        return merged_tables, stats

    # ── Internal helpers ──────────────────────────────────────────────────────

    @staticmethod
    def _merge_group(
        group: List[RawTable],
        used_names: set,
    ) -> "MergedTable | None":
        """
        Combine a list of tables with the same header signature.

        Args:
            group:      Tables to merge (all share the same headers).
            used_names: Set of worksheet names already assigned (mutated).

        Returns:
            :class:`MergedTable` or ``None`` if the combined DataFrame is empty.
        """
        # Use the display headers from the *first* table in the group
        headers = group[0].headers

        frames: List[pd.DataFrame] = []
        for rt in group:
            df = rt.dataframe.copy()
            # Rename columns to the canonical headers (handles minor case
            # differences that were collapsed for key comparison)
            df.columns = headers[: len(df.columns)]
            frames.append(df)

        combined = pd.concat(frames, ignore_index=True)

        # Drop entirely-empty rows one final time
        combined = combined[
            combined.apply(lambda r: r.astype(str).str.strip().any(), axis=1)
        ].reset_index(drop=True)

        if combined.empty:
            logger.debug("Group %s produced empty combined DataFrame — skipping.", headers)
            return None

        # Build a unique worksheet name
        candidate = build_sheet_name(headers)
        sheet_name = unique_sheet_name(candidate, used_names)

        return MergedTable(
            sheet_name=sheet_name,
            headers=headers,
            dataframe=combined,
            source_tables=group,
        )
