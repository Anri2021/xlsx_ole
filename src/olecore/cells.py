"""Stable OLE object grouping and address lookup helpers."""
from __future__ import annotations

from collections import defaultdict

from .model import CellAddress


def group_by_cell(objects):
    grouped = defaultdict(list)
    for obj in objects:
        address = obj.cell_address
        if address is not None:
            grouped[address].append(obj)
    return dict(grouped)


def objects_at(objects, sheet_name, row, column):
    """Return objects placed at a 1-based worksheet cell address."""
    return group_by_cell(objects).get(CellAddress(sheet_name, row, column), [])
