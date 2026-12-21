"""Explicit starter registry. Format-specific Construct schemas can be added here."""
from .registry import OleFormatRegistry
def make_default_registry():
    # Deliberately empty: no heuristic is safe without a verified schema.
    return OleFormatRegistry()
