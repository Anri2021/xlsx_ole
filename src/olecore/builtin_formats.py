"""Default extension registry for formats not covered by core OLE standards.

The public MS-OLEDS structures (CompObj, Ole, Ole10Native, OlePres) are parsed
by the core parser and are intentionally not registered twice. Application
private/vendor streams require a verified schema or caller-supplied decoder;
register those on the returned registry rather than guessing from stream names.
"""
from .registry import OleFormatRegistry


def make_default_registry() -> OleFormatRegistry:
    """Return a ready-to-extend registry; standard OLEDS parsing is built in."""
    return OleFormatRegistry()
