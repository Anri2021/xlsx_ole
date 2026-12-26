"""Example of adding a private OLE stream decoder without changing olecore.

This fictional format is intentionally small:
    b"VND1" + uint32_le payload_size + payload_bytes

Replace the schema and stream path with a documented vendor format. Never
register a parser based only on a guess about a stream name.
"""
from __future__ import annotations

from dataclasses import dataclass

from olecore import OleFormatRegistry, StreamFormatSpec, parse_ole


@dataclass(frozen=True)
class VendorRecord:
    magic: bytes
    payload_size: int
    payload: bytes


class VendorContentsSchema:
    """Minimal parse(bytes) schema compatible with StreamFormatSpec."""

    def parse(self, data: bytes) -> VendorRecord:
        if len(data) < 8:
            raise ValueError("vendor stream is shorter than its header")
        magic = data[:4]
        payload_size = int.from_bytes(data[4:8], "little")
        if magic != b"VND1":
            raise ValueError("unexpected vendor signature")
        if payload_size != len(data) - 8:
            raise ValueError("vendor payload length does not match stream size")
        return VendorRecord(magic, payload_size, data[8:])


def make_registry() -> OleFormatRegistry:
    return OleFormatRegistry().register(
        StreamFormatSpec(
            format_id="example-vendor-contents",
            stream_path=("VendorStorage", "Contents"),
            schema=VendorContentsSchema(),
            payload_field="payload",
            name_fields=(),
            text_fields=(),
            required_values={"magic": b"VND1"},
            max_input_bytes=16 * 1024 * 1024,
        )
    )


def inspect_vendor_object(path: str):
    """Return parsed metadata while keeping all original Streams/BLOBs."""
    return parse_ole(path, registry=make_registry())


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Inspect a CFB file with a demo vendor parser")
    parser.add_argument("cfb_file")
    args = parser.parse_args()
    result = inspect_vendor_object(args.cfb_file)
    print("status:", result.status)
    print("streams:", len(result.streams))
    print("decoded extension formats:", [item.format_id for item in result.decoded_formats])
    print("unclassified streams:", result.metadata.get("unclassified_stream_paths", []))
