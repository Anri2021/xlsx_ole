from __future__ import annotations

from examples.ole_extensions.vendor_stream import VendorContentsSchema, make_registry


def test_vendor_stream_extension_example_is_explicit_and_lossless_friendly():
    raw = b"VND1" + (5).to_bytes(4, "little") + b"hello"
    parsed = VendorContentsSchema().parse(raw)

    assert parsed.magic == b"VND1"
    assert parsed.payload_size == 5
    assert parsed.payload == b"hello"

    registry = make_registry()
    assert len(registry.formats) == 1
    assert registry.formats[0].format_id == "example-vendor-contents"
    assert registry.formats[0].stream_path == ("VendorStorage", "Contents")
    assert registry.formats[0].max_input_bytes == 16 * 1024 * 1024


def test_vendor_stream_example_rejects_unverified_payload_length():
    import pytest

    with pytest.raises(ValueError, match="payload length"):
        VendorContentsSchema().parse(b"VND1" + (7).to_bytes(4, "little") + b"short")
