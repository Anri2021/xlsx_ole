from olecore import parse_ole,detect_signature,group_by_cell
from olecore.signatures import SignatureRegistry,SignatureSpec
def test_unknown_bytes_are_preserved_without_guessing():
    raw=b"unknown object payload"
    result=parse_ole(raw)
    assert result.raw_blob==raw and result.payload_blob is None
    assert result.status=="opaque_file" and result.declared_name is None
def test_known_file_signature_is_explicit():
    result=parse_ole(b"%PDF-1.7\n")
    assert result.format_id=="pdf" and result.payload_blob==result.raw_blob
def test_signature_registry_requires_exact_bytes():
    registry=SignatureRegistry([SignatureSpec("custom",b"ABC",offset=2)])
    assert registry.detect(b"xxABC").format_id=="custom"
    assert registry.detect(b"xxABD") is None
