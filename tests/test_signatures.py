from olecore.signatures import SignatureRegistry, SignatureSpec, detect_signature
def test_signatures_are_explicit():
    assert detect_signature(b"%PDF-1.7").format_id=="pdf"
    assert detect_signature(b"filename.pdf but no magic") is None
def test_registry_extension():
    r=SignatureRegistry([SignatureSpec("custom",b"ABC",2)])
    assert r.detect(b"xxABC").format_id=="custom"
