# Architecture

The package is split into independent layers: binary signatures and declarative format registry; CFB/OLE stream parsing; OPC/XLSX relationship and anchor reading; attachment extraction; cell mapping; database adapters.

## Extension
Register exact stream paths and Construct schemas in `OleFormatRegistry`. Multi-stream formats implement `PayloadDecoder`. Decoders return no result unless their discriminator rules match. Unknown streams remain opaque.

## Invariants
- Preserve the exact embedded bytes as raw_blob.
- Store extracted payload separately.
- Missing names/text/extensions remain NULL.
- An XLSX OLE relationship and a CFB signature are independent facts.
- Keep orphaned and unplaced objects in the manifest.

## Writing
Building one stream is not building a Compound File. A complete CFB writer must create directory entries, sectors, FAT and MiniFAT. This repository deliberately does not claim complete CFB writing support.
