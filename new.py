הפרויקט המפורק — ספריות עזר אוניברסליות
הנה המבנה החדש. הפיצול:

מודול	תפקיד	תלויות
ole_formats.py	פענוח OLE — ספרייה אוניברסלית, אפס תלויות חוץ מ-olefile+construct	olefile, construct
ole_reader.py	קריאת עוגני OLE מ-xlsx — stdlib בלבד! (zipfile + ElementTree)	אין!
sheet_reader.py	קריאת תאי גיליון — טיפוסים, כותרות, מיפוי	openpyxl
duckdb_writer.py	כתיבה ל-DuckDB + אימות	duckdb
sql_writer.py	כתיבה לכל SQL דרך SQLAlchemy	SQLAlchemy
__init__.py	API ציבורי + convert() מאוחד	—
cli.py	CLI	—
python
# שימוש מינימלי:
import xlsx2db
xlsx2db.convert("data.xlsx", "out.duckdb")                    # DuckDB
xlsx2db.convert("data.xlsx", "postgresql://user:pass@host/db") # SQL

# שימוש כ"ספרייה ייעודית":
from xlsx2db.ole_formats import decode_attachment
dec = decode_attachment("emb1.bin", open("emb1.bin", "rb").read())
print(dec.declared_name, dec.magic_ext)
pyproject.toml
toml
[build-system]
requires = ["setuptools>=68"]
build-backend = "setuptools.build_meta"

[project]
name = "xlsx2db"
version = "0.2.0"
description = "Universal Excel (xlsx) → DuckDB / SQL converter with OLE forensics"
requires-python = ">=3.10"
dependencies = [
    "openpyxl>=3.1",
    "olefile>=0.47",
    "construct>=2.10",
    "duckdb>=1.0",
    "SQLAlchemy>=2.0",
]

[project.optional-dependencies]
postgres = ["psycopg[binary]>=3.1"]
mysql = ["pymysql>=1.1"]

[project.scripts]
xlsx2db = "xlsx2db.cli:main"

[tool.setuptools.packages.find]
where = ["src"]
src/xlsx2db/ole_formats.py
ספרייה אוניברסלית — ללא שינוי מהקוד המקורי שלך. היא לא מייבאת כלום מ-xlsx2db. היא תוכל לשמש כל פרויקט פורנזי.

python
"""ספריית פענוח OLE אוניברסלית — ללא תלות ב-xlsx, DuckDB או SQL."""
from __future__ import annotations

import base64
import hashlib
import io
import json
import posixpath
from dataclasses import dataclass
from typing import Any, Callable

import olefile
from construct import (
    Bytes,
    GreedyBytes,
    Int16ul,
    Int32ul,
    NullTerminated,
    Optional,
    Pass,
    Prefixed,
    Struct,
    Switch,
    this,
)

OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"

MAGIC_EXT: list[tuple[bytes, int, str]] = [
    (b"%PDF", 0, ".pdf"),
    (b"PK\x03\x04", 0, ".zip"),
    (b"<?xml", 0, ".xml"),
    (b"\x89PNG\r\n\x1a\n", 0, ".png"),
    (b"\xff\xd8\xff", 0, ".jpg"),
    (b"GIF8", 0, ".gif"),
    (OLE_MAGIC, 0, ".ole"),
]

UTF16_LP = Struct(
    "nchars" / Int32ul,
    "data" / Bytes(this.nchars * 2),
)

COMPOBJ_SPEC = Struct(
    "header28" / Bytes(28),
    "user_type" / Prefixed(Int32ul, GreedyBytes),
    "clip_marker" / Int32ul,
    "clip_data" / Switch(
        this.clip_marker,
        {0: Pass, 0xFFFFFFFF: Int32ul, 0xFFFFFFFE: Int32ul},
        default=Bytes(this.clip_marker),
    ),
    "prog_id" / Prefixed(Int32ul, GreedyBytes),
    "tail" / GreedyBytes,
)

OLE_HEADER_SPEC = Struct(
    "version" / Int32ul,
    "flags" / Int32ul,
    "link_update" / Int32ul,
    "reserved" / Int32ul,
    "moniker_size" / Int32ul,
    "moniker_tail" / GreedyBytes,
)

OLE10_NATIVE_SPEC = Prefixed(
    Int32ul,
    Struct(
        "flags1" / Int16ul,
        "label_b" / NullTerminated(GreedyBytes),
        "fname_b" / NullTerminated(GreedyBytes),
        "flags2" / Int16ul,
        "unknown" / Int16ul,
        "cmd_b" / Prefixed(Int32ul, GreedyBytes),
        "payload" / Prefixed(Int32ul, GreedyBytes),
        "u_temp_path" / Optional(UTF16_LP),
        "u_label" / Optional(UTF16_LP),
        "u_orig_path" / Optional(UTF16_LP),
        "tail" / GreedyBytes,
    ),
)


@dataclass(frozen=True, slots=True)
class StreamSpec:
    spec: Any
    omit_json_fields: tuple[str, ...] = ()


STREAM_SPECS: dict[str, StreamSpec] = {
    "\x01CompObj": StreamSpec(COMPOBJ_SPEC),
    "\x01Ole": StreamSpec(OLE_HEADER_SPEC),
    "\x01Ole10Native": StreamSpec(OLE10_NATIVE_SPEC, omit_json_fields=("payload",)),
}


@dataclass(frozen=True, slots=True)
class ExtractedPayload:
    name: str | None
    name_source: str | None
    data_blob: bytes


@dataclass(frozen=True, slots=True)
class StreamRecord:
    stream_path: str
    size_bytes: int
    header_json: str | None
    stream_blob: bytes | None


@dataclass(frozen=True, slots=True)
class DecodedAttachment:
    is_ole: bool
    extractor: str
    declared_name: str | None
    name_source: str | None
    declared_ext: str | None
    magic_ext: str | None
    data_blob: bytes | None
    data_size: int | None
    data_sha256: str | None
    raw_blob: bytes | None
    streams: list[StreamRecord]


def detect_magic_ext(data: bytes | None) -> str | None:
    if not data:
        return None
    for sig, offset, ext in MAGIC_EXT:
        if data[offset:offset + len(sig)] == sig:
            return ext
    return None


def _decode_utf16_field(field: Any) -> str | None:
    if not field or not field.data:
        return None
    return field.data.decode("utf-16le", errors="replace").rstrip("\x00") or None


def _decode_ansi(data: bytes, ansi_encoding: str | None) -> str | None:
    if not data:
        return None
    for enc in ("utf-8", ansi_encoding):
        if not enc:
            continue
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode("latin1")


def _to_jsonable(obj: Any, omit_fields: tuple[str, ...] = ()) -> Any:
    if isinstance(obj, dict):
        return {
            k: _to_jsonable(v)
            for k, v in obj.items()
            if not str(k).startswith("_") and k not in omit_fields
        }
    if isinstance(obj, list):
        return [_to_jsonable(x) for x in obj]
    if isinstance(obj, (bytes, bytearray)):
        return {"b64": base64.b64encode(bytes(obj)).decode("ascii"), "len": len(obj)}
    return obj


ExtractorFn = Callable[[Any, bytes, str | None], ExtractedPayload | None]


def _extract_ole10native(
    parsed: Any, _raw_stream: bytes, ansi_encoding: str | None
) -> ExtractedPayload | None:
    if parsed is None or parsed.flags1 != 2:
        return None

    name, name_source = None, None
    u_label = _decode_utf16_field(parsed.u_label)
    u_temp = _decode_utf16_field(parsed.u_temp_path)
    u_orig = _decode_utf16_field(parsed.u_orig_path)

    if u_label:
        name, name_source = u_label, "ole10native.u_label"
    elif u_temp:
        name, name_source = posixpath.basename(u_temp.replace("\\", "/")), "ole10native.u_temp_path"
    elif u_orig:
        name, name_source = posixpath.basename(u_orig.replace("\\", "/")), "ole10native.u_orig_path"
    elif parsed.label_b:
        name, name_source = _decode_ansi(parsed.label_b, ansi_encoding), "ole10native.label_b"
    elif parsed.fname_b:
        name, name_source = _decode_ansi(parsed.fname_b, ansi_encoding), "ole10native.fname_b"

    return ExtractedPayload(name=name, name_source=name_source, data_blob=bytes(parsed.payload))


def _extract_contents(
    _parsed: Any, raw_stream: bytes, _ansi_encoding: str | None
) -> ExtractedPayload:
    return ExtractedPayload(name=None, name_source=None, data_blob=raw_stream)


PAYLOAD_EXTRACTORS: list[tuple[str, ExtractorFn]] = [
    ("\x01Ole10Native", _extract_ole10native),
    ("CONTENTS", _extract_contents),
]


def _ext_from_name(name: str | None) -> str | None:
    if not name:
        return None
    return posixpath.splitext(name)[1].lower() or None


def decode_attachment(
    entry_path: str,
    raw_bytes: bytes,
    *,
    ansi_encoding: str | None = "cp1255",
    store_raw_blob: bool = True,
    store_stream_blobs: bool = True,
) -> DecodedAttachment:
    """פענוח blob בינארי (OLE או קובץ גולמי) ל-DecodedAttachment."""
    entry_ext = _ext_from_name(posixpath.basename(entry_path))

    if not raw_bytes.startswith(OLE_MAGIC):
        return DecodedAttachment(
            is_ole=False,
            extractor="raw_file",
            declared_name=None,
            name_source=None,
            declared_ext=None if entry_ext == ".bin" else entry_ext,
            magic_ext=detect_magic_ext(raw_bytes),
            data_blob=raw_bytes,
            data_size=len(raw_bytes),
            data_sha256=hashlib.sha256(raw_bytes).hexdigest(),
            raw_blob=raw_bytes if store_raw_blob else None,
            streams=[],
        )

    streams: list[StreamRecord] = []
    top_level: dict[str, tuple[Any, bytes]] = {}

    with olefile.OleFileIO(io.BytesIO(raw_bytes)) as ole:
        for parts in ole.listdir(streams=True, storages=False):
            stream_bytes = ole.openstream(parts).read()
            leaf = parts[-1]
            parsed = None
            header_json = None

            spec_def = STREAM_SPECS.get(leaf)
            if spec_def is not None:
                try:
                    parsed = spec_def.spec.parse(stream_bytes)
                    header_json = json.dumps(
                        _to_jsonable(parsed, spec_def.omit_json_fields),
                        ensure_ascii=False,
                    )
                except Exception as exc:
                    header_json = json.dumps({"parse_error": f"{type(exc).__name__}: {exc}"})

            if len(parts) == 1:
                top_level[leaf] = (parsed, stream_bytes)

            streams.append(
                StreamRecord(
                    stream_path="/".join(parts),
                    size_bytes=len(stream_bytes),
                    header_json=header_json,
                    stream_blob=stream_bytes if store_stream_blobs else None,
                )
            )

    for stream_name, extractor_fn in PAYLOAD_EXTRACTORS:
        if stream_name in top_level:
            parsed, stream_bytes = top_level[stream_name]
            res = extractor_fn(parsed, stream_bytes, ansi_encoding)
            if res is not None:
                return DecodedAttachment(
                    is_ole=True,
                    extractor=stream_name.lstrip("\x01").lower(),
                    declared_name=res.name,
                    name_source=res.name_source,
                    declared_ext=_ext_from_name(res.name),
                    magic_ext=detect_magic_ext(res.data_blob),
                    data_blob=res.data_blob,
                    data_size=len(res.data_blob),
                    data_sha256=hashlib.sha256(res.data_blob).hexdigest(),
                    raw_blob=raw_bytes if store_raw_blob else None,
                    streams=streams,
                )

    return DecodedAttachment(
        is_ole=True,
        extractor="none",
        declared_name=None,
        name_source=None,
        declared_ext=None,
        magic_ext=None,
        data_blob=None,
        data_size=None,
        data_sha256=None,
        raw_blob=raw_bytes if store_raw_blob else None,
        streams=streams,
    )
src/xlsx2db/ole_reader.py
ללא openpyxl — stdlib בלבד (zipfile + ElementTree). ניתן לייבא לכל פרויקט שקורא xlsx ורוצה לדעת על OLE.

python
"""קריאת עוגני OLE מתוך קובץ xlsx — ללא openpyxl, ללא duckdb."""
from __future__ import annotations

import posixpath
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from urllib.parse import unquote


@dataclass(frozen=True, slots=True)
class OleAnchor:
    sheet_idx: int
    sheet_name: str
    r: int
    c: int
    row_off: int
    col_off: int
    ord: int
    emb_path: str
    icon_path: str | None
    prog_id: str
    dv_aspect: str


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _child(elem: ET.Element | None, name: str) -> ET.Element | None:
    return None if elem is None else next((c for c in elem if _local(c.tag) == name), None)


def _attr_by_local(elem: ET.Element, *names: str) -> str | None:
    return next((v for k, v in elem.attrib.items() if _local(k) in names), None)


def _rels(
    zf: zipfile.ZipFile, part: str, names: set[str]
) -> tuple[dict[str, tuple[str, str]], int]:
    d, b = posixpath.split(part)
    rp = posixpath.join(d, "_rels", f"{b}.rels")
    if rp not in names:
        return {}, 0
    internal: dict[str, tuple[str, str]] = {}
    external_count = 0
    for e in ET.fromstring(zf.read(rp)):
        if _local(e.tag) != "Relationship":
            continue
        if e.attrib.get("TargetMode") == "External":
            if e.attrib.get("Type", "").rsplit("/", 1)[-1] in ("oleObject", "package"):
                external_count += 1
            continue
        target = unquote(e.attrib["Target"]).replace("\\", "/")
        resolved = posixpath.normpath(posixpath.join(d, target)).lstrip("/")
        internal[e.attrib["Id"]] = (e.attrib["Type"].rsplit("/", 1)[-1], resolved)
    return internal, external_count


def _vml_map(
    zf: zipfile.ZipFile, sr: dict[str, tuple[str, str]], names: set[str]
) -> dict[str, tuple[int | None, int | None, int, int, str | None]]:
    out: dict[str, tuple[int | None, int | None, int, int, str | None]] = {}
    for tp, vp in sr.values():
        if tp != "vmlDrawing" or vp not in names:
            continue
        vr, _ = _rels(zf, vp, names)
        try:
            root = ET.fromstring(zf.read(vp))
        except ET.ParseError:
            continue
        for shape in root.iter():
            if _local(shape.tag) != "shape":
                continue
            r = c = None
            row_off = col_off = 0
            icon = None
            for desc in shape.iter():
                lt = _local(desc.tag)
                if lt == "Anchor" and desc.text:
                    nums = [int(x.strip()) for x in desc.text.split(",") if x.strip()]
                    if len(nums) >= 4:
                        c, col_off, r, row_off = nums[0] + 1, nums[1], nums[2] + 1, nums[3]
                elif lt == "imagedata":
                    rid = _attr_by_local(desc, "relid", "id")
                    if rid and rid in vr:
                        cand = vr[rid][1]
                        icon = cand if cand in names else None
            for attr_name in ("id", "spid"):
                val = _attr_by_local(shape, attr_name)
                if val:
                    out[val] = (r, c, row_off, col_off, icon)
    return out


def _iter_ole_objects(root: ET.Element) -> list[ET.Element]:
    """העדפת mc:Choice על פני mc:Fallback בתוך mc:AlternateContent."""
    found: list[ET.Element] = []

    def walk(elem: ET.Element) -> None:
        if _local(elem.tag) == "AlternateContent":
            choices = [c for c in elem if _local(c.tag) == "Choice"]
            chosen = next(
                (ch for ch in choices if any(_local(d.tag) == "oleObject" for d in ch.iter())),
                None,
            )
            if chosen is not None:
                walk(chosen)
            else:
                for fb in elem:
                    if _local(fb.tag) == "Fallback":
                        walk(fb)
            return
        if _local(elem.tag) == "oleObject":
            found.append(elem)
            return
        for ch in elem:
            walk(ch)

    walk(root)
    return found


def read_manifest(
    zf: zipfile.ZipFile,
) -> tuple[list[tuple[int, str]], list[OleAnchor], int]:
    """מחזיר (sheets, anchors, external_skipped)."""
    names = {i.filename for i in zf.infolist() if not i.is_dir()}
    root_rels, _ = _rels(zf, "", names)
    wb_path = next((t for tp, t in root_rels.values() if tp == "officeDocument"), None)
    if not wb_path or wb_path not in names:
        raise ValueError("officeDocument (workbook.xml) not found in xlsx")

    wb_root = ET.fromstring(zf.read(wb_path))
    wb_rels, _ = _rels(zf, wb_path, names)

    sheets: list[tuple[int, str]] = []
    raw_anchors: list[tuple] = []
    seq = 0
    external_skipped = 0

    for sheet_idx, sh in enumerate(
        (e for e in wb_root.iter() if _local(e.tag) == "sheet"), 1
    ):
        sname = sh.attrib["name"]
        sheets.append((sheet_idx, sname))
        wb_rid = _attr_by_local(sh, "id")
        if not wb_rid or wb_rid not in wb_rels:
            continue
        sp = wb_rels[wb_rid][1]
        if sp not in names:
            continue

        sr, ext_cnt = _rels(zf, sp, names)
        external_skipped += ext_cnt
        seen: set[str] = set()
        vm = None

        for o in _iter_ole_objects(ET.fromstring(zf.read(sp))):
            rid = _attr_by_local(o, "id")
            if (
                not rid
                or rid not in sr
                or rid in seen
                or sr[rid][0] not in ("oleObject", "package")
                or sr[rid][1] not in names
            ):
                continue

            opr = _child(o, "objectPr")
            fr = _child(_child(opr, "anchor"), "from")
            re_, ce_ = _child(fr, "row"), _child(fr, "col")
            ro_, co_ = _child(fr, "rowOff"), _child(fr, "colOff")

            r = int(re_.text) + 1 if re_ is not None and re_.text is not None else None
            c = int(ce_.text) + 1 if ce_ is not None and ce_.text is not None else None
            row_off = int(ro_.text) if ro_ is not None and ro_.text is not None else 0
            col_off = int(co_.text) if co_ is not None and co_.text is not None else 0

            icon_rid = _attr_by_local(opr, "id") if opr is not None else None
            icon = sr.get(icon_rid, (None, None))[1] if icon_rid else None
            icon = icon if icon in names else None

            if r is None or c is None or icon is None:
                vm = _vml_map(zf, sr, names) if vm is None else vm
                sid = o.attrib.get("shapeId", "")
                hit = vm.get(f"_x0000_s{sid}") or vm.get(sid)
                if hit:
                    hr, hc, hro, hco, hic = hit
                    if r is None:
                        r, row_off = hr, hro
                    if c is None:
                        c, col_off = hc, hco
                    icon = icon or hic

            if r is None or c is None:
                print(
                    f"[WARN] oleObject skipped (no position): sheet={sname} "
                    f"progId={o.attrib.get('progId', '')} target={sr[rid][1]}"
                )
                continue

            seen.add(rid)
            seq += 1
            raw_anchors.append((
                sheet_idx, sname, r, c, row_off, col_off, seq,
                sr[rid][1], icon, o.attrib.get("progId", ""), o.attrib.get("dvAspect", ""),
            ))

    raw_anchors.sort(key=lambda t: (t[0], t[2], t[3], t[4], t[5], t[6]))
    anchors = [
        OleAnchor(sidx, sname, r, c, ro, co, idx, emb, ic, prog, aspect)
        for idx, (sidx, sname, r, c, ro, co, _, emb, ic, prog, aspect) in enumerate(raw_anchors, 1)
    ]
    return sheets, anchors, external_skipped
src/xlsx2db/sheet_reader.py
python
"""קריאת תאי גיליון xlsx והסקת טיפוסים — openpyxl בלבד."""
from __future__ import annotations

import datetime
from dataclasses import dataclass
from typing import Any, Iterator

import openpyxl

from .ole_reader import OleAnchor


@dataclass(frozen=True, slots=True)
class SheetData:
    sheet_idx: int
    sheet_name: str
    columns: list[str]
    col_types: list[str]
    row_numbers: list[int]
    rows: list[list[Any]]
    ole_cols: list[int]
    mixed_cols: set[int]
    anchor_counts: dict[tuple[int, int], int]


def _normalize_cell(v: Any) -> Any:
    if v is None or v == "":
        return None
    if isinstance(
        v,
        (bool, int, float, datetime.datetime, datetime.date, datetime.time, datetime.timedelta),
    ):
        return v
    return str(v)


def _infer_duckdb_type(values: list[Any]) -> str:
    nn = [v for v in values if v is not None]
    if not nn:
        return "VARCHAR"
    if all(isinstance(v, bool) for v in nn):
        return "BOOLEAN"
    if all(isinstance(v, int) and not isinstance(v, bool) for v in nn):
        return "BIGINT" if all(-(2**63) <= v < 2**63 for v in nn) else "HUGEINT"
    if all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in nn):
        return "DOUBLE"
    if all(isinstance(v, datetime.datetime) and v.time() == datetime.time.min for v in nn):
        return "DATE"
    if all(isinstance(v, datetime.datetime) for v in nn):
        return "TIMESTAMP"
    if all(isinstance(v, datetime.date) and not isinstance(v, datetime.datetime) for v in nn):
        return "DATE"
    if all(isinstance(v, datetime.time) for v in nn):
        return "TIME"
    if all(isinstance(v, datetime.timedelta) for v in nn):
        return "INTERVAL"
    return "VARCHAR"


def _unique_cols(hdr: list[Any], mc: int) -> list[str]:
    used = {"_r"}
    out: list[str] = []
    for c in range(mc):
        raw = hdr[c] if c < len(hdr) else None
        base = (str(raw).strip() if raw not in (None, "") else "") or f"col_{c + 1}"
        nm, k = base, 2
        while nm.lower() in used:
            nm, k = f"{base}_{k}", k + 1
        used.add(nm.lower())
        out.append(nm)
    return out


def iter_sheet_tables(
    xlsx_path: str,
    sheets: list[tuple[int, str]],
    anchors: list[OleAnchor],
) -> Iterator[SheetData]:
    name_to_idx = {name: idx for idx, name in sheets}
    anchors_by_sheet: dict[int, list[OleAnchor]] = {}
    for a in anchors:
        anchors_by_sheet.setdefault(a.sheet_idx, []).append(a)

    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    try:
        for sname in wb.sheetnames:
            ws = wb[sname]
            if not hasattr(ws, "iter_rows"):
                continue
            sidx = name_to_idx[sname]
            so = anchors_by_sheet.get(sidx, [])
            rows: list[tuple[int, list[Any]]] = []
            empty_rows = 0
            for rnum, rv in enumerate(ws.iter_rows(values_only=True), 1):
                norm = [_normalize_cell(v) for v in rv]
                if any(v is not None for v in norm):
                    rows.append((rnum, norm))
                else:
                    empty_rows += 1
            if empty_rows and not rows:
                print(
                    f"[WARN] sheet '{sname}' has {empty_rows} rows but all values are None "
                    f"(formulas without cached values? open+save in Excel to populate)"
                )

            orows = {a.r for a in so}
            ocols = sorted({a.c for a in so})
            has_hdr = bool(rows) and (len(rows) > 1 or bool(orows)) and rows[0][0] not in orows
            hdr, body = (rows[0][1], rows[1:]) if has_hdr else ([], rows)
            body = sorted(body + [(r, []) for r in orows - {i for i, _ in body}], key=lambda x: x[0])

            mc = max([len(r) for _, r in rows] + ocols, default=0)
            cols = _unique_cols(hdr, mc)
            padded = [r + [None] * (mc - len(r)) for _, r in body]
            col_types = [_infer_duckdb_type([row[ci] for row in padded]) for ci in range(mc)]
            padded = [
                [
                    None if row[ci] is None else (str(row[ci]) if col_types[ci] == "VARCHAR" else row[ci])
                    for ci in range(mc)
                ]
                for row in padded
            ]
            mixed = {c for c in ocols if any(row[c - 1] is not None for row in padded)}

            counts: dict[tuple[int, int], int] = {}
            for a in so:
                counts[(a.r, a.c)] = counts.get((a.r, a.c), 0) + 1

            yield SheetData(
                sheet_idx=sidx,
                sheet_name=sname,
                columns=cols,
                col_types=col_types,
                row_numbers=[ri for ri, _ in body],
                rows=padded,
                ole_cols=ocols,
                mixed_cols=mixed,
                anchor_counts=counts,
            )
    finally:
        wb.close()
src/xlsx2db/duckdb_writer.py
python
"""כתיבה 1-ל-1 ל-DuckDB — duckdb בלבד."""
from __future__ import annotations

import posixpath
import zipfile
from dataclasses import dataclass

import duckdb

from .ole_formats import decode_attachment
from .ole_reader import OleAnchor, read_manifest
from .sheet_reader import iter_sheet_tables


def q_ident(name: str) -> str:
    return '"' + str(name).replace('"', '""') + '"'


@dataclass(frozen=True, slots=True)
class SheetCheck:
    sheet_idx: int
    sheet_name: str
    rows_exp: int
    objs_exp: int
    multi_cells: list[tuple[int, int, int]]
    ole_cols: list[tuple[int, str, bool]]


def convert_xlsx_to_duckdb(
    xlsx_path: str,
    db_path: str,
    *,
    ansi_encoding: str | None = "cp1255",
    store_raw_blob: bool = True,
    store_stream_blobs: bool = True,
) -> bool:
    internal = "_internal"
    att_fq = f"{internal}.attachments"
    str_fq = f"{internal}.ole_streams"

    with zipfile.ZipFile(xlsx_path) as zf:
        sheets, anchors, ext_skipped = read_manifest(zf)
        if ext_skipped:
            print(f"[INFO] skipped {ext_skipped} external linked oleObject(s)")

        checks: list[SheetCheck] = []
        stream_count = 0

        with duckdb.connect(db_path) as con:
            con.execute("BEGIN")
            try:
                con.execute(f"CREATE SCHEMA IF NOT EXISTS {internal}")
                con.execute(f"DROP TABLE IF EXISTS {str_fq}; DROP TABLE IF EXISTS {att_fq};")
                con.execute(
                    f"CREATE TABLE {att_fq}("
                    "id BIGINT PRIMARY KEY, "
                    "sheet_idx INT, sheet VARCHAR, r BIGINT, c INT, "
                    "row_off BIGINT, col_off BIGINT, ord INT, "
                    "declared_name VARCHAR, name_source VARCHAR, "
                    "source_entry VARCHAR, entry_name VARCHAR, "
                    "prog_id VARCHAR, dv_aspect VARCHAR, "
                    "is_ole BOOLEAN, extractor VARCHAR, "
                    "declared_ext VARCHAR, magic_ext VARCHAR, "
                    "icon_entry VARCHAR, icon_ext VARCHAR, icon_blob BLOB, "
                    "data_size BIGINT, data_sha256 VARCHAR, "
                    "data_blob BLOB, raw_blob BLOB)"
                )
                con.execute(
                    f"CREATE TABLE {str_fq}("
                    "attachment_id BIGINT, stream_path VARCHAR, "
                    "size_bytes BIGINT, header_json VARCHAR, stream_blob BLOB)"
                )

                for aid, anc in enumerate(anchors, 1):
                    raw_bytes = zf.read(anc.emb_path)
                    icon_bytes = zf.read(anc.icon_path) if anc.icon_path else None
                    icon_ext = posixpath.splitext(anc.icon_path)[1].lower() if anc.icon_path else None
                    dec = decode_attachment(
                        anc.emb_path,
                        raw_bytes,
                        ansi_encoding=ansi_encoding,
                        store_raw_blob=store_raw_blob,
                        store_stream_blobs=store_stream_blobs,
                    )
                    con.execute(
                        f"INSERT INTO {att_fq} VALUES ({','.join(['?'] * 25)})",
                        [
                            aid, anc.sheet_idx, anc.sheet_name, anc.r, anc.c,
                            anc.row_off, anc.col_off, anc.ord,
                            dec.declared_name, dec.name_source,
                            anc.emb_path, posixpath.basename(anc.emb_path),
                            anc.prog_id, anc.dv_aspect,
                            dec.is_ole, dec.extractor,
                            dec.declared_ext, dec.magic_ext,
                            anc.icon_path, icon_ext, icon_bytes,
                            dec.data_size, dec.data_sha256,
                            dec.data_blob, dec.raw_blob,
                        ],
                    )
                    if dec.streams:
                        con.executemany(
                            f"INSERT INTO {str_fq} VALUES (?,?,?,?,?)",
                            [
                                [aid, s.stream_path, s.size_bytes, s.header_json, s.stream_blob]
                                for s in dec.streams
                            ],
                        )
                        stream_count += len(dec.streams)

                for tbl in iter_sheet_tables(xlsx_path, sheets, anchors):
                    raw_tbl = f"{internal}.{q_ident(f'sheet_{tbl.sheet_idx}')}"
                    keep_data_idx = [
                        ci0
                        for ci0 in range(len(tbl.columns))
                        if (ci0 + 1) not in tbl.ole_cols or (ci0 + 1) in tbl.mixed_cols
                    ]
                    ddl = ['"_r" BIGINT'] + [
                        f"{q_ident(tbl.columns[ci0])} {tbl.col_types[ci0]}"
                        for ci0 in keep_data_idx
                    ]
                    con.execute(f"DROP TABLE IF EXISTS {raw_tbl}; CREATE TABLE {raw_tbl}({', '.join(ddl)})")

                    if tbl.rows:
                        ins_cols = ['"_r"'] + [q_ident(tbl.columns[ci0]) for ci0 in keep_data_idx]
                        data = [
                            [rn] + [row[ci0] for ci0 in keep_data_idx]
                            for rn, row in zip(tbl.row_numbers, tbl.rows)
                        ]
                        con.executemany(
                            f"INSERT INTO {raw_tbl}({', '.join(ins_cols)}) "
                            f"VALUES ({','.join(['?'] * len(ins_cols))})",
                            data,
                        )

                    sel = ['s."_r"']
                    joins: list[str] = []
                    ole_meta: list[tuple[int, str, bool]] = []
                    for ci, cn in enumerate(tbl.columns, 1):
                        if ci in tbl.ole_cols:
                            al = f"o_{ci}"
                            is_mix = ci in tbl.mixed_cols
                            ole_meta.append((ci, cn, is_mix))
                            joins.append(
                                f"LEFT JOIN ("
                                f"SELECT a.r, list(struct_pack("
                                f"id := a.id, "
                                f"name := a.declared_name, "
                                f"entry_name := a.entry_name, "
                                f"icon_ext := a.icon_ext, "
                                f"icon_blob := a.icon_blob, "
                                f"declared_ext := a.declared_ext, "
                                f"magic_ext := a.magic_ext, "
                                f"data_blob := a.data_blob"
                                f") ORDER BY a.ord) AS objs "
                                f"FROM {att_fq} a "
                                f"WHERE a.sheet_idx = {tbl.sheet_idx} AND a.c = {ci} "
                                f"GROUP BY a.r) {al} ON s.\"_r\" = {al}.r"
                            )
                            if is_mix:
                                sel.append(
                                    f"struct_pack(val := s.{q_ident(cn)}, ole := {al}.objs) AS {q_ident(cn)}"
                                )
                            else:
                                sel.append(f"{al}.objs AS {q_ident(cn)}")
                        else:
                            sel.append(f"s.{q_ident(cn)}")

                    vw_fq = f"main.{q_ident(tbl.sheet_name)}"
                    con.execute(
                        f"CREATE OR REPLACE VIEW {vw_fq} AS "
                        f"SELECT {', '.join(sel)} FROM {raw_tbl} s {' '.join(joins)}"
                    )
                    checks.append(
                        SheetCheck(
                            sheet_idx=tbl.sheet_idx,
                            sheet_name=tbl.sheet_name,
                            rows_exp=len(tbl.rows),
                            objs_exp=sum(tbl.anchor_counts.values()),
                            multi_cells=sorted(
                                (r, c, cnt) for (r, c), cnt in tbl.anchor_counts.items() if cnt > 1
                            ),
                            ole_cols=ole_meta,
                        )
                    )

                con.execute("COMMIT")
            except Exception:
                try:
                    con.execute("ROLLBACK")
                except Exception:
                    pass
                raise

    return verify_duckdb(db_path, anchors, checks, stream_count)


def verify_duckdb(
    db_path: str,
    anchors: list[OleAnchor],
    checks: list[SheetCheck],
    exp_streams: int,
) -> bool:
    exp_by_sheet: dict[int, dict[tuple[int, int], int]] = {}
    for a in anchors:
        d = exp_by_sheet.setdefault(a.sheet_idx, {})
        d[(a.r, a.c)] = d.get((a.r, a.c), 0) + 1

    with duckdb.connect(db_path, read_only=True) as con:
        att_n, dup_n = con.execute(
            "SELECT COUNT(*), COUNT(data_sha256) - COUNT(DISTINCT data_sha256) "
            "FROM _internal.attachments"
        ).fetchone()
        str_n = con.execute("SELECT COUNT(*) FROM _internal.ole_streams").fetchone()[0]
        print(
            f"attachments={att_n}/{len(anchors)} "
            f"ole_streams={str_n}/{exp_streams} "
            f"dup_content={dup_n} views={len(checks)}"
        )

        all_ok = (att_n == len(anchors)) and (str_n == exp_streams)
        for chk in checks:
            vw_fq = f"main.{q_ident(chk.sheet_name)}"
            rows_got = con.execute(f"SELECT COUNT(*) FROM {vw_fq}").fetchone()[0]
            got_rc: dict[tuple[int, int], int] = {}
            for ci, cn, is_mix in chk.ole_cols:
                expr = f"COALESCE(len({q_ident(cn)}{'.ole' if is_mix else ''}), 0)"
                for r, cnt in con.execute(f'SELECT "_r", {expr} FROM {vw_fq}').fetchall():
                    if cnt:
                        got_rc[(r, ci)] = cnt

            exp_rc = exp_by_sheet.get(chk.sheet_idx, {})
            bad = sorted(
                (r, c, exp_rc.get((r, c), 0), got_rc.get((r, c), 0))
                for r, c in set(exp_rc) | set(got_rc)
                if exp_rc.get((r, c), 0) != got_rc.get((r, c), 0)
            )
            objs_got = sum(got_rc.values())
            ok = (rows_got == chk.rows_exp) and (objs_got == chk.objs_exp) and not bad
            all_ok = all_ok and ok
            print(
                f"  [{'OK' if ok else 'MISMATCH'}] {chk.sheet_idx:2d}. {chk.sheet_name}: "
                f"rows={rows_got}/{chk.rows_exp}, objs={objs_got}/{chk.objs_exp}"
            )
            for r, c, e, g in bad:
                print(f"    [CELL_MISMATCH] row={r} col={c}: exp={e}, got={g}")
            for r, c, cnt in chk.multi_cells:
                print(f"    [INFO] row={r} col={c} has {cnt} objects")

    return all_ok
src/xlsx2db/sql_writer.py
חדש — כתיבה לכל מסד SQL דרך SQLAlchemy. ה-schema:

_internal_attachments + _internal_ole_streams — כמו DuckDB

טבלה לכל גיליון (<sheet_name>)

עמודות OLE ב-view/טבלה: JSON array של מזהי attachments ([1, 2, 3])

עמודה מעורבת: <col> = הערך, <col>__ole = JSON array של מזהים

python
"""כתיבה לכל מסד SQL דרך SQLAlchemy — schema מקביל ל-DuckDB."""
from __future__ import annotations

import posixpath
import zipfile
from typing import Any

from sqlalchemy import (
    BigInteger, Boolean, Column, Date, DateTime, Float, Integer,
    Interval, JSON, LargeBinary, MetaData, String, Table, Time, create_engine,
)
from sqlalchemy.dialects import mysql

from .ole_formats import decode_attachment
from .ole_reader import read_manifest
from .sheet_reader import iter_sheet_tables

_INTERNAL_PREFIX = "_internal_"
_BLOB = LargeBinary().with_variant(mysql.LONGBLOB(), "mysql")

_TYPE_MAP = {
    "VARCHAR": String,
    "BIGINT": BigInteger,
    "HUGEINT": BigInteger,
    "DOUBLE": Float,
    "BOOLEAN": Boolean,
    "TIMESTAMP": DateTime,
    "DATE": Date,
    "TIME": Time,
    "INTERVAL": Interval,
}


def _sql_type(duckdb_type: str):
    return _TYPE_MAP.get(duckdb_type, String)


def _make_internal_tables(meta: MetaData) -> tuple[Table, Table]:
    att = Table(
        f"{_INTERNAL_PREFIX}attachments",
        meta,
        Column("id", BigInteger, primary_key=True),
        Column("sheet_idx", Integer),
        Column("sheet", String),
        Column("r", BigInteger),
        Column("c", Integer),
        Column("row_off", BigInteger),
        Column("col_off", BigInteger),
        Column("ord", Integer),
        Column("declared_name", String),
        Column("name_source", String),
        Column("source_entry", String),
        Column("entry_name", String),
        Column("prog_id", String),
        Column("dv_aspect", String),
        Column("is_ole", Boolean),
        Column("extractor", String),
        Column("declared_ext", String),
        Column("magic_ext", String),
        Column("icon_entry", String),
        Column("icon_ext", String),
        Column("icon_blob", _BLOB),
        Column("data_size", BigInteger),
        Column("data_sha256", String),
        Column("data_blob", _BLOB),
        Column("raw_blob", _BLOB),
    )
    strm = Table(
        f"{_INTERNAL_PREFIX}ole_streams",
        meta,
        Column("attachment_id", BigInteger),
        Column("stream_path", String),
        Column("size_bytes", BigInteger),
        Column("header_json", String),
        Column("stream_blob", _BLOB),
    )
    return att, strm


def convert_xlsx_to_sql(
    xlsx_path: str,
    db_uri: str,
    *,
    ansi_encoding: str | None = "cp1255",
    store_raw_blob: bool = True,
    store_stream_blobs: bool = True,
    echo: bool = False,
    batch_size: int = 500,
) -> bool:
    """המרת xlsx למסד SQL. db_uri = SQLAlchemy URL."""
    engine = create_engine(db_uri, echo=echo, future=True)

    with zipfile.ZipFile(xlsx_path) as zf:
        sheets, anchors, ext_skipped = read_manifest(zf)
        if ext_skipped:
            print(f"[INFO] skipped {ext_skipped} external linked oleObject(s)")

        meta = MetaData()
        att_table, str_table = _make_internal_tables(meta)
        att_table.drop(engine, checkfirst=True)
        str_table.drop(engine, checkfirst=True)
        meta.create_all(engine)

        att_rows: list[dict] = []
        str_rows: list[dict] = []
        aid_by_cell: dict[tuple[int, int, int], list[int]] = {}

        def _flush_att() -> None:
            nonlocal att_rows, str_rows
            if not att_rows:
                return
            with engine.begin() as conn:
                conn.execute(att_table.insert(), att_rows)
                if str_rows:
                    conn.execute(str_table.insert(), str_rows)
            att_rows, str_rows = [], []

        for aid, anc in enumerate(anchors, 1):
            raw_bytes = zf.read(anc.emb_path)
            icon_bytes = zf.read(anc.icon_path) if anc.icon_path else None
            icon_ext = (
                posixpath.splitext(anc.icon_path)[1].lower() if anc.icon_path else None
            )
            dec = decode_attachment(
                anc.emb_path,
                raw_bytes,
                ansi_encoding=ansi_encoding,
                store_raw_blob=store_raw_blob,
                store_stream_blobs=store_stream_blobs,
            )
            att_rows.append({
                "id": aid,
                "sheet_idx": anc.sheet_idx,
                "sheet": anc.sheet_name,
                "r": anc.r,
                "c": anc.c,
                "row_off": anc.row_off,
                "col_off": anc.col_off,
                "ord": anc.ord,
                "declared_name": dec.declared_name,
                "name_source": dec.name_source,
                "source_entry": anc.emb_path,
                "entry_name": posixpath.basename(anc.emb_path),
                "prog_id": anc.prog_id,
                "dv_aspect": anc.dv_aspect,
                "is_ole": dec.is_ole,
                "extractor": dec.extractor,
                "declared_ext": dec.declared_ext,
                "magic_ext": dec.magic_ext,
                "icon_entry": anc.icon_path,
                "icon_ext": icon_ext,
                "icon_blob": icon_bytes,
                "data_size": dec.data_size,
                "data_sha256": dec.data_sha256,
                "data_blob": dec.data_blob,
                "raw_blob": dec.raw_blob,
            })
            for s in dec.streams:
                str_rows.append({
                    "attachment_id": aid,
                    "stream_path": s.stream_path,
                    "size_bytes": s.size_bytes,
                    "header_json": s.header_json,
                    "stream_blob": s.stream_blob,
                })
            aid_by_cell.setdefault((anc.sheet_idx, anc.r, anc.c), []).append(aid)
            if len(att_rows) >= batch_size:
                _flush_att()
        _flush_att()

        for tbl in iter_sheet_tables(xlsx_path, sheets, anchors):
            if tbl.sheet_name.startswith(_INTERNAL_PREFIX):
                raise ValueError(
                    f"sheet '{tbl.sheet_name}' collides with internal prefix "
                    f"'{_INTERNAL_PREFIX}'"
                )

            sheet_cols: list[Column] = [Column("_r", BigInteger, primary_key=True)]
            for ci0, (cn, ct) in enumerate(zip(tbl.columns, tbl.col_types)):
                ci = ci0 + 1
                is_ole_only = ci in tbl.ole_cols and ci not in tbl.mixed_cols
                is_mixed = ci in tbl.mixed_cols
                if is_ole_only:
                    sheet_cols.append(Column(cn, JSON))
                elif is_mixed:
                    sheet_cols.append(Column(cn, _sql_type(ct)))
                    sheet_cols.append(Column(f"{cn}__ole", JSON))
                else:
                    sheet_cols.append(Column(cn, _sql_type(ct)))

            sheet_table = Table(tbl.sheet_name, MetaData(), *sheet_cols)
            sheet_table.drop(engine, checkfirst=True)
            sheet_table.create(engine)

            rows: list[dict] = []
            for rn, row in zip(tbl.row_numbers, tbl.rows):
                row_dict: dict[str, Any] = {"_r": rn}
                for ci0, cn in enumerate(tbl.columns):
                    ci = ci0 + 1
                    val = row[ci0]
                    is_ole_only = ci in tbl.ole_cols and ci not in tbl.mixed_cols
                    is_mixed = ci in tbl.mixed_cols
                    ids = aid_by_cell.get((tbl.sheet_idx, rn, ci))
                    if is_ole_only:
                        row_dict[cn] = ids if ids else None
                    elif is_mixed:
                        row_dict[cn] = val
                        row_dict[f"{cn}__ole"] = ids if ids else None
                    else:
                        row_dict[cn] = val
                rows.append(row_dict)
                if len(rows) >= batch_size:
                    with engine.begin() as conn:
                        conn.execute(sheet_table.insert(), rows)
                    rows = []
            if rows:
                with engine.begin() as conn:
                    conn.execute(sheet_table.insert(), rows)

    return True
src/xlsx2db/__init__.py
python
"""xlsx2db — המרת Excel (xlsx) עם OLE ל-DuckDB או לכל מסד SQL."""
from __future__ import annotations

from .ole_formats import DecodedAttachment, decode_attachment, detect_magic_ext
from .ole_reader import OleAnchor, read_manifest
from .sheet_reader import SheetData, iter_sheet_tables

__all__ = [
    "DecodedAttachment",
    "OleAnchor",
    "SheetData",
    "convert",
    "decode_attachment",
    "detect_magic_ext",
    "iter_sheet_tables",
    "read_manifest",
    "to_duckdb",
    "to_sql",
]


def convert(xlsx_path: str, target: str, **kwargs) -> bool:
    """נקודת כניסה מאוחדת.

    target:
        - *.duckdb / *.ddb  → DuckDB
        - SQLAlchemy URL     → SQL (postgresql://, mysql://, sqlite:///...)
    """
    if target.endswith((".duckdb", ".ddb")):
        return to_duckdb(xlsx_path, target, **kwargs)
    return to_sql(xlsx_path, target, **kwargs)


def to_duckdb(xlsx_path: str, db_path: str, **kwargs) -> bool:
    from .duckdb_writer import convert_xlsx_to_duckdb
    return convert_xlsx_to_duckdb(xlsx_path, db_path, **kwargs)


def to_sql(xlsx_path: str, db_uri: str, **kwargs) -> bool:
    from .sql_writer import convert_xlsx_to_sql
    return convert_xlsx_to_sql(xlsx_path, db_uri, **kwargs)
src/xlsx2db/cli.py
python
"""CLI להמרת xlsx ל-DuckDB או SQL."""
from __future__ import annotations

import argparse
import sys


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Universal Excel (xlsx) → DuckDB / SQL converter"
    )
    parser.add_argument("input_xlsx", help="Path to source .xlsx file")
    parser.add_argument(
        "target",
        help=(
            "Output: *.duckdb/*.ddb (DuckDB) or SQLAlchemy URL "
            "(postgresql://..., mysql://..., sqlite:///path)"
        ),
    )
    parser.add_argument(
        "--ansi-encoding", default="cp1255",
        help="Fallback encoding for non-UTF16 Ole10Native ANSI names",
    )
    parser.add_argument("--no-raw-blob", action="store_true")
    parser.add_argument("--no-stream-blobs", action="store_true")
    parser.add_argument("--echo", action="store_true", help="SQLAlchemy echo SQL")
    args = parser.parse_args()

    kwargs = {
        "ansi_encoding": args.ansi_encoding or None,
        "store_raw_blob": not args.no_raw_blob,
        "store_stream_blobs": not args.no_stream_blobs,
    }

    if args.target.endswith((".duckdb", ".ddb")):
        from .duckdb_writer import convert_xlsx_to_duckdb
        ok = convert_xlsx_to_duckdb(args.input_xlsx, args.target, **kwargs)
    else:
        from .sql_writer import convert_xlsx_to_sql
        kwargs["echo"] = args.echo
        ok = convert_xlsx_to_sql(args.input_xlsx, args.target, **kwargs)
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
run.ps1
powershell
param(
    [Parameter(Mandatory = $true)][string]$InputXlsx,
    [Parameter(Mandatory = $true)][string]$Target,
    [switch]$Install,
    [switch]$InstallPostgres,
    [switch]$InstallMysql,
    [string]$AnsiEncoding = "cp1255",
    [switch]$NoRawBlob,
    [switch]$NoStreamBlobs,
    [switch]$Echo
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$env:PYTHONUTF8 = "1"
$env:PYTHONIOENCODING = "utf-8"

if ($Install) {
    python -m pip install -U olefile construct openpyxl duckdb "SQLAlchemy>=2"
}
if ($InstallPostgres) {
    python -m pip install -U "psycopg[binary]>=3.1"
}
if ($InstallMysql) {
    python -m pip install -U "pymysql>=1.1"
}

$pyArgs = @("-m", "xlsx2db.cli", $InputXlsx, $Target, "--ansi-encoding", $AnsiEncoding)
if ($NoRawBlob)     { $pyArgs += "--no-raw-blob" }
if ($NoStreamBlobs) { $pyArgs += "--no-stream-blobs" }
if ($Echo)          { $pyArgs += "--echo" }

python @pyArgs
exit $LASTEXITCODE
README.md (קצר, למה שב-REPO)
markdown
# xlsx2db

Excel (xlsx) → DuckDB / SQL converter with OLE forensics.

## Install (dev)

```powershell
python -m pip install -e .
Usage
powershell
# DuckDB
.\run.ps1 -InputXlsx data.xlsx -Target out.duckdb -Install

# SQL (SQLAlchemy URL)
.\run.ps1 -InputXlsx data.xlsx -Target "sqlite:///out.db" -Install
.\run.ps1 -InputXlsx data.xlsx -Target "postgresql+psycopg://user:pass@host/db" -Install -InstallPostgres
python
import xlsx2db
xlsx2db.convert("data.xlsx", "out.duckdb")
xlsx2db.convert("data.xlsx", "sqlite:///out.db")

# ספריות בודדות
from xlsx2db.ole_formats import decode_attachment      # פענוח OLE (אוניברסלי, בלי xlsx)
from xlsx2db.ole_reader import read_manifest           # קריאת עוגני OLE מ-xlsx (stdlib בלבד!)
from xlsx2db.sheet_reader import iter_sheet_tables     # קריאת תאי גיליון
Schema
DuckDB
main."<sheet>" — view לכל גיליון (עמודות OLE: STRUCT[] מלא)

_internal.attachments — מטא-דאטה + blobs

_internal.ole_streams — זרמים פנימיים

_internal.sheet_N — טבלאות גולמיות עם _r

SQL (SQLAlchemy)
<sheet> — טבלה לכל גיליון

עמודת OLE טהורה: JSON array של attachment_id

עמודה מעורבת: <col> = ערך, <col>__ole = JSON array של attachment_id

_internal_attachments, _internal_ole_streams — כמו DuckDB

לספריות אחרות (reuse)
ole_formats.py — אפס תלויות ב-xlsx/DuckDB/SQL. כלי פורנזי כלשהו יכול from xlsx2db.ole_formats import decode_attachment בלי openpyxl, duckdb או SQLAlchemy מותקנים.

ole_reader.py — stdlib בלבד (zipfile + ElementTree). לא תלוי ב-openpyxl.

text

---

## סיכום השינויים

| קובץ | פעולה | הערות |
|---|---|---|
| `ole_formats.py` | נשמר | ללא שינוי לוגי; אוניברסלי |
| `xlsx_reader.py` → `ole_reader.py` | **פוצל** | הוסר openpyxl! נשאר stdlib בלבד + אזהרה על oleObject בלי מיקום |
| `xlsx_reader.py` → `sheet_reader.py` | **פוצל** | נשאר openpyxl; שודרג `_infer_duckdb_type` ל-DATE אמיתי; אזהרה על גיליון עם נוסחאות ללא cached values |
| `db_writer.py` → `duckdb_writer.py` | **שונה שם** | imports יחסיים |
| `sql_writer.py` | **חדש** | SQLAlchemy; LONGBLOB ל-MySQL |
| `__init__.py` | **חדש** | API ציבורי + `convert()` |
| `run.py` → `cli.py` | **שונה שם** | תומך גם ב-SQL URLs |
| `pyproject.toml` | **חדש** | |
| `run.ps1` | **עודכן** | תומך גם ב-SQL + `-InstallPostgres/-InstallMysql` |
| `README.md` | **חדש** | |

**מה שהשגת:** עכשיו יש לך 5 ספריות אוניברסליות. `ole_formats` ו-`ole_reader` ניתנות לייבוא בכל פרויקט עתידי — גם כזה שלא קשור ל-DuckDB או ל-SQL. `duckdb_writer` ו-`sql_writer` הן שתי "קצוות" שמשתמשות באותן ספריות בסיס. `convert()` מאפשר החלפה בין המסדים בשורה אחת.
