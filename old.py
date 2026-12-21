זה הקוד שלי :

import datetime, io, posixpath, re, struct, sys, zipfile
import xml.etree.ElementTree as ET
from urllib.parse import unquote
import duckdb, olefile, openpyxl

M = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
P = "{http://schemas.openxmlformats.org/package/2006/relationships}"

q  = lambda s: '"' + str(s).replace('"', '""') + '"'
qs = lambda s: "'" + str(s).replace("'", "''") + "'"

OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
BIDI_RE = re.compile(r"[\u200e\u200f\u202a-\u202e\u2066-\u2069\ufeff]")
HEB_RE = re.compile(r"[\u0590-\u05ff]")


def nz(v):
    if v is None or v == "":
        return None
    if isinstance(v, (bool, int, float, datetime.datetime, datetime.date, datetime.time)):
        return v
    return str(v)


def infer_sql_type(values):
    non_null = [v for v in values if v is not None]
    if not non_null:
        return "VARCHAR"
    if all(isinstance(v, bool) for v in non_null):
        return "BOOLEAN"
    if all(isinstance(v, int) and not isinstance(v, bool) for v in non_null):
        return "BIGINT" if all(-(2**63) <= v < (2**63) for v in non_null) else "HUGEINT"
    if all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in non_null):
        return "DOUBLE"
    if all(isinstance(v, datetime.datetime) for v in non_null):
        return "TIMESTAMP"
    if all(isinstance(v, datetime.date) and not isinstance(v, datetime.datetime) for v in non_null):
        return "DATE"
    if all(isinstance(v, datetime.time) for v in non_null):
        return "TIME"
    return "VARCHAR"


def _emf_caption_name(emf_bytes, expected_ext=None):
    if not emf_bytes:
        return None
    pos, by_y = 0, {}
    while pos + 8 <= len(emf_bytes):
        rtype, rsize = struct.unpack_from("<II", emf_bytes, pos)
        if rsize < 8 or pos + rsize > len(emf_bytes):
            break
        if rtype == 84 and rsize >= 76:
            x, y = struct.unpack_from("<ii", emf_bytes, pos + 36)
            nchars, offstr = struct.unpack_from("<II", emf_bytes, pos + 44)
            if nchars > 0 and offstr > 0 and pos + offstr + nchars * 2 <= pos + rsize:
                s = emf_bytes[pos + offstr:pos + offstr + nchars * 2].decode("utf-16le", errors="ignore")
                if s:
                    by_y.setdefault(y, []).append((x, s))
        elif rtype == 14:
            break
        pos += rsize
    if not by_y:
        return None
    has_heb = any(HEB_RE.search(s) for items in by_y.values() for _, s in items)
    for rev in ((True, False) if has_heb else (False, True)):
        lines = [
            "".join(s for _, s in sorted(by_y[y], key=lambda t: (-t[0] if rev else t[0])))
            for y in sorted(by_y)
        ]
        cand = BIDI_RE.sub("", "".join(lines)).strip()
        if not expected_ext or cand.lower().endswith(expected_ext.lower()):
            if cand and cand.lower() not in ("adobe acrobat document", "acrobat document"):
                return cand
    return None


def _parse_ole10native(raw):
    if len(raw) < 10:
        return None, None
    p = 6
    e1 = raw.find(b"\x00", p)
    if e1 < 0:
        return None, None
    label_b = raw[p:e1]; p = e1 + 1
    e2 = raw.find(b"\x00", p)
    if e2 < 0:
        return None, None
    fname_b = raw[p:e2]; p = e2 + 1
    if p + 8 > len(raw):
        return None, None
    p += 4
    cmd_sz = struct.unpack_from("<I", raw, p)[0]; p += 4 + cmd_sz
    if p + 4 > len(raw):
        return None, None
    act_sz = struct.unpack_from("<I", raw, p)[0]; p += 4
    if p + act_sz > len(raw):
        return None, None
    payload = raw[p:p + act_sz]; p += act_sz

    u_fname = u_label = None
    if p + 4 <= len(raw):
        uf_n = struct.unpack_from("<I", raw, p)[0]; p += 4
        if p + uf_n * 2 <= len(raw):
            u_fname = raw[p:p + uf_n * 2].decode("utf-16le", errors="replace").rstrip("\x00")
            p += uf_n * 2
            if p + 4 <= len(raw):
                ul_n = struct.unpack_from("<I", raw, p)[0]; p += 4
                if p + ul_n * 2 <= len(raw):
                    u_label = raw[p:p + ul_n * 2].decode("utf-16le", errors="replace").rstrip("\x00")

    name = u_label or (posixpath.basename(u_fname.replace("\\", "/")) if u_fname else None)
    if not name:
        raw_nm = label_b or fname_b
        for enc in ("cp1255", "utf-8", "latin1"):
            try:
                name = raw_nm.decode(enc)
                break
            except UnicodeDecodeError:
                pass
    return name, payload


def decode_ole(emb_path, raw_bytes, emf_bytes=None):
    zip_name = posixpath.basename(emb_path)
    zip_ext = posixpath.splitext(zip_name)[1].lower()
    if raw_bytes[:8] != OLE_MAGIC:
        cap = _emf_caption_name(emf_bytes, zip_ext)
        return cap or zip_name, zip_ext, raw_bytes, "raw_non_ole"
    with olefile.OleFileIO(io.BytesIO(raw_bytes)) as ole:
        if ole.exists(["\x01Ole10Native"]):
            nm, payload = _parse_ole10native(ole.openstream(["\x01Ole10Native"]).read())
            if payload is not None:
                ext = posixpath.splitext(nm or "")[1].lower() or zip_ext
                return nm or zip_name, ext, payload, "ole10native"
        if ole.exists(["CONTENTS"]):
            payload = ole.openstream(["CONTENTS"]).read()
            if payload.startswith(b"%PDF"):
                cap = _emf_caption_name(emf_bytes, ".pdf")
                if cap:
                    return cap, ".pdf", payload, "ole_contents_pdf_emf_name"
                return f"{posixpath.splitext(zip_name)[0]}.pdf", ".pdf", payload, "ole_contents_pdf_no_name"
            return zip_name, zip_ext, payload, "ole_contents_other"
    return zip_name, zip_ext, raw_bytes, "ole_unknown"


def _find(elem, local):
    """מחזיר את הילד הראשון של elem שתגיתו מסתיימת ב-local, או None."""
    if elem is None:
        return None
    return next((x for x in elem if x.tag.endswith(local)), None)


def rels(zf, part, names):
    d, b = posixpath.split(part)
    rp = posixpath.join(d, "_rels", f"{b}.rels")
    if rp not in names:
        return {}
    return {
        e.attrib["Id"]: (
            e.attrib["Type"].split("/")[-1],
            posixpath.normpath(
                posixpath.join(d, unquote(e.attrib["Target"]))
            ).lstrip("/"),
        )
        for e in ET.fromstring(zf.read(rp)).findall(f"{P}Relationship")
        if e.attrib.get("TargetMode") != "External"
    }


def vml_map(zf, sr, names):
    out = {}
    for tp, vp in sr.values():
        if tp != "vmlDrawing" or vp not in names:
            continue
        vr = rels(zf, vp, names)
        txt = zf.read(vp).decode("utf-8", errors="replace")
        for sh in re.finditer(r"<v:shape\b([^>]*)>(.*?)</v:shape>", txt, re.S):
            a, b = sh.group(1), sh.group(2)
            anc = re.search(r"<x:Anchor>([^<]+)</x:Anchor>", b)
            img = re.search(
                r"<v:imagedata\b[^>]*?(?:o:relid|r:id)=[\"']([^\"']+)[\"']", b
            )
            nums = [int(x.strip()) for x in anc.group(1).split(",")] if anc else []
            rc = (nums[2] + 1, nums[0] + 1) if len(nums) >= 4 else (None, None)
            ic = vr.get(img.group(1), (None, None))[1] if img else None
            for k in re.findall(r"(?:\bid|o:spid)=[\"']([^\"']+)[\"']", a):
                out[k] = (rc[0], rc[1], ic if ic in names else None)
    return out


def clean_cols(hdr, mc):
    used, out = {"_r"}, []
    for c in range(mc):
        raw = hdr[c] if c < len(hdr) else None
        base = str(raw).strip() if raw not in (None, "") else ""
        base = base or f"col_{c+1}"
        nm, k = base, 2
        while nm.lower() in used:
            nm, k = f"{base}_{k}", k + 1
        used.add(nm.lower())
        out.append(nm)
    return out


def convert(xlsx, db):
    wb = openpyxl.load_workbook(xlsx, read_only=True, data_only=True)
    try:
        with zipfile.ZipFile(xlsx) as zf, duckdb.connect(db) as con:
            infos = {i.filename: i for i in zf.infolist() if not i.is_dir()}
            names = set(infos)

            # קוראים פעם אחת את workbook.xml ומשתמשים גם ל-XML וגם ל-archive
            wb_xml = zf.read("xl/workbook.xml")
            wb_root = ET.fromstring(wb_xml)
            wb_r = rels(zf, "xl/workbook.xml", names)

            con.execute("BEGIN")
            try:
                con.execute(
                    "DROP SCHEMA IF EXISTS final CASCADE;"
                    "DROP SCHEMA IF EXISTS raw CASCADE;"
                )
                con.execute("CREATE SCHEMA raw; CREATE SCHEMA final;")
                con.execute(
                    "CREATE TABLE raw.archive("
                    "path VARCHAR PRIMARY KEY, size_bytes BIGINT, data BLOB)"
                )
                con.execute(
                    "CREATE TABLE raw.obj_map("
                    "sheet VARCHAR, r INT, c INT, ord INT, "
                    "emb VARCHAR, icon VARCHAR, prog VARCHAR, "
                    "real_name VARCHAR, real_ext VARCHAR, "
                    "decoded_blob BLOB, unpack_status VARCHAR)"
                )
                for p, info in infos.items():
                    data = wb_xml if p == "xl/workbook.xml" else zf.read(p)
                    con.execute(
                        "INSERT INTO raw.archive VALUES (?,?,?)",
                        [p, info.file_size, data],
                    )

                objs, seq = {}, 0
                for sh in wb_root.findall(f".//{M}sheet"):
                    sn = sh.attrib["name"]
                    sp = wb_r.get(sh.attrib.get(f"{R}id"), (None, None))[1]
                    if sp not in names:
                        continue
                    sr, seen, vm = rels(zf, sp, names), set(), None
                    for o in ET.fromstring(zf.read(sp)).findall(f".//{M}oleObject"):
                        rid = o.attrib.get(f"{R}id")
                        if (
                            rid not in sr
                            or rid in seen
                            or sr[rid][0] not in ("oleObject", "package")
                            or sr[rid][1] not in names
                        ):
                            continue
                        opr = o.find(f"{M}objectPr")
                        anc = _find(opr, "anchor")
                        fr = _find(anc, "from")
                        re_ = _find(fr, "row")
                        ce_ = _find(fr, "col")
                        r = int(re_.text) + 1 if re_ is not None else None
                        c = int(ce_.text) + 1 if ce_ is not None else None
                        ic = (
                            sr.get(opr.attrib.get(f"{R}id"), (None, None))[1]
                            if opr is not None
                            else None
                        )
                        ic = ic if ic in names else None

                        # fallback: אובייקטים ישנים שעוגנים דרך VML
                        if r is None or c is None or ic is None:
                            vm = vml_map(zf, sr, names) if vm is None else vm
                            sid = o.attrib.get("shapeId", "")
                            hit = vm.get(f"_x0000_s{sid}") or vm.get(sid)
                            if hit:
                                r = r if r is not None else hit[0]
                                c = c if c is not None else hit[1]
                                ic = ic if ic is not None else hit[2]

                        if r is None or c is None:
                            continue
                        seen.add(rid)
                        seq += 1
                        objs.setdefault(sn, []).append((r, c))

                        emb_path = sr[rid][1]
                        emf_b = zf.read(ic) if ic and ic.lower().endswith(".emf") else None
                        real_name, real_ext, dec_blob, unpack_status = decode_ole(
                            emb_path, zf.read(emb_path), emf_b
                        )
                        con.execute(
                            "INSERT INTO raw.obj_map VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                            [sn, r, c, seq, emb_path, ic, o.attrib.get("progId", ""),
                             real_name, real_ext, dec_blob, unpack_status],
                        )

                loaded, used_raw = [], {"archive", "obj_map"}
                for nm in wb.sheetnames:
                    ws = wb[nm]
                    if not hasattr(ws, "iter_rows"):
                        continue
                    so = objs.get(nm, [])
                    rows = [
                        (i, [nz(v) for v in rv])
                        for i, rv in enumerate(ws.iter_rows(values_only=True), 1)
                        if any(nz(v) is not None for v in rv)
                    ]
                    orows = {r for r, _ in so}
                    ocols = sorted({c for _, c in so})
                    has_hdr = (
                        bool(rows)
                        and (len(rows) > 1 or bool(orows))
                        and rows[0][0] not in orows
                    )
                    hdr, body = (rows[0][1], rows[1:]) if has_hdr else ([], rows)
                    body = sorted(
                        body
                        + [(r, []) for r in orows - {i for i, _ in body}],
                        key=lambda x: x[0],
                    )
                    mc = max([len(r) for _, r in rows] + ocols, default=0)
                    cols = clean_cols(hdr, mc)
                    raw_vals = [[ri] + r + [None] * (mc - len(r)) for ri, r in body]
                    col_types = [
                        infer_sql_type([v[ci] for v in raw_vals])
                        for ci in range(1, mc + 1)
                    ]
                    vals = [
                        [v[0]] + [
                            None if v[ci] is None
                            else (str(v[ci]) if col_types[ci - 1] == "VARCHAR" else v[ci])
                            for ci in range(1, mc + 1)
                        ]
                        for v in raw_vals
                    ]

                    rt = nm
                    while rt.lower() in used_raw:
                        rt = f"_s_{rt}"
                    used_raw.add(rt.lower())
                    col_defs = ", ".join(f"{q(c)} {t}" for c, t in zip(cols, col_types))
                    con.execute(
                        f"CREATE TABLE raw.{q(rt)}(_r INT{', ' + col_defs if col_defs else ''})"
                    )
                    if vals:
                        con.executemany(
                            f"INSERT INTO raw.{q(rt)} VALUES "
                            f"({','.join(['?'] * (mc + 1))})",
                            vals,
                        )

                    mixed = {c for c in ocols
                             if any(v[c] is not None for v in vals)}
                    sel, joins = ["s._r"], []
                    for ci, cn in enumerate(cols, 1):
                        if ci in ocols:
                            al = f"o_{ci}"
                            joins.append(
                                f"LEFT JOIN ("
                                f"SELECT m.r, list(struct_pack("
                                f"file_name := coalesce(m.real_name, regexp_extract(m.emb, '[^/]+$')), "
                                f"ext := coalesce(m.real_ext, lower(regexp_extract(m.emb, '\\.[^./]+$'))), "
                                f"source_entry := m.emb, "
                                f"prog_id := m.prog, "
                                f"unpack_status := m.unpack_status, "
                                f"icon_ext := lower(regexp_extract(coalesce(m.icon, ''), '\\.[^./]+$')), "
                                f"icon_blob := ai.data, raw_blob := ar.data, decoded_blob := m.decoded_blob"
                                f") ORDER BY m.ord) AS objs "
                                f"FROM raw.obj_map m "
                                f"LEFT JOIN raw.archive ar ON ar.path = m.emb "
                                f"LEFT JOIN raw.archive ai ON ai.path = m.icon "
                                f"WHERE m.sheet = {qs(nm)} AND m.c = {ci} "
                                f"GROUP BY m.r) {al} ON s._r = {al}.r"
                            )
                            if ci in mixed:
                                sel.append(
                                    f"struct_pack(val := s.{q(cn)}, "
                                    f"ole := {al}.objs) AS {q(cn)}"
                                )
                            else:
                                sel.append(f"{al}.objs AS {q(cn)}")
                        else:
                            sel.append(f"s.{q(cn)}")

                    con.execute(
                        f"CREATE VIEW final.{q(nm)} AS "
                        f"SELECT {', '.join(sel)} "
                        f"FROM raw.{q(rt)} s {' '.join(joins)}"
                    )
                    loaded.append((
                        nm, len(body), len(so),
                        [(cols[ci - 1], ci in mixed) for ci in ocols],
                    ))
                con.execute("COMMIT")
            except Exception:
                try:
                    con.execute("ROLLBACK")
                except Exception:
                    pass
                raise

            print(
                f"archive="
                f"{con.execute('SELECT COUNT(*) FROM raw.archive').fetchone()[0]} "
                f"obj_map="
                f"{con.execute('SELECT COUNT(*) FROM raw.obj_map').fetchone()[0]} "
                f"views={len(loaded)}"
            )
            for nm, er, eo, ocols in loaded:
                gr = con.execute(
                    f"SELECT COUNT(*) FROM final.{q(nm)}"
                ).fetchone()[0]
                go = sum(
                    con.execute(
                        f"SELECT COALESCE(SUM(len("
                        f"{q(cn)}{'.ole' if is_mix else ''})), 0) "
                        f"FROM final.{q(nm)}"
                    ).fetchone()[0]
                    for cn, is_mix in ocols
                )
                print(
                    f"  [{'OK' if (gr, go) == (er, eo) else 'MISMATCH'}] "
                    f"{nm}: rows={gr}/{er}, objs={go}/{eo}"
                )
    finally:
        wb.close()


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit("Usage: python xlsx_to_duckdb.py <input.xlsx> <output.duckdb>")
    convert(sys.argv[1], sys.argv[2])
