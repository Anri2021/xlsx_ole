"""Minimal OPC/XLSX OLE relationship reader using only stdlib."""
import posixpath, zipfile, xml.etree.ElementTree as ET
from dataclasses import dataclass
from urllib.parse import unquote
from .model import XlsxOleObject, XlsxSheet
class XlsxPackageError(ValueError): pass
@dataclass(frozen=True)
class XlsxManifest:
    sheets:tuple[XlsxSheet,...]; objects:tuple[XlsxOleObject,...]; external_object_count:int=0
def local(tag): return tag.rsplit("}",1)[-1]
def child(node,name):
    return next((x for x in node if local(x.tag)==name),None) if node is not None else None
def rels(zf,part):
    d,b=posixpath.split(part); rp=posixpath.join(d,"_rels",b+".rels") if part else "_rels/.rels"
    try: root=ET.fromstring(zf.read(rp))
    except KeyError: return {}
    out={}
    for x in root:
        if local(x.tag)!="Relationship": continue
        rid=x.get("Id"); target=x.get("Target"); typ=(x.get("Type") or "").rsplit("/",1)[-1]
        if not rid or target is None: continue
        ext=x.get("TargetMode")=="External"
        resolved=target if ext else posixpath.normpath(posixpath.join(posixpath.dirname(part),unquote(target).lstrip("/")))
        if resolved.startswith("../"): raise XlsxPackageError("relationship escapes package root")
        out[rid]=(typ,resolved,ext)
    return out
def read_xlsx_manifest(source):
    with zipfile.ZipFile(source) as z:
        names=set(z.namelist()); rr=rels(z,"")
        rootdoc=next((v for v in rr.values() if v[0]=="officeDocument" and not v[2]),None)
        if not rootdoc: raise XlsxPackageError("missing officeDocument relationship")
        wb=rootdoc[1]; wr=ET.fromstring(z.read(wb)); wrels=rels(z,wb)
        sheets=[]
        sn=child(wr,"sheets")
        for i,n in enumerate(list(sn) if sn is not None else [],1):
            rid=next((v for k,v in n.attrib.items() if local(k)=="id"),None)
            r=wrels.get(rid)
            if local(n.tag)=="sheet" and n.get("name") and r and not r[2]:
                sheets.append(XlsxSheet(i,n.get("name"),r[1]))
        objects=[]; ordinal=0; external=0
        for sh in sheets:
            if sh.part_name not in names: continue
            sr=ET.fromstring(z.read(sh.part_name)); srels=rels(z,sh.part_name)
            for node in sr.iter():
                if local(node.tag)!="oleObject": continue
                ordinal+=1
                rid=next((v for k,v in node.attrib.items() if local(k)=="id"),None)
                er=srels.get(rid); typ=er[0] if er else None; emb=None; ext_target=None; isext=False
                if er:
                    typ, target, isext=er
                    if isext: external+=1; ext_target=target
                    elif typ in {"oleObject","package"}: emb=target
                pr=child(node,"objectPr"); anchor=child(pr,"anchor"); frm=child(anchor,"from")
                re=child(frm,"row"); ce=child(frm,"col")
                try: row=int(re.text)+1 if re is not None and re.text else None
                except ValueError: row=None
                try: col=int(ce.text)+1 if ce is not None and ce.text else None
                except ValueError: col=None
                irid=next((v for k,v in pr.attrib.items() if local(k)=="id"),None) if pr is not None else None
                ir=srels.get(irid); icon=ir[1] if ir and ir[0]=="image" and not ir[2] else None
                objects.append(XlsxOleObject(ordinal,sh.name,sh.index,row,col,typ,emb,icon,node.get("progId"),
                    z.read(emb) if emb in names else None,z.read(icon) if icon in names else None,
                    None if emb is None or emb in names else "embedding part missing",rid,ext_target,isext))
        return XlsxManifest(tuple(sheets),tuple(objects),external)
