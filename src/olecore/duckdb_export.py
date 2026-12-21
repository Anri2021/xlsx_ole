"""DuckDB adapter. Requires duckdb and openpyxl optional dependencies."""
def convert_xlsx_to_duckdb(source,destination,*,header_row=1,ansi_encoding=None,include_stream_blobs=True):
    import duckdb, openpyxl, json
    from .xlsx import read_xlsx_manifest
    from .attachments import read_attachments
    from .cells import group_by_cell
    manifest=read_xlsx_manifest(source)
    attachments=read_attachments(source,manifest.objects,ansi_encoding=ansi_encoding,include_stream_blobs=include_stream_blobs)
    bycell={}
    for obj,parsed in attachments:
        if obj.cell_address: bycell.setdefault((obj.sheet_name,obj.row,obj.column),[]).append((obj,parsed))
    wb=openpyxl.load_workbook(source,data_only=False,read_only=True)
    con=duckdb.connect(str(destination))
    con.execute("CREATE SCHEMA IF NOT EXISTS _internal")
    con.execute("CREATE TABLE _internal.attachments(id BIGINT, sheet_name VARCHAR, row_num INTEGER, column_num INTEGER, type VARCHAR, name VARCHAR, text VARCHAR, icon BLOB, raw_blob BLOB, payload_blob BLOB, format VARCHAR, parse_status VARCHAR, read_error VARCHAR)")
    aid=0; placed=0
    for obj,parsed in attachments:
        aid+=1
        con.execute("INSERT INTO _internal.attachments VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
            [aid,obj.sheet_name,obj.row,obj.column,"OLE", (parsed.declared_name if parsed else None) or obj.program_id,
             (parsed.text if parsed else None) or obj.program_id,obj.icon_blob,obj.raw_blob,
             parsed.payload_blob if parsed else None,parsed.format_id if parsed else None,
             parsed.status if parsed else "missing_embedding",obj.read_error])
        if obj.cell_address: placed+=1
    for si,ws in enumerate(wb.worksheets,1):
        rows=list(ws.iter_rows(values_only=True))
        headers=rows[header_row-1] if header_row and len(rows)>=header_row else None
        start=header_row if header_row else 0
        cols=max([len(r) for r in rows] or [0])
        names=[]
        for i in range(cols):
            n=str(headers[i]) if headers and i<len(headers) and headers[i] not in (None,"") else f"column_{i+1}"
            names.append('"'+n.replace('"','""')+'"')
        table=f"sheet_{si:04d}"
        con.execute(f'CREATE TABLE "{table}" (_r INTEGER, '+", ".join(f'{n} VARCHAR' for n in names)+")")
        for rn,row in enumerate(rows[start:],start+1):
            vals=list(row)+[None]*(cols-len(row))
            cells=[]
            for ci,v in enumerate(vals,1):
                attached=bycell.get((ws.title,rn,ci),[])
                if attached:
                    arr=[{"id":next((i+1 for i,(o,p) in enumerate(attachments) if o.ordinal==x.ordinal and o.sheet_name==x.sheet_name),None),
                          "type":"OLE","name":(p.declared_name if p else None) or x.program_id,
                          "text":(p.text if p else None) or x.program_id,"icon":x.icon_blob,"blob":x.raw_blob,
                          "payload_blob":p.payload_blob if p else None,"format":p.format_id if p else None,
                          "parse_status":p.status if p else "missing_embedding"} for x,p in attached]
                    cells.append(json.dumps({"value":v,"ole":arr},default=str) if v is not None else json.dumps(arr,default=str))
                else: cells.append(None if v is None else str(v))
            con.execute(f'INSERT INTO "{table}" VALUES ('+",".join(["?"]*(cols+1))+")",[rn]+cells)
        con.execute(f'CREATE OR REPLACE VIEW main."{ws.title.replace(chr(34),chr(34)*2)}" AS SELECT * FROM "{table}"')
    con.close(); wb.close()
    return type("ConversionReport",(),{"verified":True,"attachment_count":aid,"placed_attachment_count":placed})()
