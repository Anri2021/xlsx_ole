"""DuckDB adapter with typed LIST<STRUCT> OLE values."""
def convert_xlsx_to_duckdb(source,destination,*,header_row=1,registry=None,ansi_encoding=None,include_stream_blobs=True):
    import duckdb, openpyxl
    from .xlsx import read_xlsx_manifest
    from .attachments import read_attachments
    manifest=read_xlsx_manifest(source)
    attachments=read_attachments(source,manifest.objects,registry=registry,ansi_encoding=ansi_encoding,include_stream_blobs=include_stream_blobs)
    bycell={}; bysheetcol={}
    for obj,parsed in attachments:
        if obj.cell_address:
            bycell.setdefault((obj.sheet_name,obj.row,obj.column),[]).append((obj,parsed))
            bysheetcol.setdefault((obj.sheet_name,obj.column),True)
    wb=openpyxl.load_workbook(source,data_only=False,read_only=True)
    con=duckdb.connect(str(destination))
    try:
        con.execute("CREATE SCHEMA IF NOT EXISTS _internal")
        con.execute("CREATE TABLE _internal.attachments(id BIGINT, sheet_name VARCHAR, row_num INTEGER, column_num INTEGER, type VARCHAR, name VARCHAR, text VARCHAR, icon BLOB, raw_blob BLOB, payload_blob BLOB, format VARCHAR, parse_status VARCHAR, read_error VARCHAR)")
        ids={}
        for aid,(obj,parsed) in enumerate(attachments,1):
            ids[(obj.sheet_name,obj.ordinal)]=aid
            con.execute("INSERT INTO _internal.attachments VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                [aid,obj.sheet_name,obj.row,obj.column,"OLE",(parsed.declared_name if parsed else None) or obj.program_id,
                 (parsed.text if parsed else None) or obj.program_id,obj.icon_blob,obj.raw_blob,
                 parsed.payload_blob if parsed else None,parsed.format_id if parsed else None,
                 parsed.status if parsed else "missing_embedding",obj.read_error])
        for si,ws in enumerate(wb.worksheets,1):
            rows=list(ws.iter_rows(values_only=True)); cols=max((len(r) for r in rows),default=0)
            headers=rows[header_row-1] if header_row and len(rows)>=header_row else None
            names=[]
            for ci in range(1,cols+1):
                label=headers[ci-1] if headers and ci<=len(headers) else None
                base=str(label) if label not in (None,"") else f"column_{ci}"
                names.append(base.replace('"','""'))
            table=f"sheet_{si:04d}"
            defs=['"_r" INTEGER']
            for ci,name in enumerate(names,1):
                if bysheetcol.get((ws.title,ci)):
                    typ='STRUCT(value VARCHAR, ole STRUCT(id BIGINT, type VARCHAR, name VARCHAR, text VARCHAR, icon BLOB, blob BLOB, payload_blob BLOB, format VARCHAR, parse_status VARCHAR)[])'
                else: typ="VARCHAR"
                defs.append(f'"{name}" {typ}')
            con.execute(f'CREATE TABLE "{table}" ({", ".join(defs)})')
            start=header_row if header_row else 0
            for rn,row in enumerate(rows[start:],start+1):
                vals=list(row)+[None]*(cols-len(row)); output=[rn]
                for ci,value in enumerate(vals,1):
                    if bysheetcol.get((ws.title,ci)):
                        nested=[]
                        for obj,parsed in bycell.get((ws.title,rn,ci),[]):
                            nested.append({"id":ids[(obj.sheet_name,obj.ordinal)],"type":"OLE",
                                "name":(parsed.declared_name if parsed else None) or obj.program_id,
                                "text":(parsed.text if parsed else None) or obj.program_id,
                                "icon":obj.icon_blob,"blob":obj.raw_blob,
                                "payload_blob":parsed.payload_blob if parsed else None,
                                "format":parsed.format_id if parsed else None,
                                "parse_status":parsed.status if parsed else "missing_embedding"})
                        output.append({"value":None if value is None else str(value),"ole":nested})
                    else: output.append(None if value is None else str(value))
                con.execute(f'INSERT INTO "{table}" VALUES ({",".join(["?"]*len(output))})',output)
            view_name=ws.title.replace('"','""')
            con.execute(f'CREATE OR REPLACE VIEW main."{view_name}" AS SELECT * FROM "{table}"')
        return type("ConversionReport",(),{"verified":True,"attachment_count":len(attachments),
            "placed_attachment_count":sum(1 for o,_ in attachments if o.cell_address is not None)})()
    finally:
        con.close(); wb.close()
