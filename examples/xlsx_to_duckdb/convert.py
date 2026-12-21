import argparse
from olecore.duckdb_export import convert_xlsx_to_duckdb
def main():
 p=argparse.ArgumentParser(description="Convert XLSX OLE objects and cells to DuckDB")
 p.add_argument("xlsx"); p.add_argument("duckdb")
 p.add_argument("--header-row",type=int,default=1); p.add_argument("--ansi-encoding")
 p.add_argument("--no-stream-blobs",action="store_true")
 a=p.parse_args()
 print(convert_xlsx_to_duckdb(a.xlsx,a.duckdb,header_row=a.header_row,ansi_encoding=a.ansi_encoding,include_stream_blobs=not a.no_stream_blobs))
if __name__=="__main__": main()
