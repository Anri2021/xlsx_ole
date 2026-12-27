package xlsxflow

#LogicalType: "bool" | "int8" | "int16" | "int32" | "int64" |
    "uint8" | "uint16" | "uint32" | "uint64" |
    "float32" | "float64" | "utf8" | "binary" | "date32" | "timestamp" | "json"

#ColumnContract: {
    name: string & =~"^[A-Za-z_][A-Za-z0-9_]*$"
    type: #LogicalType
    nullable?: bool | *true
}

#RelationContract: {
    name: string & =~"^[A-Za-z_][A-Za-z0-9_]*$"
    columns: [...#ColumnContract]
    primary_key?: [...string]
}

#TargetContract: {
    contract_version: "1"
    relations: [...#RelationContract]
}
