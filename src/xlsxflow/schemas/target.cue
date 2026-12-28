package xlsxflow

#Identifier: string & =~"^[A-Za-z_][A-Za-z0-9_]*$"

#ScalarType: "bool" | "int8" | "int16" | "int32" | "int64" |
    "uint8" | "uint16" | "uint32" | "uint64" |
    "float32" | "float64" | "utf8" | "binary" | "date32" | "timestamp" | "json"

#MapKeyType: "bool" | "int8" | "int16" | "int32" | "int64" |
    "uint8" | "uint16" | "uint32" | "uint64" |
    "float32" | "float64" | "utf8" | "binary" | "date32" | "timestamp"

#DecimalType: {
    kind: "decimal"
    precision: int & >=1 & <=38
    scale: int & >=0 & <=precision
}

#ListType: {
    kind: "list"
    element_type: #DataType
    element_nullable?: bool | *true
}

#StructType: {
    kind: "struct"
    fields: [...#Field]
}

#MapType: {
    kind: "map"
    key_type: #MapKeyType
    value_type: #DataType
    value_nullable?: bool | *true
}

#DataType: #ScalarType | #DecimalType | #ListType | #StructType | #MapType

#Field: {
    name: #Identifier
    type: #DataType
    nullable?: bool | *true
}

#ColumnContract: {
    name: #Identifier
    type: #DataType
    nullable?: bool | *true
}

#RelationContract: {
    name: #Identifier
    columns: [#ColumnContract, ...#ColumnContract]
    primary_key?: [...#Identifier]
}

#TargetContract: {
    contract_version: "1"
    relations: [#RelationContract, ...#RelationContract]
}
