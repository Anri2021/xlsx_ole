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

#Entity: {
    name: #Identifier
    fields: [#Field, ...#Field]
    primary_key?: [...#Identifier]
    unique_constraints?: [[#Identifier, ...#Identifier], ...]
}

#Relationship: {
    name: #Identifier
    source_entity: #Identifier
    target_entity: #Identifier
    source_key: [#Identifier, ...#Identifier]
    target_key: [#Identifier, ...#Identifier]
    cardinality: "one_to_one" | "one_to_many" | "many_to_one" | "many_to_many"
    direction?: "directed" | "undirected" | *"directed"
    attributes?: [...#Field]
    primary_key?: [...#Identifier]
}

#DatabaseContract: {
    contract_version: "1"
    model_version?: string | *"1"
    model_kind: "relational" | "document" | "graph" | "key_value" | "columnar" | "hybrid"
    entities: [#Entity, ...#Entity]
    relationships?: [...#Relationship]
}
