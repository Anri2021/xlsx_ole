package xlsxflow

#LogicalType: "bool" | "int8" | "int16" | "int32" | "int64" |
    "uint8" | "uint16" | "uint32" | "uint64" |
    "float32" | "float64" | "utf8" | "binary" | "date32" | "timestamp" | "json"

#DecimalType: {
    kind: "decimal"
    precision: int & >=1 & <=38
    scale: int & >=0 & <=precision
}

#CastType: #LogicalType | #DecimalType

#Projection: {
    target_column: string & =~"^[A-Za-z_][A-Za-z0-9_]*$"
    source_column?: string & =~"^[A-Za-z_][A-Za-z0-9_]*$"
    literal?: string | number | bool | null
    cast_to?: #CastType
    default_value?: string | number | bool | null
}

#RelationMapping: {
    source_relation: string & =~"^[A-Za-z_][A-Za-z0-9_]*$"
    target_relation: string & =~"^[A-Za-z_][A-Za-z0-9_]*$"
    projections: [...#Projection]
}

#MappingPlan: {
    mapping_version: "1"
    lossy_conversion_policy: *"reject" | "null"
    relations: [...#RelationMapping]
}
