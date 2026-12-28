package xlsxflow

#CapabilityModelKind: "relational" | "document" | "graph" | "key_value" | "columnar" | "hybrid"

#CapabilityLogicalType: "bool" | "int8" | "int16" | "int32" | "int64" |
    "uint8" | "uint16" | "uint32" | "uint64" |
    "float32" | "float64" | "utf8" | "binary" | "date32" | "timestamp" | "json" |
    "decimal" | "list" | "struct" | "map"

#CapabilityRelationshipCardinality: "one_to_one" | "one_to_many" | "many_to_one" | "many_to_many"

#TargetCapabilities: {
    adapter_id: string & =~"^.+$"
    supported_model_kinds?: [...#CapabilityModelKind]
    supported_logical_types?: [...#CapabilityLogicalType]
    supported_relationship_cardinalities?: [...#CapabilityRelationshipCardinality]
    supports_primary_keys?: bool | *false
    supports_unique_constraints?: bool | *false
    supports_referential_integrity?: bool | *false
    supports_transactions?: bool | *false
    supports_source_preservation?: bool | *false
}
