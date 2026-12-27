package xlsxflow

#Sha256: string & =~"^[0-9a-f]{64}$"
#NullableSha256: null | #Sha256
#NullableString: null | string
#NullableInt: null | int

#SourceRecord: {
    source_id: string & != ""
    file_name: #NullableString
    byte_size: int & >= 0
    sha256: #Sha256
    raw_blob: bytes
}

#PackagePartRecord: {
    source_id: string & != ""
    part_name: string & != ""
    content_type: #NullableString
    compression: string
    compressed_size: int & >= 0
    byte_size: int & >= 0
    crc32: int & >= 0 & <= 4294967295
    sha256: #NullableSha256
    raw_blob: null | bytes
    read_status: string
    read_error: #NullableString
}

#SheetRecord: {
    source_id: string & != ""
    sheet_index: int & >= 0
    name: string
    sheet_id: #NullableString
    state: string
    relationship_id: #NullableString
    relationship_type: #NullableString
    part_name: #NullableString
}

#RelationshipRecord: {
    source_id: string & != ""
    ordinal: int & >= 0
    relationship_part: string
    source_part: string
    relationship_id: string & != ""
    relationship_type: string
    target: string
    target_mode: #NullableString
    is_external: bool
    resolved_target: #NullableString
    read_status: string
    read_error: #NullableString
}

#CellRecord: {
    source_id: string & != ""
    sheet_index: int & >= 0
    sheet_name: string
    sheet_part: string
    cell_reference: string
    row: int & >= 1
    column: int & >= 1
    cell_type: #NullableString
    style_id: #NullableInt
    formula: #NullableString
    formula_attributes: [string]: string
    has_formula: bool
    value_raw: #NullableString
    value_text: #NullableString
    shared_string_index: #NullableInt
    has_inline_string: bool
}

#StructureRecord: {
    source_id: string & != ""
    source_part: string
    sheet_index: #NullableInt
    sheet_name: #NullableString
    ordinal: int & >= 0
    element_path: string
    element_name: string
    attributes: [string]: string
    text: #NullableString
    relationship_id: #NullableString
    relationship_target: #NullableString
    relationship_external: null | bool
}

#EmbeddedObjectRecord: {
    source_id: string & != ""
    object_id: string & != ""
    source_part: string
    relationship_id: string
    relationship_type: #NullableString
    target_part: #NullableString
    content_type: #NullableString
    object_kind: string
    sheet_name: #NullableString
    cell_reference: #NullableString
    row: #NullableInt
    column: #NullableInt
    row_offset: int
    column_offset: int
    end_row: #NullableInt
    end_column: #NullableInt
    end_row_offset: int
    end_column_offset: int
    anchor_type: #NullableString
    shape_id: #NullableString
    program_id: #NullableString
    icon_part: #NullableString
    is_external: bool
    external_target: #NullableString
    size_bytes: #NullableInt
    sha256: #NullableSha256
    read_status: string
    read_error: #NullableString
}

#ControlRecord: {
    source_id: string & != ""
    control_id: string & != ""
    ordinal: int & >= 0
    sheet_index: int & >= 0
    sheet_name: string
    name: #NullableString
    shape_id: #NullableString
    relationship_id: #NullableString
    control_part: #NullableString
    binary_part: #NullableString
    properties_part: #NullableString
    control_type: #NullableString
    row: #NullableInt
    column: #NullableInt
    external_target: #NullableString
    fields: _
    read_error: #NullableString
}

#DiagnosticRecord: {
    source_id: string & != ""
    diagnostic_id: string & != ""
    scope: string
    record_id: string
    severity: string
    code: string
    message: string
}

// This contract covers standard XLSX/OPC inventory records only.
// Embedded targets remain opaque package-part bytes; no embedded-format parser is invoked.
