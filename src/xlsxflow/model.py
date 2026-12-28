"""Stable contracts shared by Arrow execution and destination adapters."""
from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Mapping, Protocol, runtime_checkable

LOGICAL_TYPES = frozenset({
    "bool", "int8", "int16", "int32", "int64",
    "uint8", "uint16", "uint32", "uint64",
    "float32", "float64", "utf8", "binary", "date32", "timestamp", "json",
})


@dataclass(frozen=True)
class DataTypeSpec:
    """Recursive logical type for Arrow-native nested and parameterized values."""
    kind: str
    precision: int | None = None
    scale: int | None = None
    element_type: str | "DataTypeSpec" | None = None
    key_type: str | None = None
    value_type: str | "DataTypeSpec" | None = None
    fields: tuple["ColumnContract", ...] = ()
    element_nullable: bool = True
    value_nullable: bool = True


@dataclass(frozen=True)
class ColumnContract:
    name: str
    logical_type: str | DataTypeSpec
    nullable: bool = True


@dataclass(frozen=True)
class RelationContract:
    name: str
    columns: tuple[ColumnContract, ...]
    primary_key: tuple[str, ...] = ()


@dataclass(frozen=True)
class TargetContract:
    """Destination-independent relational target model."""

    contract_version: str
    relations: tuple[RelationContract, ...]

    @classmethod
    def from_dict(cls, value: Mapping[str, Any]) -> "TargetContract":
        if not isinstance(value, Mapping):
            raise TypeError("target contract must be a mapping")
        version = value.get("contract_version")
        if version != "1":
            raise ValueError("target contract_version must be '1'")
        raw_relations = value.get("relations")
        if not isinstance(raw_relations, list) or not raw_relations:
            raise ValueError("target contract must define a non-empty relations list")
        relations: list[RelationContract] = []
        relation_names: set[str] = set()
        for raw_relation in raw_relations:
            if not isinstance(raw_relation, Mapping):
                raise TypeError("each relation contract must be a mapping")
            name = _identifier(raw_relation.get("name"), "relation name")
            if name in relation_names:
                raise ValueError(f"duplicate target relation: {name}")
            relation_names.add(name)
            raw_columns = raw_relation.get("columns")
            if not isinstance(raw_columns, list) or not raw_columns:
                raise ValueError(f"relation {name!r} must define columns")
            columns: list[ColumnContract] = []
            column_names: set[str] = set()
            for raw_column in raw_columns:
                if not isinstance(raw_column, Mapping):
                    raise TypeError("each column contract must be a mapping")
                column_name = _identifier(raw_column.get("name"), "column name")
                logical_type = parse_logical_type(
                    raw_column.get("type"), f"{name}.{column_name}"
                )
                if column_name in column_names:
                    raise ValueError(f"duplicate target column: {name}.{column_name}")
                column_names.add(column_name)
                nullable = raw_column.get("nullable", True)
                if not isinstance(nullable, bool):
                    raise TypeError(f"nullable must be boolean for {name}.{column_name}")
                columns.append(ColumnContract(column_name, logical_type, nullable))
            raw_primary_key = raw_relation.get("primary_key", [])
            if not isinstance(raw_primary_key, list):
                raise TypeError(f"primary_key must be a list for relation {name}")
            primary_key = tuple(
                _identifier(key, f"primary key column in relation {name}")
                for key in raw_primary_key
            )
            if len(set(primary_key)) != len(primary_key):
                raise ValueError(f"duplicate primary_key column in relation {name}")
            if any(key not in column_names for key in primary_key):
                raise ValueError(f"primary_key contains an unknown column in relation {name}")
            nullable_by_name = {column.name: column.nullable for column in columns}
            types_by_name = {column.name: column.logical_type for column in columns}
            complex_keys = [key for key in primary_key if not isinstance(types_by_name[key], str)]
            if complex_keys:
                raise ValueError(
                    f"primary_key columns must have scalar types in relation {name}: {complex_keys}"
                )
            nullable_keys = [key for key in primary_key if nullable_by_name[key]]
            if nullable_keys:
                raise ValueError(
                    f"primary_key columns must be non-nullable in relation {name}: {nullable_keys}"
                )
            relations.append(RelationContract(name, tuple(columns), primary_key))
        return cls(str(version), tuple(relations))

    def relation(self, name: str) -> RelationContract:
        for relation in self.relations:
            if relation.name == name:
                return relation
        raise KeyError(f"target contract has no relation named {name!r}")

    def validate_schema(self, relation_name: str, schema: Any) -> None:
        """Validate output names and logical types without executing the query."""
        try:
            import pyarrow as pa
        except ImportError as exc:
            raise RuntimeError("Arrow validation requires the 'engine' extra") from exc

        relation = self.relation(relation_name)
        expected_names = [column.name for column in relation.columns]
        actual_names = list(schema.names)
        if actual_names != expected_names:
            raise ValueError(
                f"Arrow schema mismatch for {relation_name}: "
                f"expected columns {expected_names}, received {actual_names}"
            )
        for index, column in enumerate(relation.columns):
            data_type = schema.field(index).type
            if not _arrow_type_matches(pa, column.logical_type, data_type):
                raise TypeError(
                    f"Arrow type mismatch for {relation_name}.{column.name}: "
                    f"expected {column.logical_type}, received {data_type}"
                )

    def validate_batch(self, relation_name: str, batch: Any) -> None:
        """Validate one Arrow batch against names, types, and nullability."""
        self.validate_schema(relation_name, batch.schema)
        relation = self.relation(relation_name)
        for index, column in enumerate(relation.columns):
            array = batch.column(index)
            if not column.nullable and array.null_count:
                raise ValueError(
                    f"non-null target column {relation_name}.{column.name} contains nulls"
                )
            if isinstance(column.logical_type, DataTypeSpec):
                _validate_nested_nullability(
                    array, column.logical_type, f"{relation_name}.{column.name}"
                )


@dataclass(frozen=True)
class Projection:
    target_column: str
    source_column: str | None = None
    literal: Any = None
    has_literal: bool = False
    cast_to: str | DataTypeSpec | None = None
    default_value: Any = None
    has_default: bool = False


@dataclass(frozen=True)
class RelationMapping:
    source_relation: str
    target_relation: str
    projections: tuple[Projection, ...]


@dataclass(frozen=True)
class MappingPlan:
    mapping_version: str
    relations: tuple[RelationMapping, ...]
    lossy_conversion_policy: str = "reject"

    @classmethod
    def from_dict(cls, value: Mapping[str, Any]) -> "MappingPlan":
        if not isinstance(value, Mapping):
            raise TypeError("mapping plan must be a mapping")
        version = value.get("mapping_version")
        if version != "1":
            raise ValueError("mapping_version must be '1'")
        policy = value.get("lossy_conversion_policy", "reject")
        if policy not in {"reject", "null"}:
            raise ValueError("lossy_conversion_policy must be 'reject' or 'null'")
        raw_relations = value.get("relations")
        if not isinstance(raw_relations, list) or not raw_relations:
            raise ValueError("mapping plan must define a non-empty relations list")
        relations: list[RelationMapping] = []
        seen_targets: set[str] = set()
        for raw_relation in raw_relations:
            if not isinstance(raw_relation, Mapping):
                raise TypeError("each relation mapping must be a mapping")
            source = _identifier(raw_relation.get("source_relation"), "source relation")
            target = _identifier(raw_relation.get("target_relation"), "target relation")
            if target in seen_targets:
                raise ValueError(f"duplicate mapping for target relation: {target}")
            seen_targets.add(target)
            raw_projections = raw_relation.get("projections")
            if not isinstance(raw_projections, list) or not raw_projections:
                raise ValueError(f"mapping for {target!r} must define projections")
            projections: list[Projection] = []
            seen_columns: set[str] = set()
            for item in raw_projections:
                if not isinstance(item, Mapping):
                    raise TypeError("each projection must be a mapping")
                target_column = _identifier(item.get("target_column"), "target column")
                if target_column in seen_columns:
                    raise ValueError(f"duplicate projection for {target}.{target_column}")
                seen_columns.add(target_column)
                source_column = item.get("source_column")
                has_literal = "literal" in item
                if source_column is not None:
                    source_column = _identifier(source_column, "source column")
                if (source_column is None) == (not has_literal):
                    raise ValueError(
                        f"{target}.{target_column} must specify exactly one of "
                        "source_column or literal"
                    )
                cast_to_raw = item.get("cast_to")
                cast_to = None
                if cast_to_raw is not None:
                    cast_to = parse_logical_type(
                        cast_to_raw, f"{target}.{target_column}.cast_to"
                    )
                    if isinstance(cast_to, DataTypeSpec) and cast_to.kind != "decimal":
                        raise ValueError("cast_to supports scalar and decimal types only")
                has_default = "default_value" in item
                projections.append(Projection(
                    target_column=target_column,
                    source_column=source_column,
                    literal=item.get("literal"),
                    has_literal=has_literal,
                    cast_to=cast_to,
                    default_value=item.get("default_value"),
                    has_default=has_default,
                ))
            relations.append(RelationMapping(source, target, tuple(projections)))
        return cls(str(version), tuple(relations), policy)


@dataclass(frozen=True)
class ParquetRelation:
    """Disk-backed Arrow relation registered lazily by DataFusion."""

    path: str
    column_names: tuple[str, ...]
    row_count: int


@dataclass(frozen=True)
class ConversionResult:
    source_id: str
    source_sha256: str
    target_relations: tuple[str, ...]
    row_counts: Mapping[str, int]
    batch_counts: Mapping[str, int]
    substrait_plans: Mapping[str, str]


@runtime_checkable
class ArrowSink(Protocol):
    """Transactional destination contract for Arrow RecordBatch writes."""

    def begin(self, source: Any, target: TargetContract) -> None: ...
    def write_batch(self, relation: str, batch: Any) -> None: ...
    def commit(self) -> None: ...
    def rollback(self) -> None: ...


def _identifier(value: Any, label: str) -> str:
    import re

    if not isinstance(value, str) or not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", value):
        raise ValueError(f"{label} must be a simple SQL identifier")
    return value


def parse_logical_type(value: Any, label: str = "field") -> str | DataTypeSpec:
    """Parse a scalar or recursive logical type descriptor."""
    if isinstance(value, str):
        if value not in LOGICAL_TYPES:
            raise ValueError(f"unsupported logical type {value!r} for {label}")
        return value
    if not isinstance(value, Mapping):
        raise TypeError(f"logical type for {label} must be a scalar name or type mapping")

    kind = value.get("kind")
    if kind == "decimal":
        if set(value) != {"kind", "precision", "scale"}:
            raise ValueError(f"decimal type for {label} requires only kind, precision and scale")
        precision, scale = value.get("precision"), value.get("scale")
        if (
            not isinstance(precision, int) or isinstance(precision, bool)
            or not 1 <= precision <= 38
            or not isinstance(scale, int) or isinstance(scale, bool)
            or not 0 <= scale <= precision
        ):
            raise ValueError(f"decimal precision/scale is invalid for {label}")
        return DataTypeSpec("decimal", precision=precision, scale=scale)
    if kind == "list":
        if not {"kind", "element_type"}.issubset(value) or not set(value).issubset(
            {"kind", "element_type", "element_nullable"}
        ):
            raise ValueError(f"list type for {label} requires kind and element_type, with optional element_nullable")
        element_nullable = value.get("element_nullable", True)
        if not isinstance(element_nullable, bool):
            raise TypeError(f"element_nullable must be boolean for {label}")
        return DataTypeSpec(
            "list",
            element_type=parse_logical_type(value["element_type"], f"{label}[]"),
            element_nullable=element_nullable,
        )
    if kind == "struct":
        if set(value) != {"kind", "fields"}:
            raise ValueError(f"struct type for {label} requires kind and fields")
        raw_fields = value.get("fields")
        if not isinstance(raw_fields, list):
            raise ValueError(f"struct type for {label} fields must be a list")
        fields: list[ColumnContract] = []
        seen: set[str] = set()
        for raw_field in raw_fields:
            if not isinstance(raw_field, Mapping):
                raise TypeError(f"struct field in {label} must be a mapping")
            name = _identifier(raw_field.get("name"), f"struct field in {label}")
            if name in seen:
                raise ValueError(f"duplicate struct field {label}.{name}")
            seen.add(name)
            nullable = raw_field.get("nullable", True)
            if not isinstance(nullable, bool):
                raise TypeError(f"nullable must be boolean for struct field {label}.{name}")
            fields.append(ColumnContract(
                name, parse_logical_type(raw_field.get("type"), f"{label}.{name}"), nullable
            ))
        return DataTypeSpec("struct", fields=tuple(fields))
    if kind == "map":
        if not {"kind", "key_type", "value_type"}.issubset(value) or not set(value).issubset(
            {"kind", "key_type", "value_type", "value_nullable"}
        ):
            raise ValueError(f"map type for {label} requires kind, key_type and value_type, with optional value_nullable")
        key_type = value.get("key_type")
        if not isinstance(key_type, str) or key_type not in LOGICAL_TYPES or key_type == "json":
            raise ValueError(f"map key type for {label} must be a supported non-JSON scalar type")
        value_nullable = value.get("value_nullable", True)
        if not isinstance(value_nullable, bool):
            raise TypeError(f"value_nullable must be boolean for {label}")
        return DataTypeSpec(
            "map",
            key_type=key_type,
            value_type=parse_logical_type(value["value_type"], f"{label}{{value}}"),
            value_nullable=value_nullable,
        )
    raise ValueError(f"unsupported structured logical type kind {kind!r} for {label}")


def logical_type_to_value(value: str | DataTypeSpec) -> str | dict[str, Any]:
    """Serialize a parsed logical type to its declarative representation."""
    if isinstance(value, str):
        return value
    if value.kind == "decimal":
        return {"kind": "decimal", "precision": value.precision, "scale": value.scale}
    if value.kind == "list":
        return {
            "kind": "list",
            "element_type": logical_type_to_value(value.element_type),
            "element_nullable": value.element_nullable,
        }
    if value.kind == "struct":
        return {
            "kind": "struct",
            "fields": [
                {"name": field.name, "type": logical_type_to_value(field.logical_type), "nullable": field.nullable}
                for field in value.fields
            ],
        }
    if value.kind == "map":
        return {
            "kind": "map",
            "key_type": value.key_type,
            "value_type": logical_type_to_value(value.value_type),
            "value_nullable": value.value_nullable,
        }
    raise ValueError(f"unsupported structured logical type kind {value.kind!r}")


def _container_child_mask(array: Any, selected_rows: list[bool] | None = None) -> list[bool]:
    """Build a validity mask for child slots, respecting parent nulls and slices."""
    parent_selected = selected_rows if selected_rows is not None else [True] * len(array)
    parent_valid = array.is_valid().to_pylist()
    active_parents = [
        selected and valid
        for selected, valid in zip(parent_selected, parent_valid)
    ]
    child_mask = [False] * len(array.values)

    list_size = getattr(array.type, "list_size", None)
    if isinstance(list_size, int) and list_size > 0:
        first_child = array.offset * list_size
        for row_index, active in enumerate(active_parents):
            if active:
                start = first_child + row_index * list_size
                stop = min(start + list_size, len(child_mask))
                for child_index in range(start, stop):
                    child_mask[child_index] = True
        return child_mask

    # ListArray and MapArray offsets address the underlying .values child array.
    # This preserves alignment for sliced parent arrays without allocating Arrow
    # arrays merely to filter out children of null parents.
    offsets = array.offsets.to_pylist()
    for row_index, active in enumerate(active_parents):
        if not active:
            continue
        start, stop = offsets[row_index], offsets[row_index + 1]
        for child_index in range(max(0, start), min(stop, len(child_mask))):
            child_mask[child_index] = True
    return child_mask


def _has_null_in_selected(array: Any, selected: list[bool]) -> bool:
    """Check null values only where the parent container makes them visible."""
    validity = array.is_valid().to_pylist()
    return any(active and not valid for active, valid in zip(selected, validity))


def _validate_nested_nullability(
    array: Any,
    logical_type: DataTypeSpec,
    label: str,
    selected_rows: list[bool] | None = None,
) -> None:
    """Validate nested nullability without materializing filtered Arrow arrays."""
    if logical_type.kind == "struct":
        parent_valid = array.is_valid().to_pylist()
        active_rows = [
            selected and valid
            for selected, valid in zip(
                selected_rows if selected_rows is not None else [True] * len(array),
                parent_valid,
            )
        ]
        for index, field in enumerate(logical_type.fields):
            child = array.field(index)
            if not field.nullable and _has_null_in_selected(child, active_rows):
                raise ValueError(f"non-nullable nested field {label}.{field.name} contains nulls")
            if isinstance(field.logical_type, DataTypeSpec):
                _validate_nested_nullability(
                    child, field.logical_type, f"{label}.{field.name}", active_rows
                )
    elif logical_type.kind == "list":
        values = array.values
        active_values = _container_child_mask(array, selected_rows)
        if not logical_type.element_nullable and _has_null_in_selected(values, active_values):
            raise ValueError(f"non-nullable list element {label}[] contains nulls")
        if isinstance(logical_type.element_type, DataTypeSpec):
            _validate_nested_nullability(
                values, logical_type.element_type, f"{label}[]", active_values
            )
    elif logical_type.kind == "map":
        # MapArray stores each entry as a struct<key, value> in its child array.
        # Traverse that child without filtering/materializing a StructArray;
        # this avoids revalidating hidden child nulls behind null map parents.
        entries = array.values
        active_entries = _container_child_mask(array, selected_rows)
        keys = entries.field(0)
        values = entries.field(1)
        if _has_null_in_selected(keys, active_entries):
            raise ValueError(f"map key {label}{{key}} contains nulls")
        if not logical_type.value_nullable and _has_null_in_selected(values, active_entries):
            raise ValueError(f"non-nullable map value {label}{{value}} contains nulls")
        if isinstance(logical_type.value_type, DataTypeSpec):
            _validate_nested_nullability(
                values, logical_type.value_type, f"{label}{{value}}", active_entries
            )


def _arrow_type_matches(pa: Any, logical_type: str | DataTypeSpec, data_type: Any) -> bool:
    if isinstance(logical_type, DataTypeSpec):
        if logical_type.kind == "decimal":
            return (
                pa.types.is_decimal(data_type)
                and data_type.precision == logical_type.precision
                and data_type.scale == logical_type.scale
            )
        if logical_type.kind == "list":
            is_list = (
                pa.types.is_list(data_type) or pa.types.is_large_list(data_type)
                or pa.types.is_fixed_size_list(data_type)
            )
            return (
                is_list
                and data_type.value_field.nullable == logical_type.element_nullable
                and _arrow_type_matches(pa, logical_type.element_type, data_type.value_type)
            )
        if logical_type.kind == "struct":
            if not pa.types.is_struct(data_type) or len(data_type) != len(logical_type.fields):
                return False
            return all(
                data_type.field(index).name == field.name
                and (field.nullable or not data_type.field(index).nullable)
                and _arrow_type_matches(pa, field.logical_type, data_type.field(index).type)
                for index, field in enumerate(logical_type.fields)
            )
        if logical_type.kind == "map":
            return (
                pa.types.is_map(data_type)
                and not data_type.key_field.nullable
                and data_type.item_field.nullable == logical_type.value_nullable
                and _arrow_type_matches(pa, logical_type.key_type, data_type.key_type)
                and _arrow_type_matches(pa, logical_type.value_type, data_type.item_type)
            )
        return False

    checks = {
        "bool": pa.types.is_boolean,
        "int8": pa.types.is_int8,
        "int16": pa.types.is_int16,
        "int32": pa.types.is_int32,
        "int64": pa.types.is_int64,
        "uint8": pa.types.is_uint8,
        "uint16": pa.types.is_uint16,
        "uint32": pa.types.is_uint32,
        "uint64": pa.types.is_uint64,
        "float32": pa.types.is_float32,
        "float64": pa.types.is_float64,
        "utf8": lambda item: (
            pa.types.is_string(item)
            or pa.types.is_large_string(item)
            or getattr(pa.types, "is_string_view", lambda value: False)(item)
        ),
        "binary": lambda item: (
            pa.types.is_binary(item)
            or pa.types.is_large_binary(item)
            or getattr(pa.types, "is_binary_view", lambda value: False)(item)
        ),
        "date32": pa.types.is_date32,
        "timestamp": pa.types.is_timestamp,
        "json": lambda item: (
            pa.types.is_string(item)
            or pa.types.is_large_string(item)
            or getattr(pa.types, "is_string_view", lambda value: False)(item)
        ),
    }
    return bool(checks[logical_type](data_type))
