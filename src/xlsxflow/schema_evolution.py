"""Logical database contract diffing and backward-compatibility analysis."""
from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Mapping

from .database import DatabaseContract, EntityContract, RelationshipContract
from .model import DataTypeSpec


@dataclass(frozen=True)
class SchemaChange:
    path: str
    change: str
    compatibility: str
    detail: str


@dataclass(frozen=True)
class SchemaEvolutionReport:
    source_model_version: str
    target_model_version: str
    changes: tuple[SchemaChange, ...]

    @property
    def backward_compatible(self) -> bool:
        return all(change.compatibility == "compatible" for change in self.changes)

    @property
    def breaking_changes(self) -> tuple[SchemaChange, ...]:
        return tuple(item for item in self.changes if item.compatibility == "breaking")

    def to_dict(self) -> dict[str, Any]:
        return {
            "source_model_version": self.source_model_version,
            "target_model_version": self.target_model_version,
            "backward_compatible": self.backward_compatible,
            "changes": [
                {
                    "path": item.path,
                    "change": item.change,
                    "compatibility": item.compatibility,
                    "detail": item.detail,
                }
                for item in self.changes
            ],
        }


def _parse_contract(value: DatabaseContract | Mapping[str, Any]) -> DatabaseContract:
    return value if isinstance(value, DatabaseContract) else DatabaseContract.from_dict(value)


def _scalar_widening(old: str, new: str) -> bool:
    signed = {"int8": 8, "int16": 16, "int32": 32, "int64": 64}
    unsigned = {"uint8": 8, "uint16": 16, "uint32": 32, "uint64": 64}
    floats = {"float32": 32, "float64": 64}
    if old in signed and new in signed:
        return signed[new] >= signed[old]
    if old in unsigned and new in unsigned:
        return unsigned[new] >= unsigned[old]
    if old in floats and new in floats:
        return floats[new] >= floats[old]
    return False


def _type_change_compatible(old: str | DataTypeSpec, new: str | DataTypeSpec) -> bool:
    if old == new:
        return True
    if isinstance(old, str) and isinstance(new, str):
        return _scalar_widening(old, new)
    if (
        isinstance(old, DataTypeSpec) and isinstance(new, DataTypeSpec)
        and old.kind == new.kind == "decimal"
        and old.precision is not None and old.scale is not None
        and new.precision is not None and new.scale is not None
    ):
        old_integer_digits = old.precision - old.scale
        new_integer_digits = new.precision - new.scale
        return new.scale >= old.scale and new_integer_digits >= old_integer_digits
    # Structured type changes are deliberately conservative. A nested type
    # change is compatible only when it is byte-for-byte the same descriptor.
    return False


def _field_map(entity: EntityContract) -> dict[str, Any]:
    return {field.name: field for field in entity.fields}


def _compare_fields(
    old_fields: tuple[Any, ...],
    new_fields: tuple[Any, ...],
    prefix: str,
    changes: list[SchemaChange],
) -> None:
    old_map = {field.name: field for field in old_fields}
    new_map = {field.name: field for field in new_fields}
    for name in sorted(new_map.keys() - old_map.keys()):
        field = new_map[name]
        compatible = field.nullable
        changes.append(SchemaChange(
            f"{prefix}.{name}", "field_added",
            "compatible" if compatible else "breaking",
            "new field is nullable" if compatible else "new required field needs a value for existing records",
        ))
    for name in sorted(old_map.keys() - new_map.keys()):
        changes.append(SchemaChange(
            f"{prefix}.{name}", "field_removed", "breaking",
            "removing a declared field can invalidate existing consumers or stored data",
        ))
    for name in sorted(old_map.keys() & new_map.keys()):
        before, after = old_map[name], new_map[name]
        if before.logical_type != after.logical_type:
            compatible = _type_change_compatible(before.logical_type, after.logical_type)
            changes.append(SchemaChange(
                f"{prefix}.{name}", "field_type_changed",
                "compatible" if compatible else "breaking",
                f"logical type changed from {before.logical_type!r} to {after.logical_type!r}",
            ))
        if before.nullable and not after.nullable:
            changes.append(SchemaChange(
                f"{prefix}.{name}", "nullability_tightened", "breaking",
                "existing NULL values may violate the new contract",
            ))
        elif not before.nullable and after.nullable:
            changes.append(SchemaChange(
                f"{prefix}.{name}", "nullability_relaxed", "compatible",
                "the new contract accepts every value accepted by the previous contract",
            ))


def compare_database_contracts(
    previous: DatabaseContract | Mapping[str, Any],
    current: DatabaseContract | Mapping[str, Any],
) -> SchemaEvolutionReport:
    """Compare two logical contracts; this is analysis, not an automatic migration."""
    old = _parse_contract(previous)
    new = _parse_contract(current)
    changes: list[SchemaChange] = []

    if old.model_kind != new.model_kind:
        changes.append(SchemaChange(
            "model_kind", "model_kind_changed", "breaking",
            f"model kind changed from {old.model_kind!r} to {new.model_kind!r}",
        ))

    old_entities = {item.name: item for item in old.entities}
    new_entities = {item.name: item for item in new.entities}
    for name in sorted(new_entities.keys() - old_entities.keys()):
        changes.append(SchemaChange(
            f"entities.{name}", "entity_added", "compatible",
            "a new entity does not invalidate existing entity records",
        ))
    for name in sorted(old_entities.keys() - new_entities.keys()):
        changes.append(SchemaChange(
            f"entities.{name}", "entity_removed", "breaking",
            "removing an entity can invalidate stored records and relationships",
        ))
    for name in sorted(old_entities.keys() & new_entities.keys()):
        before, after = old_entities[name], new_entities[name]
        _compare_fields(before.fields, after.fields, f"entities.{name}.fields", changes)
        if before.primary_key != after.primary_key:
            changes.append(SchemaChange(
                f"entities.{name}.primary_key", "primary_key_changed", "breaking",
                f"primary key changed from {before.primary_key!r} to {after.primary_key!r}",
            ))
        before_unique, after_unique = set(before.unique_constraints), set(after.unique_constraints)
        for key in sorted(after_unique - before_unique):
            changes.append(SchemaChange(
                f"entities.{name}.unique_constraints", "unique_constraint_added", "breaking",
                f"new uniqueness requirement on {key!r} may reject existing duplicates",
            ))
        for key in sorted(before_unique - after_unique):
            changes.append(SchemaChange(
                f"entities.{name}.unique_constraints", "unique_constraint_removed", "breaking",
                f"uniqueness guarantee for {key!r} has been removed",
            ))

    old_relations = {item.name: item for item in old.relationships}
    new_relations = {item.name: item for item in new.relationships}
    for name in sorted(new_relations.keys() - old_relations.keys()):
        changes.append(SchemaChange(
            f"relationships.{name}", "relationship_added", "compatible",
            "a new relationship does not alter existing entity fields",
        ))
    for name in sorted(old_relations.keys() - new_relations.keys()):
        changes.append(SchemaChange(
            f"relationships.{name}", "relationship_removed", "breaking",
            "removing a relationship changes the declared data model",
        ))
    for name in sorted(old_relations.keys() & new_relations.keys()):
        before, after = old_relations[name], new_relations[name]
        structural_before = (
            before.source_entity, before.target_entity, before.source_key,
            before.target_key, before.cardinality, before.direction, before.primary_key,
        )
        structural_after = (
            after.source_entity, after.target_entity, after.source_key,
            after.target_key, after.cardinality, after.direction, after.primary_key,
        )
        if structural_before != structural_after:
            changes.append(SchemaChange(
                f"relationships.{name}", "relationship_changed", "breaking",
                "endpoints, keys, cardinality, direction, or primary key changed",
            ))
        _compare_fields(
            before.attributes, after.attributes,
            f"relationships.{name}.attributes", changes,
        )

    return SchemaEvolutionReport(old.model_version, new.model_version, tuple(changes))


__all__ = ["SchemaChange", "SchemaEvolutionReport", "compare_database_contracts"]
