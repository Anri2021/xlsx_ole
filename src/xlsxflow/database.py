"""Database-neutral structural contracts for relational, document, graph and key-value targets."""
from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Mapping, Protocol

from .model import (
    ColumnContract,
    ConversionResult,
    LOGICAL_TYPES,
    MappingPlan,
    TargetContract,
    logical_type_to_value,
    parse_logical_type,
)

_MODEL_KINDS = frozenset({"relational", "document", "graph", "key_value", "columnar", "hybrid"})
_CARDINALITIES = frozenset({"one_to_one", "one_to_many", "many_to_one", "many_to_many"})


@dataclass(frozen=True)
class EntityContract:
    """A typed collection of records, documents, nodes, or key/value entries."""
    name: str
    fields: tuple[ColumnContract, ...]
    primary_key: tuple[str, ...] = ()
    unique_constraints: tuple[tuple[str, ...], ...] = ()


@dataclass(frozen=True)
class RelationshipContract:
    """A typed edge or association between two entity collections."""
    name: str
    source_entity: str
    target_entity: str
    source_key: tuple[str, ...]
    target_key: tuple[str, ...]
    cardinality: str
    direction: str
    attributes: tuple[ColumnContract, ...] = ()
    primary_key: tuple[str, ...] = ()


@dataclass(frozen=True)
class DatabaseContract:
    """Logical database model independent of a vendor, driver, or storage engine.

    Entities lower to Arrow relations. Relationships lower to edge relations with
    source/target key columns. Nested document values can be carried as JSON fields;
    opaque binary fields remain bytes. A destination adapter receives this logical
    contract and can materialize it as tables, collections, nodes/edges, or KV items.
    """
    contract_version: str
    model_kind: str
    entities: tuple[EntityContract, ...]
    relationships: tuple[RelationshipContract, ...] = ()
    model_version: str = "1"

    @classmethod
    def from_dict(cls, value: Mapping[str, Any]) -> "DatabaseContract":
        if not isinstance(value, Mapping):
            raise TypeError("database contract must be a mapping")
        version = value.get("contract_version")
        if version != "1":
            raise ValueError("database contract_version must be '1'")
        model_kind = value.get("model_kind")
        if model_kind not in _MODEL_KINDS:
            raise ValueError(
                f"model_kind must be one of {sorted(_MODEL_KINDS)}, received {model_kind!r}"
            )

        raw_entities = value.get("entities")
        if not isinstance(raw_entities, list) or not raw_entities:
            raise ValueError("database contract must define a non-empty entities list")

        entities: list[EntityContract] = []
        entity_by_name: dict[str, EntityContract] = {}
        for raw in raw_entities:
            if not isinstance(raw, Mapping):
                raise TypeError("each entity contract must be a mapping")
            name = _identifier(raw.get("name"), "entity name")
            if name in entity_by_name:
                raise ValueError(f"duplicate entity name: {name}")
            fields = _parse_fields(raw.get("fields"), f"entity {name}")
            field_names = {field.name for field in fields}
            primary_key = _parse_name_list(raw.get("primary_key", []), f"primary_key for entity {name}")
            if len(set(primary_key)) != len(primary_key):
                raise ValueError(f"duplicate primary_key field in entity {name}")
            missing = [item for item in primary_key if item not in field_names]
            if missing:
                raise ValueError(f"unknown primary_key fields in entity {name}: {missing}")
            nullable = {field.name: field.nullable for field in fields}
            types = {field.name: field.logical_type for field in fields}
            complex_keys = [item for item in primary_key if not isinstance(types[item], str)]
            if complex_keys:
                raise ValueError(f"primary_key fields must have scalar types in entity {name}: {complex_keys}")
            nullable_keys = [item for item in primary_key if nullable[item]]
            if nullable_keys:
                raise ValueError(
                    f"primary_key fields must be non-nullable in entity {name}: {nullable_keys}"
                )
            raw_unique = raw.get("unique_constraints", [])
            if not isinstance(raw_unique, list):
                raise TypeError(f"unique_constraints must be a list for entity {name}")
            unique_constraints: list[tuple[str, ...]] = []
            for unique_key in raw_unique:
                key = _parse_name_list(unique_key, f"unique constraint for entity {name}")
                if not key or len(set(key)) != len(key):
                    raise ValueError(f"unique constraints must contain distinct fields in entity {name}")
                missing_unique = [item for item in key if item not in field_names]
                if missing_unique:
                    raise ValueError(f"unknown unique constraint fields in entity {name}: {missing_unique}")
                complex_unique = [item for item in key if not isinstance(types[item], str)]
                if complex_unique:
                    raise ValueError(
                        f"unique constraint fields must have scalar types in entity {name}: {complex_unique}"
                    )
                nullable_unique = [item for item in key if nullable[item]]
                if nullable_unique:
                    raise ValueError(
                        f"unique constraint fields must be non-nullable in entity {name}: {nullable_unique}"
                    )
                if key in unique_constraints or key == primary_key:
                    raise ValueError(f"duplicate unique constraint in entity {name}: {key}")
                unique_constraints.append(key)
            entity = EntityContract(name, fields, primary_key, tuple(unique_constraints))
            entities.append(entity)
            entity_by_name[name] = entity

        raw_relationships = value.get("relationships", [])
        if not isinstance(raw_relationships, list):
            raise TypeError("relationships must be a list")
        relationships: list[RelationshipContract] = []
        relation_names = set(entity_by_name)
        for raw in raw_relationships:
            if not isinstance(raw, Mapping):
                raise TypeError("each relationship contract must be a mapping")
            name = _identifier(raw.get("name"), "relationship name")
            if name in relation_names:
                raise ValueError(f"duplicate entity/relationship relation name: {name}")
            relation_names.add(name)

            source_entity = _identifier(raw.get("source_entity"), "source_entity")
            target_entity = _identifier(raw.get("target_entity"), "target_entity")
            if source_entity not in entity_by_name:
                raise ValueError(f"relationship {name!r} references unknown source entity {source_entity!r}")
            if target_entity not in entity_by_name:
                raise ValueError(f"relationship {name!r} references unknown target entity {target_entity!r}")

            source_key = _parse_name_list(raw.get("source_key"), f"source_key for relationship {name}")
            target_key = _parse_name_list(raw.get("target_key"), f"target_key for relationship {name}")
            if not source_key or len(source_key) != len(target_key):
                raise ValueError(
                    f"relationship {name!r} must define equally sized, non-empty source_key and target_key lists"
                )
            source_contract = entity_by_name[source_entity]
            target_contract = entity_by_name[target_entity]
            source_candidate_keys = set(source_contract.unique_constraints)
            target_candidate_keys = set(target_contract.unique_constraints)
            if source_contract.primary_key:
                source_candidate_keys.add(source_contract.primary_key)
            if target_contract.primary_key:
                target_candidate_keys.add(target_contract.primary_key)
            if source_key not in source_candidate_keys:
                raise ValueError(
                    f"relationship {name!r} source_key must reference a declared primary or unique key "
                    f"on entity {source_entity}"
                )
            if target_key not in target_candidate_keys:
                raise ValueError(
                    f"relationship {name!r} target_key must reference a declared primary or unique key "
                    f"on entity {target_entity}"
                )
            source_fields = {field.name: field for field in source_contract.fields}
            target_fields = {field.name: field for field in target_contract.fields}
            for source_name, target_name in zip(source_key, target_key):
                if source_name not in source_fields:
                    raise ValueError(f"unknown source key {source_entity}.{source_name} in relationship {name}")
                if target_name not in target_fields:
                    raise ValueError(f"unknown target key {target_entity}.{target_name} in relationship {name}")
                if (
                    not isinstance(source_fields[source_name].logical_type, str)
                    or not isinstance(target_fields[target_name].logical_type, str)
                ):
                    raise TypeError(f"relationship {name!r} keys must use scalar logical types")
                if source_fields[source_name].logical_type != target_fields[target_name].logical_type:
                    raise TypeError(
                        f"relationship {name!r} key type mismatch: "
                        f"{source_entity}.{source_name} is {source_fields[source_name].logical_type}, "
                        f"{target_entity}.{target_name} is {target_fields[target_name].logical_type}"
                    )
                if source_fields[source_name].nullable or target_fields[target_name].nullable:
                    raise ValueError(f"relationship {name!r} key fields must be non-nullable")

            cardinality = raw.get("cardinality")
            if cardinality not in _CARDINALITIES:
                raise ValueError(
                    f"relationship {name!r} cardinality must be one of {sorted(_CARDINALITIES)}"
                )
            direction = raw.get("direction", "directed")
            if direction not in {"directed", "undirected"}:
                raise ValueError(f"relationship {name!r} direction must be directed or undirected")

            attributes = _parse_fields(
                raw.get("attributes", []), f"attributes for relationship {name}", allow_empty=True
            )
            generated_names = (
                [f"source_{item}" for item in source_key]
                + [f"target_{item}" for item in target_key]
            )
            all_names = generated_names + [field.name for field in attributes]
            if len(set(all_names)) != len(all_names):
                raise ValueError(f"relationship {name!r} has colliding generated key/attribute columns")

            primary_key = _parse_name_list(
                raw.get("primary_key", []), f"primary_key for relationship {name}"
            )
            if len(set(primary_key)) != len(primary_key):
                raise ValueError(f"duplicate primary_key field in relationship {name}")
            nullable = {
                **{f"source_{item}": False for item in source_key},
                **{f"target_{item}": False for item in target_key},
                **{field.name: field.nullable for field in attributes},
            }
            missing = [item for item in primary_key if item not in nullable]
            if missing:
                raise ValueError(f"unknown primary_key fields in relationship {name}: {missing}")
            nullable_keys = [item for item in primary_key if nullable[item]]
            if nullable_keys:
                raise ValueError(
                    f"primary_key fields must be non-nullable in relationship {name}: {nullable_keys}"
                )

            relationships.append(RelationshipContract(
                name, source_entity, target_entity, source_key, target_key,
                cardinality, direction, attributes, primary_key,
            ))

        model_version = value.get("model_version", "1")
        if not isinstance(model_version, str) or not model_version.strip():
            raise ValueError("model_version must be a non-empty string")
        return cls(str(version), model_kind, tuple(entities), tuple(relationships), model_version)

    def to_target_contract(self) -> TargetContract:
        """Lower the logical database model to the engine's Arrow relation contract."""
        relations: list[dict[str, Any]] = []
        for entity in self.entities:
            relations.append({
                "name": entity.name,
                "columns": [
                    {"name": field.name, "type": logical_type_to_value(field.logical_type), "nullable": field.nullable}
                    for field in entity.fields
                ],
                "primary_key": list(entity.primary_key),
            })
        for relationship in self.relationships:
            source_entity = self.entity(relationship.source_entity)
            target_entity = self.entity(relationship.target_entity)
            source_fields = {field.name: field for field in source_entity.fields}
            target_fields = {field.name: field for field in target_entity.fields}
            columns = [
                {"name": f"source_{name}", "type": source_fields[name].logical_type, "nullable": False}
                for name in relationship.source_key
            ] + [
                {"name": f"target_{name}", "type": target_fields[name].logical_type, "nullable": False}
                for name in relationship.target_key
            ] + [
                {"name": field.name, "type": logical_type_to_value(field.logical_type), "nullable": field.nullable}
                for field in relationship.attributes
            ]
            relations.append({
                "name": relationship.name,
                "columns": columns,
                "primary_key": list(relationship.primary_key),
            })
        return TargetContract.from_dict({"contract_version": "1", "relations": relations})

    def entity(self, name: str) -> EntityContract:
        for entity in self.entities:
            if entity.name == name:
                return entity
        raise KeyError(f"database contract has no entity named {name!r}")


class DatabaseArrowSink(Protocol):
    """Destination contract that receives the full logical database schema."""
    def begin(self, source: Any, contract: DatabaseContract) -> None: ...
    def write_batch(self, relation: str, batch: Any) -> None: ...
    def commit(self) -> None: ...
    def rollback(self) -> None: ...


class _DatabaseSinkAdapter:
    def __init__(self, sink: DatabaseArrowSink, contract: DatabaseContract) -> None:
        self.sink = sink
        self.contract = contract

    def begin(self, source: Any, target: TargetContract) -> None:
        self.sink.begin(source, self.contract)

    def write_batch(self, relation: str, batch: Any) -> None:
        self.sink.write_batch(relation, batch)

    def commit(self) -> None:
        self.sink.commit()

    def rollback(self) -> None:
        self.sink.rollback()


def _validate_sink_capabilities(sink: Any, contract: DatabaseContract) -> None:
    provider = getattr(sink, "capabilities", None)
    if provider is None:
        return
    advertised = provider() if callable(provider) else provider
    from .capabilities import require_database_contract_capabilities
    require_database_contract_capabilities(
        contract,
        advertised,
        require_referential_integrity=bool(contract.relationships),
        require_transactions=True,
    )


def write_database_plan_results(
    catalog: Any,
    database_contract: DatabaseContract | Mapping[str, Any],
    execution_plan: Any,
    sink: DatabaseArrowSink,
    *,
    engine: Any = None,
    batch_size: int | None = None,
) -> ConversionResult:
    """Execute a relational DAG lowered from a generic database model contract."""
    from .dag import write_execution_plan_results
    contract = (
        database_contract if isinstance(database_contract, DatabaseContract)
        else DatabaseContract.from_dict(database_contract)
    )
    _validate_sink_capabilities(sink, contract)
    return write_execution_plan_results(
        catalog, contract.to_target_contract(), execution_plan,
        _DatabaseSinkAdapter(sink, contract), engine=engine, batch_size=batch_size,
    )


def write_database_mapping_results(
    catalog: Any,
    database_contract: DatabaseContract | Mapping[str, Any],
    mapping_plan: MappingPlan | Mapping[str, Any],
    sink: DatabaseArrowSink,
    *,
    engine: Any = None,
    batch_size: int | None = None,
) -> ConversionResult:
    """Execute a simple mapping against a generic database model contract."""
    from .pipeline import write_datafusion_results
    contract = (
        database_contract if isinstance(database_contract, DatabaseContract)
        else DatabaseContract.from_dict(database_contract)
    )
    _validate_sink_capabilities(sink, contract)
    return write_datafusion_results(
        catalog, contract.to_target_contract(), mapping_plan,
        _DatabaseSinkAdapter(sink, contract), engine=engine, batch_size=batch_size,
    )


def _identifier(value: Any, label: str) -> str:
    import re
    if not isinstance(value, str) or not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", value):
        raise ValueError(f"{label} must be a simple identifier")
    return value


def _parse_name_list(value: Any, label: str) -> tuple[str, ...]:
    if not isinstance(value, list):
        raise TypeError(f"{label} must be a list")
    return tuple(_identifier(item, label) for item in value)


def _parse_fields(
    value: Any, label: str, *, allow_empty: bool = False
) -> tuple[ColumnContract, ...]:
    if not isinstance(value, list) or (not allow_empty and not value):
        raise ValueError(f"{label} must be a {'possibly empty' if allow_empty else 'non-empty'} list")
    fields: list[ColumnContract] = []
    seen: set[str] = set()
    for raw in value:
        if not isinstance(raw, Mapping):
            raise TypeError(f"each field in {label} must be a mapping")
        name = _identifier(raw.get("name"), f"field name in {label}")
        if name in seen:
            raise ValueError(f"duplicate field {name!r} in {label}")
        seen.add(name)
        logical_type = parse_logical_type(raw.get("type"), f"{label}.{name}")
        nullable = raw.get("nullable", True)
        if not isinstance(nullable, bool):
            raise TypeError(f"nullable must be boolean in {label}.{name}")
        fields.append(ColumnContract(name, logical_type, nullable))
    return tuple(fields)
