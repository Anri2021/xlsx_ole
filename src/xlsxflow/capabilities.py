"""Preflight validation of logical database contracts against adapter capabilities."""
from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Mapping

from .database import DatabaseContract
from .model import DataTypeSpec

@dataclass(frozen=True)
class TargetCapabilities:
    """Machine-readable feature set advertised by a destination adapter."""

    adapter_id: str
    supported_model_kinds: frozenset[str] = frozenset()
    supported_logical_types: frozenset[str] = frozenset()
    supported_relationship_cardinalities: frozenset[str] = frozenset()
    supports_primary_keys: bool = False
    supports_unique_constraints: bool = False
    supports_referential_integrity: bool = False
    supports_transactions: bool = False
    supports_source_preservation: bool = False

    @classmethod
    def from_dict(cls, value: Mapping[str, Any]) -> "TargetCapabilities":
        if not isinstance(value, Mapping):
            raise TypeError("target capabilities must be a mapping")
        adapter_id = value.get("adapter_id")
        if not isinstance(adapter_id, str) or not adapter_id.strip():
            raise ValueError("adapter_id must be a non-empty string")

        def names(key: str) -> frozenset[str]:
            raw = value.get(key, [])
            if not isinstance(raw, (list, tuple, set, frozenset)):
                raise TypeError(f"{key} must be a sequence of strings")
            if any(not isinstance(item, str) or not item for item in raw):
                raise ValueError(f"{key} must contain non-empty strings")
            return frozenset(raw)

        boolean_names = (
            "supports_primary_keys", "supports_unique_constraints",
            "supports_referential_integrity", "supports_transactions",
            "supports_source_preservation",
        )
        flags = {}
        for key in boolean_names:
            flag = value.get(key, False)
            if not isinstance(flag, bool):
                raise TypeError(f"{key} must be boolean")
            flags[key] = flag

        return cls(
            adapter_id=adapter_id,
            supported_model_kinds=names("supported_model_kinds"),
            supported_logical_types=names("supported_logical_types"),
            supported_relationship_cardinalities=names("supported_relationship_cardinalities"),
            **flags,
        )


@dataclass(frozen=True)
class CapabilityIssue:
    feature: str
    message: str


@dataclass(frozen=True)
class CapabilityReport:
    adapter_id: str
    issues: tuple[CapabilityIssue, ...]

    @property
    def supported(self) -> bool:
        return not self.issues

    def to_dict(self) -> dict[str, Any]:
        return {
            "adapter_id": self.adapter_id,
            "supported": self.supported,
            "issues": [
                {"feature": item.feature, "message": item.message}
                for item in self.issues
            ],
        }


class TargetCapabilityError(ValueError):
    """Raised before execution when an adapter cannot honor a declared contract."""

    def __init__(self, report: CapabilityReport) -> None:
        self.report = report
        details = "; ".join(
            f"{item.feature}: {item.message}" for item in report.issues
        )
        super().__init__(f"adapter {report.adapter_id!r} cannot satisfy database contract: {details}")


def _logical_type_kinds(value: str | DataTypeSpec) -> set[str]:
    if isinstance(value, str):
        return {value}
    if not isinstance(value, DataTypeSpec):
        raise TypeError(f"unsupported logical type descriptor: {type(value).__name__}")
    kinds = {value.kind}
    if value.element_type is not None:
        kinds.update(_logical_type_kinds(value.element_type))
    if value.value_type is not None:
        kinds.update(_logical_type_kinds(value.value_type))
    if value.key_type is not None:
        kinds.add(value.key_type)
    for field in value.fields:
        kinds.update(_logical_type_kinds(field.logical_type))
    return kinds


def check_database_contract_capabilities(
    contract: DatabaseContract,
    capabilities: TargetCapabilities | Mapping[str, Any],
    *,
    require_referential_integrity: bool | None = None,
    require_transactions: bool = False,
    require_source_preservation: bool = False,
) -> CapabilityReport:
    """Return all adapter/contract incompatibilities without opening a transaction."""
    if not isinstance(contract, DatabaseContract):
        raise TypeError("contract must be a DatabaseContract")
    caps = (
        capabilities if isinstance(capabilities, TargetCapabilities)
        else TargetCapabilities.from_dict(capabilities)
    )
    issues: list[CapabilityIssue] = []

    def issue(feature: str, message: str) -> None:
        issues.append(CapabilityIssue(feature, message))

    if contract.model_kind not in caps.supported_model_kinds:
        issue("model_kind", f"{contract.model_kind!r} is not supported")

    fields = []
    for entity in contract.entities:
        fields.extend((f"entity {entity.name}.{field.name}", field) for field in entity.fields)
    for relationship in contract.relationships:
        fields.extend(
            (f"relationship {relationship.name}.{field.name}", field)
            for field in relationship.attributes
        )
    for path, field in fields:
        unsupported = _logical_type_kinds(field.logical_type) - caps.supported_logical_types
        if unsupported:
            issue(
                f"logical_type:{path}",
                "unsupported logical type component(s): " + ", ".join(sorted(unsupported)),
            )

    has_primary_keys = any(entity.primary_key for entity in contract.entities) or any(
        relation.primary_key for relation in contract.relationships
    )
    if has_primary_keys and not caps.supports_primary_keys:
        issue("primary_keys", "the contract declares primary keys but the adapter does not enforce them")

    has_unique_constraints = any(entity.unique_constraints for entity in contract.entities)
    if has_unique_constraints and not caps.supports_unique_constraints:
        issue("unique_constraints", "the contract declares unique constraints but the adapter does not enforce them")

    for relation in contract.relationships:
        if relation.cardinality not in caps.supported_relationship_cardinalities:
            issue(
                f"cardinality:{relation.name}",
                f"{relation.cardinality!r} is not supported",
            )

    needs_integrity = bool(contract.relationships) if require_referential_integrity is None else require_referential_integrity
    if needs_integrity and contract.relationships and not caps.supports_referential_integrity:
        issue("referential_integrity", "relationship endpoints/cardinality cannot be guaranteed by this adapter")
    if require_transactions and not caps.supports_transactions:
        issue("transactions", "the requested operation requires transactional writes")
    if require_source_preservation and not caps.supports_source_preservation:
        issue("source_preservation", "the adapter cannot preserve the exact source artifact")

    return CapabilityReport(caps.adapter_id, tuple(issues))


def require_database_contract_capabilities(
    contract: DatabaseContract,
    capabilities: TargetCapabilities | Mapping[str, Any],
    **requirements: Any,
) -> CapabilityReport:
    """Raise TargetCapabilityError when an adapter cannot honor the contract."""
    report = check_database_contract_capabilities(contract, capabilities, **requirements)
    if not report.supported:
        raise TargetCapabilityError(report)
    return report


__all__ = [
    "CapabilityIssue", "CapabilityReport", "TargetCapabilities",
    "TargetCapabilityError", "check_database_contract_capabilities",
    "require_database_contract_capabilities",
]
