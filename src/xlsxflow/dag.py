"""Declarative relational DAG plans compiled to DataFusion SQL."""
from __future__ import annotations

from dataclasses import dataclass
import math
from typing import Any, Mapping, Sequence

from .engine import DataFusionEngine
from .model import ConversionResult, TargetContract


_IDENTIFIER_CHARS = set("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789_")
_BINARY_OPS = {
    "eq": "=", "ne": "<>", "lt": "<", "lte": "<=",
    "gt": ">", "gte": ">=", "add": "+", "subtract": "-",
    "multiply": "*", "divide": "/", "modulo": "%",
    "and": "AND", "or": "OR", "like": "LIKE",
}
_AGGREGATES = {"count": "COUNT", "sum": "SUM", "avg": "AVG", "min": "MIN", "max": "MAX"}
_WINDOW_RANKING = {"row_number": "ROW_NUMBER", "rank": "RANK", "dense_rank": "DENSE_RANK"}
_WINDOW_AGGREGATES = {"count": "COUNT", "sum": "SUM", "avg": "AVG", "min": "MIN", "max": "MAX"}
_WINDOW_OFFSETS = {"lag": "LAG", "lead": "LEAD"}
_CAST_SQL_TYPES = {
    "bool": "BOOLEAN",
    "int8": "TINYINT", "int16": "SMALLINT", "int32": "INTEGER", "int64": "BIGINT",
    "uint8": "UTINYINT", "uint16": "USMALLINT", "uint32": "UINTEGER", "uint64": "UBIGINT",
    "float32": "FLOAT", "float64": "DOUBLE",
    "utf8": "VARCHAR", "binary": "BINARY", "date32": "DATE", "timestamp": "TIMESTAMP",
    "json": "VARCHAR",
}


@dataclass(frozen=True)
class ExecutionPlan:
    """Versioned directed acyclic graph of relational operations."""

    plan_version: str
    nodes: tuple[Mapping[str, Any], ...]
    outputs: tuple[Mapping[str, str], ...]

    @classmethod
    def from_dict(cls, value: Mapping[str, Any]) -> "ExecutionPlan":
        if not isinstance(value, Mapping):
            raise TypeError("execution plan must be a mapping")
        if value.get("plan_version") != "1":
            raise ValueError("plan_version must be '1'")
        raw_nodes = value.get("nodes")
        raw_outputs = value.get("outputs")
        if not isinstance(raw_nodes, list) or not raw_nodes:
            raise ValueError("execution plan must contain a non-empty nodes list")
        if not isinstance(raw_outputs, list) or not raw_outputs:
            raise ValueError("execution plan must contain a non-empty outputs list")

        nodes: list[Mapping[str, Any]] = []
        seen: set[str] = set()
        for raw in raw_nodes:
            if not isinstance(raw, Mapping):
                raise TypeError("each execution node must be a mapping")
            node_id = _identifier(raw.get("id"), "node id")
            if node_id in seen:
                raise ValueError(f"duplicate execution node id: {node_id}")
            seen.add(node_id)
            op = raw.get("op")
            if op not in {
                "scan", "filter", "project", "join", "aggregate",
                "sort", "limit", "distinct", "union_all", "explode", "window",
            }:
                raise ValueError(f"unsupported DAG operation: {op!r}")
            nodes.append(dict(raw))

        outputs: list[Mapping[str, str]] = []
        output_names: set[str] = set()
        for raw in raw_outputs:
            if not isinstance(raw, Mapping):
                raise TypeError("each execution output must be a mapping")
            relation = _identifier(raw.get("relation"), "output relation")
            node_id = _identifier(raw.get("node"), "output node")
            if relation in output_names:
                raise ValueError(f"duplicate execution output relation: {relation}")
            output_names.add(relation)
            outputs.append({"relation": relation, "node": node_id})

        plan = cls("1", tuple(nodes), tuple(outputs))
        plan.topological_nodes()
        return plan

    def topological_nodes(self) -> tuple[Mapping[str, Any], ...]:
        """Return a stable topological order without recursive graph traversal."""
        from collections import deque

        by_id: dict[str, Mapping[str, Any]] = {}
        for node in self.nodes:
            node_id = _identifier(node.get("id"), "node id")
            if node_id in by_id:
                raise ValueError(f"duplicate execution node id: {node_id}")
            by_id[node_id] = node

        dependencies = {
            node_id: _dependencies(node)
            for node_id, node in by_id.items()
        }
        consumers: dict[str, list[str]] = {node_id: [] for node_id in by_id}
        indegree: dict[str, int] = {}
        for node_id, inputs in dependencies.items():
            missing = [item for item in inputs if item not in by_id]
            if missing:
                raise ValueError(f"node {node_id!r} references missing inputs: {missing}")
            # A repeated dependency is still a repeated edge in the plan graph.
            indegree[node_id] = len(inputs)
            for dependency in inputs:
                consumers[dependency].append(node_id)

        for output in self.outputs:
            node_id = output["node"]
            if node_id not in by_id:
                raise ValueError(f"execution output references missing node: {node_id}")

        ready = deque(node_id for node_id in by_id if indegree[node_id] == 0)
        ordered: list[Mapping[str, Any]] = []
        while ready:
            node_id = ready.popleft()
            ordered.append(by_id[node_id])
            for consumer in consumers[node_id]:
                indegree[consumer] -= 1
                if indegree[consumer] == 0:
                    ready.append(consumer)

        if len(ordered) != len(by_id):
            cyclic = [node_id for node_id, degree in indegree.items() if degree > 0]
            raise ValueError(
                "execution plan contains a cycle involving nodes: "
                + ", ".join(cyclic[:8])
            )
        return tuple(ordered)


def _identifier(value: Any, label: str) -> str:
    if (
        not isinstance(value, str) or not value
        or value[0].isdigit()
        or any(char not in _IDENTIFIER_CHARS for char in value)
    ):
        raise ValueError(f"{label} must be a simple identifier")
    return value


def _quote(value: str) -> str:
    return '"' + _identifier(value, "SQL identifier").replace('"', '""') + '"'


def _dependencies(node: Mapping[str, Any]) -> tuple[str, ...]:
    op = node["op"]
    if op == "scan":
        return ()
    if op in {"filter", "project", "aggregate", "sort", "limit", "distinct", "explode", "window"}:
        return (_identifier(node.get("input"), f"{op} input"),)
    if op == "join":
        return (
            _identifier(node.get("left"), "join left input"),
            _identifier(node.get("right"), "join right input"),
        )
    if op == "union_all":
        inputs = node.get("inputs")
        if not isinstance(inputs, list) or len(inputs) < 2:
            raise ValueError("union_all must define at least two inputs")
        return tuple(_identifier(item, "union input") for item in inputs)
    raise ValueError(f"unsupported DAG operation: {op!r}")


def _sql_literal(value: Any) -> str:
    if value is None:
        return "NULL"
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if not math.isfinite(value):
            raise ValueError("numeric literals must be finite")
        return repr(value)
    if isinstance(value, str):
        return "'" + value.replace("'", "''") + "'"
    raise TypeError("DAG literals must be null, boolean, number, or string")


def _compile_expr(value: Any) -> str:
    if not isinstance(value, Mapping):
        raise TypeError("expression nodes must be mappings")
    if set(value) == {"column"}:
        return _quote(_identifier(value["column"], "column reference"))
    if set(value) == {"literal"}:
        return _sql_literal(value["literal"])
    if "op" not in value:
        raise ValueError("an expression must define column, literal, or op")
    op = value.get("op")
    args = value.get("args")
    if not isinstance(args, list):
        raise TypeError(f"expression {op!r} requires an args list")
    compiled = [_compile_expr(arg) for arg in args]

    if op == "if_else":
        _arity(op, compiled, 3)
        return f"(CASE WHEN {compiled[0]} THEN {compiled[1]} ELSE {compiled[2]} END)"
    if op in {"cast", "try_cast"}:
        _arity(op, compiled, 2)
        target = args[1]
        if not isinstance(target, Mapping) or set(target) != {"literal"}:
            raise TypeError(f"{op} requires its second argument to be a literal logical type name")
        logical_type = target["literal"]
        if not isinstance(logical_type, str) or logical_type not in _CAST_SQL_TYPES:
            raise ValueError(f"unsupported {op} target type: {logical_type!r}")
        function = "TRY_CAST" if op == "try_cast" else "CAST"
        return f"{function}({compiled[0]} AS {_CAST_SQL_TYPES[logical_type]})"
    if op in _BINARY_OPS:
        minimum = 2 if op in {"and", "or"} else 2
        if len(compiled) < minimum or (op not in {"and", "or"} and len(compiled) != 2):
            raise ValueError(f"operator {op!r} has invalid arity")
        token = _BINARY_OPS[op]
        if op in {"and", "or"}:
            return "(" + f" {token} ".join(compiled) + ")"
        return f"({compiled[0]} {token} {compiled[1]})"
    if op == "not":
        _arity(op, compiled, 1)
        return f"(NOT {compiled[0]})"
    if op in {"is_null", "is_not_null"}:
        _arity(op, compiled, 1)
        suffix = "IS NULL" if op == "is_null" else "IS NOT NULL"
        return f"({compiled[0]} {suffix})"
    if op == "in":
        if len(compiled) < 2:
            raise ValueError("operator 'in' requires a value and at least one candidate")
        return f"({compiled[0]} IN ({', '.join(compiled[1:])}))"
    if op in {"lower", "upper"}:
        _arity(op, compiled, 1)
        return f"{op.upper()}({compiled[0]})"
    if op in {"concat", "coalesce"}:
        if len(compiled) < 2:
            raise ValueError(f"function {op!r} requires at least two arguments")
        return f"{op.upper()}({', '.join(compiled)})"
    raise ValueError(f"unsupported expression operator: {op!r}")


def _arity(op: str, args: Sequence[str], expected: int) -> None:
    if len(args) != expected:
        raise ValueError(f"operator {op!r} requires exactly {expected} argument(s)")


def _node_columns(
    node: Mapping[str, Any],
    columns_by_node: Mapping[str, tuple[str, ...]],
    source_tables: Mapping[str, Any],
) -> tuple[str, ...]:
    op = node["op"]
    if op == "scan":
        relation = _identifier(node.get("relation"), "source relation")
        if relation not in source_tables:
            raise KeyError(f"source catalog has no relation {relation!r}")
        return tuple(source_tables[relation].column_names)
    if op in {"filter", "sort", "limit", "distinct"}:
        return columns_by_node[node["input"]]
    if op == "project":
        return _named_expressions(node.get("columns"), "project columns")
    if op == "join":
        selection = node.get("select")
        if not isinstance(selection, list) or not selection:
            raise ValueError("join must define a non-empty select list")
        return _named_selection(selection, {"left", "right"}, "join select")
    if op == "aggregate":
        groups = _named_expressions(node.get("group_by", []), "aggregate group_by", allow_empty=True)
        measures = node.get("measures")
        if not isinstance(measures, list) or not measures:
            raise ValueError("aggregate must define a non-empty measures list")
        if any(not isinstance(item, Mapping) for item in measures):
            raise TypeError("each aggregate measure must be a mapping")
        measure_names = tuple(_identifier(item.get("name"), "aggregate measure name") for item in measures)
        all_names = groups + measure_names
        if len(set(all_names)) != len(all_names):
            raise ValueError("aggregate output names must be unique")
        return all_names
    if op == "explode":
        source = columns_by_node[node["input"]]
        source_column = _identifier(node.get("column"), "explode column")
        if source_column not in source:
            raise KeyError(f"explode input has no column {source_column!r}")
        output_column = _identifier(node.get("output_column", source_column), "explode output column")
        if output_column in source and output_column != source_column:
            raise ValueError(f"explode output column {output_column!r} collides with an existing column")
        return tuple(output_column if name == source_column else name for name in source)
    if op == "window":
        return _window_output_columns(node, columns_by_node[node["input"]])
    if op == "union_all":
        inputs = _dependencies(node)
        first = columns_by_node[inputs[0]]
        if any(columns_by_node[item] != first for item in inputs[1:]):
            raise ValueError("union_all inputs must have identical column names and order")
        return first
    raise ValueError(f"unsupported DAG operation: {op!r}")


def _named_expressions(
    items: Any, label: str, *, allow_empty: bool = False
) -> tuple[str, ...]:
    if not isinstance(items, list) or (not allow_empty and not items):
        raise ValueError(f"{label} must be a {'possibly empty' if allow_empty else 'non-empty'} list")
    for item in items:
        if not isinstance(item, Mapping) or "expr" not in item:
            raise ValueError(f"each {label} entry must define an expression")
    names = tuple(_identifier(item.get("name"), f"{label} name") for item in items)
    if len(set(names)) != len(names):
        raise ValueError(f"{label} names must be unique")
    for item in items:
        _compile_expr(item["expr"])
    return names


def _named_selection(
    items: Any, sides: set[str], label: str
) -> tuple[str, ...]:
    if not isinstance(items, list) or not items:
        raise ValueError(f"{label} must be a non-empty list")
    names: list[str] = []
    for item in items:
        if not isinstance(item, Mapping):
            raise TypeError(f"each {label} entry must be a mapping")
        names.append(_identifier(item.get("name"), f"{label} name"))
        side = item.get("side")
        if side not in sides:
            raise ValueError(f"{label} side must be one of {sorted(sides)}")
        _identifier(item.get("column"), f"{label} column")
    if len(set(names)) != len(names):
        raise ValueError(f"{label} names must be unique")
    return tuple(names)


def _window_output_columns(
    node: Mapping[str, Any], source_columns: tuple[str, ...]
) -> tuple[str, ...]:
    """Validate window specifications and return source plus computed columns."""
    items = node.get("columns")
    if not isinstance(items, list) or not items:
        raise ValueError("window must define a non-empty columns list")
    names: list[str] = []
    for item in items:
        if not isinstance(item, Mapping):
            raise TypeError("each window column must be a mapping")
        name = _identifier(item.get("name"), "window column name")
        function = item.get("function")
        if function not in set(_WINDOW_RANKING) | set(_WINDOW_AGGREGATES) | set(_WINDOW_OFFSETS):
            raise ValueError(f"unsupported window function: {function!r}")
        if function in _WINDOW_RANKING:
            if "column" in item or "offset" in item or "default" in item:
                raise ValueError(f"{function} does not accept column, offset or default")
        else:
            column = _identifier(item.get("column"), f"{function} column")
            if column not in source_columns:
                raise KeyError(f"window input has no column {column!r}")
            if function in _WINDOW_OFFSETS:
                offset = item.get("offset", 1)
                if not isinstance(offset, int) or isinstance(offset, bool) or offset < 0:
                    raise ValueError(f"{function} offset must be a non-negative integer")
                if "default" in item:
                    _compile_expr(item["default"])
        names.append(name)
    if len(set(names)) != len(names):
        raise ValueError("window column names must be unique")
    collisions = set(names) & set(source_columns)
    if collisions:
        raise ValueError(f"window output columns collide with input columns: {sorted(collisions)}")

    partition_by = node.get("partition_by", [])
    if not isinstance(partition_by, list):
        raise TypeError("window partition_by must be a list")
    for column in partition_by:
        if _identifier(column, "window partition column") not in source_columns:
            raise KeyError(f"window input has no partition column {column!r}")

    order_by = node.get("order_by", [])
    if not isinstance(order_by, list):
        raise TypeError("window order_by must be a list")
    for item in order_by:
        if not isinstance(item, Mapping):
            raise TypeError("each window order key must be a mapping")
        column = _identifier(item.get("column"), "window order column")
        if column not in source_columns:
            raise KeyError(f"window input has no order column {column!r}")
        if item.get("direction", "asc") not in {"asc", "desc"}:
            raise ValueError("window order direction must be asc or desc")
        if item.get("nulls") is not None and item.get("nulls") not in {"first", "last"}:
            raise ValueError("window order nulls must be first or last")
    if any(item.get("function") in set(_WINDOW_RANKING) | set(_WINDOW_OFFSETS) for item in items) and not order_by:
        raise ValueError("ranking, lag and lead window functions require order_by")
    return tuple(source_columns) + tuple(names)


def _compile_window_sql(node: Mapping[str, Any], source_columns: tuple[str, ...]) -> str:
    """Compile a safe set of window-function expressions over one source relation."""
    output_columns = _window_output_columns(node, source_columns)
    alias = _quote("input_rows")
    partition_by = node.get("partition_by", [])
    order_by = node.get("order_by", [])
    over_parts: list[str] = []
    if partition_by:
        over_parts.append("PARTITION BY " + ", ".join(
            f"{alias}.{_quote(_identifier(item, 'window partition column'))}"
            for item in partition_by
        ))
    if order_by:
        terms = []
        for item in order_by:
            column = f"{alias}.{_quote(_identifier(item.get('column'), 'window order column'))}"
            term = f"{column} {item.get('direction', 'asc').upper()}"
            if item.get("nulls") is not None:
                term += f" NULLS {item['nulls'].upper()}"
            terms.append(term)
        over_parts.append("ORDER BY " + ", ".join(terms))
    over = " OVER (" + " ".join(over_parts) + ")"

    projections = [f"{alias}.{_quote(name)}" for name in source_columns]
    for item in node["columns"]:
        name = _identifier(item.get("name"), "window column name")
        function = item["function"]
        if function in _WINDOW_RANKING:
            expression = _WINDOW_RANKING[function] + "()"
        elif function in _WINDOW_AGGREGATES:
            column = _identifier(item.get("column"), f"{function} column")
            expression = f"{_WINDOW_AGGREGATES[function]}({alias}.{_quote(column)})"
        else:
            column = _identifier(item.get("column"), f"{function} column")
            offset = item.get("offset", 1)
            args = [f"{alias}.{_quote(column)}", str(offset)]
            if "default" in item:
                args.append(_compile_expr(item["default"]))
            expression = f"{_WINDOW_OFFSETS[function]}({', '.join(args)})"
        projections.append(f"{expression}{over} AS {_quote(name)}")
    return "SELECT " + ", ".join(projections)


def compile_execution_plan_queries(
    source_tables: Mapping[str, Any],
    target: TargetContract,
    plan: ExecutionPlan | Mapping[str, Any],
) -> dict[str, str]:
    """Compile a declarative operator DAG to DataFusion SQL CTE queries.

    SQL is generated only from validated identifiers, enumerated operators and
    literal values. Plans cannot inject arbitrary SQL fragments.
    """
    parsed = plan if isinstance(plan, ExecutionPlan) else ExecutionPlan.from_dict(plan)
    ordered = parsed.topological_nodes()
    by_id = {node["id"]: node for node in ordered}
    columns_by_node: dict[str, tuple[str, ...]] = {}
    ctes: list[str] = []

    for node in ordered:
        node_id = node["id"]
        op = node["op"]
        deps = _dependencies(node)
        if op == "scan":
            relation = _identifier(node.get("relation"), "source relation")
            if relation not in source_tables:
                raise KeyError(f"source catalog has no relation {relation!r}")
            sql = f"SELECT * FROM {_quote(relation)}"
        elif op == "filter":
            source = _quote(deps[0])
            predicate = _compile_expr(node.get("predicate"))
            sql = f"SELECT * FROM {source} AS {_quote('input_rows')} WHERE {predicate}"
        elif op == "project":
            source = _quote(deps[0])
            items = node.get("columns")
            columns_by_node[node_id] = _named_expressions(items, "project columns")
            expressions = [
                f"{_compile_expr(item['expr'])} AS {_quote(item['name'])}"
                for item in items
            ]
            sql = f"SELECT {', '.join(expressions)} FROM {source} AS {_quote('input_rows')}"
        elif op == "join":
            left, right = deps
            kind = node.get("kind", "inner")
            if kind not in {"inner", "left", "right", "full"}:
                raise ValueError("join kind must be inner, left, right, or full")
            keys = node.get("on")
            if not isinstance(keys, list) or not keys:
                raise ValueError("join must define at least one equijoin key")
            conditions = []
            for key in keys:
                if not isinstance(key, Mapping):
                    raise TypeError("each join key must be a mapping")
                left_column = _quote(_identifier(key.get("left_column"), "left join column"))
                right_column = _quote(_identifier(key.get("right_column"), "right join column"))
                conditions.append(
                    f"{_quote('left_rows')}.{left_column} = {_quote('right_rows')}.{right_column}"
                )
            selections = node.get("select")
            output_columns = _named_selection(selections, {"left", "right"}, "join select")
            expressions = []
            for item in selections:
                side = _identifier(item["side"], "join side")
                field = _quote(_identifier(item["column"], "join select column"))
                alias = _quote(item["name"])
                expressions.append(f"{_quote(side + '_rows')}.{field} AS {alias}")
            sql = (
                f"SELECT {', '.join(expressions)} FROM {_quote(left)} AS {_quote('left_rows')} "
                f"{kind.upper()} JOIN {_quote(right)} AS {_quote('right_rows')} "
                f"ON {' AND '.join(conditions)}"
            )
            columns_by_node[node_id] = output_columns
        elif op == "aggregate":
            source = _quote(deps[0])
            groups = node.get("group_by", [])
            group_names = _named_expressions(groups, "aggregate group_by", allow_empty=True)
            measures = node.get("measures")
            if not isinstance(measures, list) or not measures:
                raise ValueError("aggregate must define a non-empty measures list")
            expressions = [
                f"{_compile_expr(item['expr'])} AS {_quote(item['name'])}"
                for item in groups
            ]
            measure_names: list[str] = []
            for measure in measures:
                if not isinstance(measure, Mapping):
                    raise TypeError("each aggregate measure must be a mapping")
                name = _identifier(measure.get("name"), "aggregate measure name")
                function = measure.get("function")
                if function not in _AGGREGATES:
                    raise ValueError(f"unsupported aggregate function: {function!r}")
                if function == "count" and "expr" not in measure:
                    argument = "*"
                else:
                    argument = _compile_expr(measure.get("expr"))
                expressions.append(f"{_AGGREGATES[function]}({argument}) AS {_quote(name)}")
                measure_names.append(name)
            output_columns = group_names + tuple(measure_names)
            if len(set(output_columns)) != len(output_columns):
                raise ValueError("aggregate output names must be unique")
            sql = f"SELECT {', '.join(expressions)} FROM {source} AS {_quote('input_rows')}"
            if groups:
                group_sql = ", ".join(_compile_expr(item["expr"]) for item in groups)
                sql += f" GROUP BY {group_sql}"
            columns_by_node[node_id] = output_columns
        elif op == "explode":
            source = _quote(deps[0])
            source_columns = columns_by_node[deps[0]]
            column = _identifier(node.get("column"), "explode column")
            if column not in source_columns:
                raise KeyError(f"explode input has no column {column!r}")
            output_column = _identifier(node.get("output_column", column), "explode output column")
            if output_column in source_columns and output_column != column:
                raise ValueError(f"explode output column {output_column!r} collides with an existing column")
            outer = node.get("outer", False)
            if not isinstance(outer, bool):
                raise TypeError("explode outer must be boolean")
            function = "UNNEST_OUTER" if outer else "UNNEST"
            projections = [
                (
                    f"{function}({ _quote('input_rows') }.{_quote(column)}) AS {_quote(output_column)}"
                    if name == column
                    else f"{_quote('input_rows')}.{_quote(name)}"
                )
                for name in source_columns
            ]
            sql = f"SELECT {', '.join(projections)} FROM {source} AS {_quote('input_rows')}"
            columns_by_node[node_id] = tuple(
                output_column if name == column else name for name in source_columns
            )
        elif op == "window":
            source = _quote(deps[0])
            source_columns = columns_by_node[deps[0]]
            _window_output_columns(node, source_columns)
            sql = _compile_window_sql(node, source_columns) + f" FROM {source} AS {_quote('input_rows')}"
            columns_by_node[node_id] = _window_output_columns(node, source_columns)
        elif op == "sort":
            source = _quote(deps[0])
            order_by = node.get("order_by")
            if not isinstance(order_by, list) or not order_by:
                raise ValueError("sort must define a non-empty order_by list")
            order_items = []
            for item in order_by:
                if not isinstance(item, Mapping):
                    raise TypeError("each sort key must be a mapping")
                column = _quote(_identifier(item.get("column"), "sort column"))
                direction = item.get("direction", "asc")
                if direction not in {"asc", "desc"}:
                    raise ValueError("sort direction must be asc or desc")
                order = f"{column} {direction.upper()}"
                nulls = item.get("nulls")
                if nulls is not None:
                    if nulls not in {"first", "last"}:
                        raise ValueError("sort nulls must be first or last")
                    order += f" NULLS {nulls.upper()}"
                order_items.append(order)
            sql = f"SELECT * FROM {source} AS {_quote('input_rows')} ORDER BY {', '.join(order_items)}"
        elif op == "limit":
            source = _quote(deps[0])
            limit = node.get("limit")
            offset = node.get("offset", 0)
            if not isinstance(limit, int) or isinstance(limit, bool) or limit < 0:
                raise ValueError("limit must be a non-negative integer")
            if not isinstance(offset, int) or isinstance(offset, bool) or offset < 0:
                raise ValueError("offset must be a non-negative integer")
            sql = f"SELECT * FROM {source} AS {_quote('input_rows')} LIMIT {limit}"
            if offset:
                sql += f" OFFSET {offset}"
        elif op == "distinct":
            source = _quote(deps[0])
            sql = f"SELECT DISTINCT * FROM {source} AS {_quote('input_rows')}"
        elif op == "union_all":
            sources = [f"SELECT * FROM {_quote(dep)}" for dep in deps]
            sql = " UNION ALL ".join(sources)
            first_cols = columns_by_node[deps[0]]
            if any(columns_by_node[dep] != first_cols for dep in deps[1:]):
                raise ValueError("union_all inputs must have identical column names and order")
            columns_by_node[node_id] = first_cols
        else:
            raise ValueError(f"unsupported DAG operation: {op!r}")

        if node_id not in columns_by_node:
            columns_by_node[node_id] = _node_columns(node, columns_by_node, source_tables)
        ctes.append(f"{_quote(node_id)} AS ({sql})")

    target_names = {relation.name for relation in target.relations}
    output_names = {item["relation"] for item in parsed.outputs}
    if output_names != target_names:
        raise ValueError(
            "execution outputs must match target contract relations; "
            f"missing={sorted(target_names - output_names)}, extra={sorted(output_names - target_names)}"
        )

    queries: dict[str, str] = {}
    for output in parsed.outputs:
        relation = output["relation"]
        node_id = output["node"]
        actual_columns = columns_by_node[node_id]
        expected_columns = tuple(column.name for column in target.relation(relation).columns)
        if actual_columns != expected_columns:
            raise ValueError(
                f"output node {node_id!r} columns do not match target relation {relation!r}: "
                f"expected {expected_columns}, received {actual_columns}"
            )
        queries[relation] = (
            "WITH " + ", ".join(ctes) + f" SELECT * FROM {_quote(node_id)}"
        )
    return queries


def write_execution_plan_results(
    catalog: Any,
    target_contract: TargetContract | Mapping[str, Any],
    execution_plan: ExecutionPlan | Mapping[str, Any],
    sink: Any,
    *,
    engine: DataFusionEngine | None = None,
    batch_size: int | None = None,
) -> ConversionResult:
    """Execute a relational DAG and stream validated Arrow batches to a sink."""
    target = (
        target_contract if isinstance(target_contract, TargetContract)
        else TargetContract.from_dict(target_contract)
    )
    plan = (
        execution_plan if isinstance(execution_plan, ExecutionPlan)
        else ExecutionPlan.from_dict(execution_plan)
    )
    executor = engine or DataFusionEngine(batch_size=batch_size)
    executor.register_tables(catalog.tables)
    queries = compile_execution_plan_queries(catalog.tables, target, plan)
    # Check planned output schemas before opening the destination transaction,
    # including plans whose filters produce no RecordBatches.
    for relation_name, sql in queries.items():
        target.validate_schema(relation_name, executor.schema(sql))
    plans = {name: executor.substrait_json(sql) for name, sql in queries.items()}
    row_counts = {name: 0 for name in queries}
    batch_counts = {name: 0 for name in queries}
    begin_attempted = False
    try:
        begin_attempted = True
        sink.begin(catalog.source, target)
        for relation_name, sql in queries.items():
            for batch in executor.execute_batches(sql):
                target.validate_batch(relation_name, batch)
                sink.write_batch(relation_name, batch)
                row_counts[relation_name] += batch.num_rows
                batch_counts[relation_name] += 1
        sink.commit()
    except Exception:
        if begin_attempted:
            sink.rollback()
        raise
    return ConversionResult(
        source_id=catalog.source.source_id,
        source_sha256=catalog.source.sha256,
        target_relations=tuple(queries),
        row_counts=row_counts,
        batch_counts=batch_counts,
        substrait_plans=plans,
    )
