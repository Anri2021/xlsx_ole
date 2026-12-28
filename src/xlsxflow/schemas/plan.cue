package xlsxflow

#Identifier: string & =~"^[A-Za-z_][A-Za-z0-9_]*$"

#Expr: {column: #Identifier} |
    {literal: string | number | bool | null} |
    {
        op: "eq" | "ne" | "lt" | "lte" | "gt" | "gte" |
            "add" | "subtract" | "multiply" | "divide" | "modulo" |
            "and" | "or" | "not" | "like" | "is_null" | "is_not_null" |
            "in" | "lower" | "upper" | "concat" | "coalesce" |
            "if_else" | "cast" | "try_cast"
        args: [...#Expr]
    }

#ScanNode: {
    id: #Identifier
    op: "scan"
    relation: #Identifier
}

#FilterNode: {
    id: #Identifier
    op: "filter"
    input: #Identifier
    predicate: #Expr
}

#ProjectColumn: {
    name: #Identifier
    expr: #Expr
}

#ProjectNode: {
    id: #Identifier
    op: "project"
    input: #Identifier
    columns: [#ProjectColumn, ...#ProjectColumn]
}

#JoinSelection: {
    name: #Identifier
    side: "left" | "right"
    column: #Identifier
}

#JoinKey: {
    left_column: #Identifier
    right_column: #Identifier
}

#JoinNode: {
    id: #Identifier
    op: "join"
    left: #Identifier
    right: #Identifier
    kind?: "inner" | "left" | "right" | "full"
    on: [#JoinKey, ...#JoinKey]
    select: [#JoinSelection, ...#JoinSelection]
}

#AggregateMeasure: {
    name: #Identifier
    function: "count" | "sum" | "avg" | "min" | "max"
    expr?: #Expr
}

#AggregateNode: {
    id: #Identifier
    op: "aggregate"
    input: #Identifier
    group_by?: [...#ProjectColumn]
    measures: [#AggregateMeasure, ...#AggregateMeasure]
}

#SortKey: {
    column: #Identifier
    direction?: "asc" | "desc"
    nulls?: "first" | "last"
}

#SortNode: {
    id: #Identifier
    op: "sort"
    input: #Identifier
    order_by: [#SortKey, ...#SortKey]
}

#ExplodeNode: {
    id: #Identifier
    op: "explode"
    input: #Identifier
    column: #Identifier
    output_column?: #Identifier
    outer?: bool | *false
}

#WindowColumn: {
    name: #Identifier
    function: "row_number" | "rank" | "dense_rank" |
        "count" | "sum" | "avg" | "min" | "max" | "lag" | "lead"
    column?: #Identifier
    offset?: int & >=0
    default?: #Expr
}

#WindowNode: {
    id: #Identifier
    op: "window"
    input: #Identifier
    partition_by?: [...#Identifier]
    order_by?: [...#SortKey]
    columns: [#WindowColumn, ...#WindowColumn]
}

#LimitNode: {
    id: #Identifier
    op: "limit"
    input: #Identifier
    limit: int & >= 0
    offset?: int & >= 0
}

#DistinctNode: {
    id: #Identifier
    op: "distinct"
    input: #Identifier
}

#UnionAllNode: {
    id: #Identifier
    op: "union_all"
    inputs: [#Identifier, #Identifier, ...#Identifier]
}

#PlanNode: #ScanNode | #FilterNode | #ProjectNode | #JoinNode |
    #AggregateNode | #SortNode | #LimitNode | #DistinctNode | #UnionAllNode |
    #ExplodeNode | #WindowNode

#PlanOutput: {
    relation: #Identifier
    node: #Identifier
}

#ExecutionPlan: {
    plan_version: "1"
    nodes: [#PlanNode, ...#PlanNode]
    outputs: [#PlanOutput, ...#PlanOutput]
}
