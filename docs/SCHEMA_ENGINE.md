# חוזי CUE, Arrow, Substrait ו־DataFusion

מסמך זה מגדיר את מסלול ההמרה ההצהרתי. הוא מטפל במבנים יחסיים ובטבלאות; הוא אינו מפענח קבצים מוטמעים או תוכן בינארי.

## שלוש שכבות חוזה

1. **קטלוג מקור** — xlsxopc ו־xlsxcontract מתארים את חבילת XLSX/OPC, חלקיה, היחסים, הגיליונות, התאים והמטא־נתונים.
2. **חוזה יעד** — CUE ו־TargetContract מתארים יחסים, עמודות, טיפוסים לוגיים, nullability ומפתחות.
3. **תוכנית המרה** — CUE ו־ExecutionPlan מתארים DAG של פעולות יחסיות על טבלאות המקור והביניים.

החוזים מתארים מבנים; הם אינם מבצעים את ההמרה. DataFusion מבצע אופטימיזציה והרצה, Arrow מעביר RecordBatches, ו־Substrait מספק ייצוג נייד לתוכניות היחסיות.

## פעולות ה־DAG

ExecutionPlan מוגדר עם plan_version="1", רשימת צמתים ויחסי פלט. כל צומת מקבל מזהה ייחודי ומפנה לצמתים קודמים. הקומפיילר מבצע מיון טופולוגי ודוחה הפניות חסרות ומעגלים.

| פעולה | הגדרות מרכזיות | משמעות |
|---|---|---|
| scan | relation | קורא relation מתוך Arrow Catalog. |
| filter | input, predicate | מסנן שורות לפי AST של ביטויים. |
| project | input, columns | מחשב עמודות חדשות ומקרין עמודות רצויות. |
| join | left, right, kind, on, select | inner/left/right/full equijoin עם בחירת שדות מפורשת. |
| aggregate | input, group_by, measures | קיבוץ ו־count/sum/avg/min/max. |
| sort | input, order_by | מיון asc/desc ו־NULLS FIRST/LAST. |
| limit | input, limit, offset | הגבלת שורות. |
| distinct | input | הסרת שורות כפולות. |
| union_all | inputs | איחוד יחסים בעלי שמות וסדר עמודות זהים. |

ביטויים אינם SQL חופשי. AST תומך בעמודות, literals ואופרטורים מוגדרים (השוואה, בוליאני, חשבון, IN, בדיקות NULL, lower/upper, concat ו־coalesce). שמות relations ועמודות עוברים ולידציה כמזהים. literals עוברים escaping. הקומפיילר יוצר CTEs מייצגים לכל צומת, ו־DataFusion מבצע אופטימיזציה על התוכנית היחסית.

## דוגמת תוכנית

    plan = {
        "plan_version": "1",
        "nodes": [
            {"id": "cells", "op": "scan", "relation": "cells"},
            {
                "id": "valid_cells",
                "op": "filter",
                "input": "cells",
                "predicate": {
                    "op": "is_not_null",
                    "args": [{"column": "value_text"}],
                },
            },
            {
                "id": "selected",
                "op": "project",
                "input": "valid_cells",
                "columns": [
                    {"name": "sheet", "expr": {"column": "sheet_name"}},
                    {"name": "value", "expr": {"column": "value_text"}},
                ],
            },
        ],
        "outputs": [{"relation": "clean_cells", "node": "selected"}],
    }

יחסי הפלט חייבים להתאים לכל היחסים בחוזה היעד, ושמות וסדר העמודות חייבים להיות זהים. טיפוסי Arrow ו־nullability נבדקים על כל batch לפני כתיבתו ליעד.

## התקנה

    python -m pip install -e ".[engine]"

ה־extra מתקין PyArrow ו־DataFusion. קורא XLSX/OPC הבסיסי נשאר ללא תלות ב־Arrow או DataFusion. אימות חוזים באמצעות CUE CLI דורש התקנה נפרדת של הפקודה cue.

## הפעלת DAG

    from xlsxflow import (
        ExecutionPlan,
        TargetContract,
        read_xlsx_arrow,
        write_execution_plan_results,
    )

    catalog = read_xlsx_arrow("book.xlsx")
    target = TargetContract.from_dict(target_definition)
    plan = ExecutionPlan.from_dict(plan_definition)

    result = write_execution_plan_results(
        catalog,
        target,
        plan,
        MyArrowSink(),
    )

ArrowSink מממש begin(source, target_contract), write_batch(relation, record_batch), commit() ו־rollback(). הוא אחראי לחיבור, ליצירת טבלאות היעד ולטרנזקציות. מנוע ההמרה אינו תלוי בספק DB.

יש מתאם SQLite לדוגמה ב־examples/sqlite_arrow_sink.py. הוא יוצר טבלאות מתוך חוזה היעד, בודק התאמה של טבלאות קיימות, שומר את קובץ המקור ב־_xlsxflow_sources וכותב batches בתוך savepoint אטומי.

## CUE

הסכמות הארוזות:
- schemas/catalog.cue — מודלי רשומות XLSX/OPC.
- schemas/target.cue — #TargetContract.
- schemas/mapping.cue — #MappingPlan למסלול ההקרנות הפשוט.
- schemas/plan.cue — #ExecutionPlan ופעולות ה־DAG.

    from xlsxflow import validate_with_cue

    validate_with_cue(target_definition, "target", "#TargetContract")
    validate_with_cue(plan_definition, "plan", "#ExecutionPlan")

שכבת Python מספקת ולידציה מוקדמת ל־TargetContract ול־ExecutionPlan. CUE מוסיף אימות הצהרתי פורמלי ושימוש חוזר בסכמות מחוץ ל־Python.

## Substrait

DataFusionEngine.substrait_json(sql) מפיק ייצוג JSON, ו־substrait_bytes(sql) מפיק protobuf bytes של תוכנית Substrait. write_execution_plan_results() שומר את הייצוג Substrait של כל יחסי הפלט ב־ConversionResult.substrait_plans.

Substrait מייצג תוכניות יחסיות. הוא אינו מחליף את קטלוג OPC ואינו מתאר את הבתים של חלקי ZIP. תוכן של חלק מוטמע נשאר BLOB אטום.

## ביצועים, שימור ואחריות

- read_xlsx_arrow() שומרת את ה־XLSX המקורי פעם אחת. חלקי ZIP נקראים ומחושבים להם SHA-256 במקטעים של 1 MiB; כברירת מחדל אין העתקת BLOBs לטבלאות Arrow.
- catalog.read_part_bytes(name) שולפת חלק יחיד לפי דרישה מהמקור השמור. אפשר להפעיל include_part_blobs=True אם היעד דורש עמודות בינאריות ב־Arrow.
- iter_xlsx_cells() ו־iter_xlsx_structures() מספקים iterparse מדורג למקור; read_xlsx_cells() ו־read_xlsx_structures() נשארו wrappers שמחזירים tuples. עם זאת, write_xlsx_inventory() ו־read_xlsx_arrow() עדיין אוספים את רשומות/טבלאות הביניים בזיכרון. נדרש שלב נוסף שמחבר את ה־iterators לכתיבת batches ול־Parquet staging כדי לקבל ZIP-to-DB streaming מלא.
- DataFusion אינו כותב בעצמו לכל DB. ה־sink/connector הוא שכבת היעד.
- מפתחות ראשיים מוגדרים בחוזה, אך האכיפה הפיזית היא באחריות היעד.
- שמירת BLOB המקור וחלקי OPC אינה תלויה בתוצאות DataFusion.
