# חוזי CUE, Arrow, Parquet, Substrait ו־DataFusion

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
| scan | relation | קורא relation מתוך Arrow או Parquet Catalog. |
| filter | input, predicate | מסנן שורות לפי AST של ביטויים. |
| project | input, columns | מחשב עמודות חדשות ומקרין עמודות רצויות. |
| join | left, right, kind, on, select | inner/left/right/full equijoin עם בחירת שדות מפורשת. |
| aggregate | input, group_by, measures | קיבוץ ו־count/sum/avg/min/max. |
| sort | input, order_by | מיון asc/desc ו־NULLS FIRST/LAST. |
| limit | input, limit, offset | הגבלת שורות. |
| distinct | input | הסרת שורות כפולות. |
| union_all | inputs | איחוד יחסים בעלי שמות וסדר עמודות זהים. |

ביטויים אינם SQL חופשי. AST תומך בעמודות, literals ואופרטורים מוגדרים (השוואה, בוליאני, חשבון, IN, בדיקות NULL, lower/upper, concat ו־coalesce). שמות relations ועמודות עוברים ולידציה כמזהים. literals עוברים escaping. הקומפיילר יוצר CTEs מייצגים לכל צומת, ו־DataFusion מבצע אופטימיזציה על התוכנית היחסית.

## Parquet staging

ברירת מחדל נשארת storage="memory", שמחזירה pyarrow.Tables. עבור קטלוגים גדולים:

    with read_xlsx_arrow(
        "book.xlsx",
        storage="parquet",
        batch_size=32768,
        staging_directory="/var/tmp/xlsx-staging",
    ) as catalog:
        result = write_execution_plan_results(catalog, target, plan, sink)

במצב זה:
- write_xlsx_inventory() מזרים רשומות תאים ומבני XML ל־Parquet collector.
- ה־collector יוצר Parquet relation נפרד לכל סוג רשומה וכותב במנות מוגבלות.
- ArrowCatalog.tables מחזיק ParquetRelation descriptors עם נתיב, שמות עמודות ומספר שורות.
- DataFusion רושם כל relation דרך SessionContext.register_parquet() וקורא אותו מהדיסק.
- קובצי ה־staging נמחקים בעת יציאה מה־with או catalog.close().

ה־XLSX המקורי נשמר פעם אחת ב־SourceRecord.raw_blob כדי להבטיח byte-for-byte fidelity. לכן המודל אינו חסר זיכרון לחלוטין: ה־source snapshot וה־shared strings מוגבלים/נשמרים בזיכרון. עם זאת, relation rows ו־uncompressed package-part BLOBs אינם חייבים להיות materialized יחד.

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

    with read_xlsx_arrow("book.xlsx", storage="parquet") as catalog:
        target = TargetContract.from_dict(target_definition)
        plan = ExecutionPlan.from_dict(plan_definition)
        result = write_execution_plan_results(catalog, target, plan, MyArrowSink())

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

## Substrait

DataFusionEngine.substrait_json(sql) מפיק ייצוג JSON, ו־substrait_bytes(sql) מפיק protobuf bytes של תוכנית Substrait. write_execution_plan_results() שומר את הייצוג Substrait של כל יחסי הפלט ב־ConversionResult.substrait_plans.

Substrait מייצג תוכניות יחסיות. הוא אינו מחליף את קטלוג OPC ואינו מתאר את הבתים של חלקי ZIP. תוכן של חלק מוטמע נשאר BLOB אטום.

## שימור ואחריות

- read_xlsx_arrow() שומרת את ה־XLSX המקורי פעם אחת.
- package-part contents נשארים מחוץ ל־Arrow/Parquet כברירת מחדל ונשלפים לפי דרישה.
- DataFusion אינו כותב בעצמו לכל DB. ה־sink/connector הוא שכבת היעד.
- מפתחות ראשיים מוגדרים בחוזה, אך האכיפה הפיזית היא באחריות היעד.
- שמירת BLOB המקור וחלקי OPC אינה תלויה בתוצאות DataFusion.
