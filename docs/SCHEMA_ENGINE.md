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

ה־XLSX המקורי נשמר byte-for-byte ב־SourceRecord: raw_blob במצב memory או snapshot file-backed במצב file. במצב file אין עותק מלא של המקור בזיכרון; Shared Strings גדולים מאונדקסים בקובץ SQLite זמני; רק טבלאות קטנות נשארות בזיכרון. relation rows ו־uncompressed package-part BLOBs אינם חייבים להיות materialized יחד.

## חוזה מסד נתונים כללי

`DatabaseContract` הוא המודל הלוגי שמעל `TargetContract`. הוא מתאר model_kind מתוך relational/document/graph/key_value/columnar/hybrid, אוספי ישויות, שדות, מפתחות וקשרים בין ישויות. קשר כולל source/target entities, מפתחות תואמים, cardinality וכיווניות. שדות JSON מאפשרים להעביר ערכי מסמך מקוננים, ושדות binary נשארים payloads אטומים.

ההורדה ל־Arrow מנרמלת כל ישות ליחס וכל קשר ליחס קשת עם source/target key columns. DataFusion מבצע את פעולות ה־DAG על היחסים האלה. `DatabaseArrowSink` מקבל את החוזה הלוגי המלא ב־begin(), ולכן adapter יכול לממש את אותו פלט כטבלאות SQL, collections, nodes/edges או key/value entries.

```python
from xlsxflow import DatabaseContract, ExecutionPlan, write_database_plan_results

contract = DatabaseContract.from_dict(database_definition)
with read_xlsx_arrow("book.xlsx", storage="parquet") as catalog:
    result = write_database_plan_results(catalog, contract, plan, MyDatabaseSink())
```

סכמת CUE נמצאת ב־`schemas/database.cue` ומאומתת באמצעות `validate_with_cue(value, "database", "#DatabaseContract")`.

המודל הוא שכבת ביניים ניטרלית ולא הבטחה שכל תכונה ייחודית של כל DB תיוצג אוטומטית. תכונות ספק ייעודיות כגון indexes, partitioning, TTL, consistency levels או transaction isolation נשארות באחריות adapter או extensions מפורשים.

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
- schemas/database.cue — #DatabaseContract למודלי relational/document/graph/key_value/columnar/hybrid.
- schemas/capabilities.cue — #TargetCapabilities לפרופיל התמיכה והאכיפה של מתאם יעד.

    from xlsxflow import validate_with_cue
    validate_with_cue(target_definition, "target", "#TargetContract")
    validate_with_cue(plan_definition, "plan", "#ExecutionPlan")
    validate_with_cue(database_definition, "database", "#DatabaseContract")
    validate_with_cue(adapter_capabilities, "capabilities", "#TargetCapabilities")

## Substrait

DataFusionEngine.substrait_json(sql) מפיק ייצוג JSON, ו־substrait_bytes(sql) מפיק protobuf bytes של תוכנית Substrait. write_execution_plan_results() שומר את הייצוג Substrait של כל יחסי הפלט ב־ConversionResult.substrait_plans.

Substrait מייצג תוכניות יחסיות. הוא אינו מחליף את קטלוג OPC ואינו מתאר את הבתים של חלקי ZIP. תוכן של חלק מוטמע נשאר BLOB אטום.

## שימור ואחריות

- read_xlsx_arrow() שומרת את ה־XLSX המקורי פעם אחת.
- package-part contents נשארים מחוץ ל־Arrow/Parquet כברירת מחדל ונשלפים לפי דרישה.
- DataFusion אינו כותב בעצמו לכל DB. ה־sink/connector הוא שכבת היעד.
- מפתחות ראשיים מוגדרים בחוזה, אך האכיפה הפיזית היא באחריות היעד.
- שמירת BLOB המקור וחלקי OPC אינה תלויה בתוצאות DataFusion.

## מקור XLSX file-backed

לצמצום שיא הזיכרון בקבצים גדולים, `read_xlsx_arrow(..., source_storage="file")` יוצר snapshot מדויק של המקור בדיסק ומחשב hash בהעתקה בחתיכות מוגבלות. `xlsxopc` פותח את ה־ZIP ישירות מהנתיב, וגם קריאת גיליונות, אובייקטים, תאים ומבני XML אינה קוראת את כל קובץ המקור ל־bytes.

האפשרויות הן:
- `source_storage="memory"` — תאימות לאחור; `SourceRecord.raw_blob` מכיל bytes.
- `source_storage="file"` — `raw_blob=None`, ו־`source_path` מצביע ל־snapshot זמני. אפשר להשתמש ב־`SourceRecord.open()`, `read_bytes()` או `iter_chunks()`.

כאשר `source_storage="file"` יש להשתמש ב־ArrowCatalog כ־context manager או לקרוא ל־`close()`. סגירתו מוחקת את קובץ המקור הזמני; אין לשמור את `source_path` מעבר למחזור החיים של הקטלוג. מתאם יעד שזקוק ל־BLOB יכול לקרוא `iter_chunks()` ולהזרים אותו ישירות לאחסון.


## טיפוסים רקורסיביים

`TargetContract` ו־`DatabaseContract` תומכים בטיפוסים Arrow-native:
- `decimal`: precision ו־scale מפורשים.
- `list`: טיפוס איבר רקורסיבי.
- `struct`: שדות פנימיים עם שם, טיפוס ו־nullable.
- `map`: מפתח סקלרי וערך רקורסיבי.

הטיפוסים נשמרים בחוזה ומאומתים מול Arrow Schema לפני פתיחת טרנזקציית היעד. מיפוי פשוט יכול להעביר שדה מורכב ללא שינוי; cast מפורש נשאר מוגבל לטיפוסים הסקלריים הנתמכים. SQLite reference adapter דוחה טיפוסים מורכבים שאינו יודע לאחסן באופן נאמן, במקום לבצע המרה שקטה ל־TEXT.


### Decimal casts

Explicit mapping casts support all scalar logical types plus parameterized decimal types. A decimal cast is compiled to DataFusion `DECIMAL(precision, scale)`; the `null` lossy-conversion policy uses `TRY_CAST`. Lists, structs and maps can be passed through unchanged when source and target Arrow types match, but are not synthesized by a cast expression.


## Nullability של איברי list ו־map

חוזה list יכול להגדיר `element_nullable` וחוזה map יכול להגדיר `value_nullable`; ברירת המחדל לשניהם היא true. המאמת בודק את ה־Arrow child-field metadata וגם את הערכים בכל RecordBatch. הוא עובר על offsets ועל parent-validity masks של מערכים מקוננים בלי ליצור עותקי Arrow מסוננים, וכך מתעלם מערכי child שמאוחסנים מאחורי container null.

 
## מגבלת גודל XML של worksheet

`InventoryOptions.max_xml_size` מגבילה קובצי metadata קטנים (workbook, relationships, drawings ו־properties). `max_worksheet_xml_size` היא מגבלה נפרדת ל־worksheet; ברירת המחדל `None` משתמשת ב־`max_total_uncompressed`. סריקת manifest של worksheet נעשית ב־iterparse ושומרת רק subtree של descriptor נוכחי (`oleObject` או `control`), במקום לטעון עץ worksheet מלא. גם קטלוג תאים ומבני XML פועל בזרימה ומשחרר nodes אחרי עיבודם.


## Extended DAG operators

The declarative plan supports additional operations for nested and analytical data:

- `explode` expands a list/map column into one row per element while preserving the other source columns. The expanded value replaces the source collection column by default; `output_column` can rename it. `outer: true` uses DataFusion `unnest_outer` so NULL/empty collections produce a row with a NULL element.
- `window` appends `row_number`, `rank`, `dense_rank`, `lag`, `lead`, and windowed `count`/`sum`/`avg`/`min`/`max`. Partition and ordering keys are explicit and validated against input columns.
- Expression `if_else` compiles to CASE WHEN.
- Expression `cast` and `try_cast` use a strict whitelist of scalar logical types. No raw SQL types or fragments are accepted.

Example plan fragment:

```json
{
  "id": "expanded",
  "op": "explode",
  "input": "source",
  "column": "tags",
  "output_column": "tag",
  "outer": false
}
```

Window plans declare `partition_by`, `order_by`, and named functions; the compiler adds their outputs while preserving source columns. DataFusion validates the resulting Arrow schema against the declared target contract before a destination transaction begins.


## Shared Strings and bounded-memory lookup

Worksheet cell iteration has a separate `max_shared_strings_size` cap (default: `max_total_uncompressed`). Small `sharedStrings.xml` parts are indexed in memory; once the uncompressed XML exceeds the 1 MiB internal threshold, the part is parsed incrementally and the resulting index is stored in a temporary SQLite database. Only the current rich-text `si` item and a bounded insertion batch are held while indexing. The temporary database is closed and removed when iteration completes, fails, or the generator is closed early.

`max_xml_size` remains dedicated to small workbook/relationship metadata. This avoids rejecting large shared-string parts merely because they exceed the metadata XML limit. `InventoryOptions.max_shared_strings_size` exposes the independent cap through the database-neutral inventory pipeline.

The disk-backed lookup bounds the *lookup index* memory; it does not override `include_package_part_blobs`. When package-part BLOB retention is enabled, the caller has explicitly requested those decompressed parts to be retained in the sink. For lower peak memory use `include_package_part_blobs=False` and preserve the original XLSX through the source snapshot.


Benchmark the disk-backed Shared Strings path with:

```bash
python benchmarks/benchmark_large_xlsx.py --rows 1000000 --shared-strings --storage parquet --source-storage file
```

This generates one distinct shared string per row, writes the synthetic SST incrementally, and reports peak RSS and ingestion time. Run it in a separate process from the inline-string benchmark when comparing peak memory.
