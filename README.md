# xlsx_ole — XLSX/OPC, CUE, Arrow, Substrait ו־DataFusion

הפרויקט מספק מסלול קריאה והמרה של קובצי XLSX תקניים בלבד. הוא מפריד בין מבנה המקור, חוזי הנתונים, מנוע ההמרה ויעד האחסון.

## הארכיטקטורה

| רכיב | אחריות |
|---|---|
| xlsxopc | קריאת ZIP/OPC של XLSX: חלקי החבילה, Content Types, Relationships, גיליונות, תאים ומבני XML. |
| xlsxcontract | מודל רשומות ניטרלי ליעד, כולל שימור מקור ו־Package Parts. |
| xlsxflow | המרת הקטלוג ל־Arrow, חוזי CUE, קומפילציית DAG והרצת DataFusion. |
| CUE | הגדרת חוזי קטלוג, יעד, DAG ויכולות מתאמי אחסון. |
| Arrow | ייצוג עמודתי בזיכרון ו־RecordBatches להעברת תוצאות. |
| Parquet | staging עמודתי על הדיסק ליחסי המקור לפני ביצוע DataFusion. |
| Substrait | ייצוג נייד של תוכניות המרה יחסיות. |
| DataFusion | אופטימיזציה והרצת השאילתות ותוכניות ההמרה. |
| ArrowSink | ממשק קטן שמממש יעד האחסון הנבחר. |

xlsxduckdb נשאר מתאם אופציונלי ל־DuckDB, ו־applications/xlsx_to_duckdb נשאר יישום נפרד. הם אינם מגדירים את מודל הנתונים האוניברסלי.

## גבול שימור התוכן

- SourceRecord שומר את קובץ ה־XLSX המקורי byte-for-byte: ב־raw_blob במצב memory או בקובץ snapshot במצב file.
- PackagePartRecord.raw_blob זמין במסלול הרשומות של xlsxcontract; אפשר גם לקרוא ולחשב hash לכל חלק בלי לשמור את הבינארי בזיכרון.
- אובייקטים מוטמעים, תמונות, מסמכים וקובצי בינארי אחרים מזוהים ברמת OPC באמצעות קשרים, Content Types, מיקום והפניה ל־Package Part.
- במסלול xlsxflow, חלקי OPC אינם מועתקים לעמודות Arrow כברירת מחדל. הבינארי המקורי נשאר בתוך ה־XLSX השמור ונשלף לפי דרישה באמצעות catalog.read_part_bytes(part_name).
- הבתים המוטמעים נשמרים כפי שהם. אין ניסיון לפענח את תוכנם, להפעילם או להמירם לנתונים סמנטיים.
- כתיבה מחדש של קובץ ZIP אינה מובטחת להיות זהה ברמת סדר החברים, דחיסה או מטא־נתונים; המקור המקורי נשמר בנפרד בדיוק.

חוזי xlsxcontract ו־xlsxflow מתארים XLSX/ZIP/OPC ו־SpreadsheetML תקניים בלבד. שמות כגון `oleObject` וקשרי ActiveX הם מטא־נתונים ברמת החבילה בלבד; תוכן payload מוטמע נשמר כ־bytes אטומים ללא פענוח. חבילת olecore נשארת רכיב תאימות מבודד, אינה מיובאת במסלול XLSX התקני ואינה חלק מהמרת XLSX.

## התקנה

קריאת XLSX/OPC וחוזה הרשומות אינם דורשים מנוע נתונים חיצוני:

    python -m pip install -e .

להפעלת Arrow, Parquet ו־DataFusion:

    python -m pip install -e ".[engine]"

אימות CUE בזמן ריצה דורש התקנה נפרדת של CUE CLI והוספת הפקודה cue ל־PATH. אפשר לאמת גם פרופיל יכולות מתאם באמצעות `validate_with_cue(profile, "capabilities", "#TargetCapabilities")`. אין תלות Python חובה ב־Go או ב־CUE.

## המרה פשוטה באמצעות MappingPlan

מסלול MappingPlan מתאים להקרנות ישירות: בחירת עמודות, ערכים קבועים, casts וערכי ברירת מחדל. דוגמת השימוש המלאה נמצאת בבדיקות tests/test_xlsxflow.py ובמסמך SCHEMA_ENGINE.

## תוכניות DAG יחסיות

לזרימות מורכבות משתמשים ב־ExecutionPlan. התוכנית היא DAG הצהרתי של פעולות נתונים — ללא SQL חופשי:

- scan — מקור מתוך טבלת Arrow או Parquet.
- filter — תנאי סינון מבוסס AST של ביטויים.
- project — בחירת עמודות וחישוב ביטויים.
- join — חיבור יחסים מסוג inner/left/right/full עם מפתחות שוויון.
- aggregate — group by ו־count/sum/avg/min/max.
- sort, limit, distinct, union_all.

הקומפיילר בודק שמות, קישורים בין צמתים, היעדר מעגלים, שמות וסדר עמודות, ופלט מול חוזה היעד. הוא מייצר CTEs ו־SQL מוגבל למפעילים המותרים; DataFusion מבצע אופטימיזציה ומפיק Substrait.

## Parquet staging לקבצים גדולים

ברירת המחדל נשארת `storage="memory"` ומחזירה pyarrow.Tables רגילות. עבור קטלוגים גדולים אפשר לבחור staging על הדיסק:

    from xlsxflow import read_xlsx_arrow, TargetContract, ExecutionPlan
    from xlsxflow import write_execution_plan_results

    with read_xlsx_arrow(
        "book.xlsx",
        storage="parquet",
        batch_size=32_768,
        staging_directory="/var/tmp/xlsx-staging",
    ) as catalog:
        target = TargetContract.from_dict(target_definition)
        plan = ExecutionPlan.from_dict(plan_definition)
        result = write_execution_plan_results(
            catalog,
            target,
            plan,
            MyArrowSink(),
        )

במצב זה:
- write_xlsx_inventory מזרים את רשומות התאים וה־XML מה־iterators ישירות ל־collector.
- ה־collector שומר לכל relation קובץ Parquet, בכתיבות מנות מוגבלות לפי batch_size.
- ArrowCatalog.tables מכיל ParquetRelation descriptors ולא pyarrow.Tables מלאות.
- DataFusion רושם את הקבצים דרך register_parquet וסורק אותם לפי הצורך; תוצאות עדיין נשלחות ל־sink ב־Arrow RecordBatches.
- קובצי staging נמחקים בעת יציאה מה־with או בקריאה ל־catalog.close().

שימור מדויק של קובץ המקור אינו מחייב לשמור אותו בזיכרון: אפשר לבחור source_storage="file" כדי לשמור snapshot זמני ולקרוא ממנו ישירות. במצב memory, raw_blob נשאר זמין פעם אחת. חלקי ZIP מפוענחים והטבלאות המורחבות אינם מוחזקים במקביל כעותקים מלאים. ה־Parquet staging אינו עורך או משכתב את המקור ואינו מפענח חלקים מוטמעים.

## חוזה מסד נתונים כללי

`DatabaseContract` מתאר מודל יעד ללא תלות בספק: `relational`, `document`, `graph`, `key_value`, `columnar` או `hybrid`. הוא מגדיר ישויות (רשומות/מסמכים/צמתים), שדות מטיפוסים לוגיים, מפתחות וקשרים בעלי source/target keys, cardinality וכיווניות. שדות מורכבים של מסמכים יכולים לעבור כשדה `json`; תוכן בינארי נשאר `binary`.

החוזה מורד באופן דטרמיניסטי ליחסי Arrow: ישות הופכת ליחס, וקשר הופך ליחס קשת עם עמודות `source_*` ו־`target_*`. כך אותו DAG יחסי יכול לבצע JOIN/סינון/צבירה על מודל graph או document, בעוד שמתאם היעד מקבל את `DatabaseContract` המקורי ויכול ליצור nodes/edges, collections, KV items או טבלאות.

`write_database_plan_results()` ו־`write_database_mapping_results()` הם נקודות הכניסה למודל הכללי. ה־sink שלהם מקבל `begin(source, database_contract)` ולא רק את הסכמה היחסית המונמכת.

## יעד אחסון לדוגמה

ArrowSink הוא הממשק היחיד שהמנוע דורש מהיעד: begin, write_batch, commit ו־rollback. הוא אחראי לחיבור, ליצירת הסכמות הפיזיות, לכתיבת batch ולטרנזקציות.

קיים מתאם SQLite עובד לדוגמה ב־examples/sqlite_arrow_sink.py. המתאם שומר גם את קובץ המקור בטבלת _xlsxflow_sources, יוצר טבלאות יעד מתוך TargetContract, בודק התאמה של סכמות קיימות ומבצע rollback אם כתיבה נכשלת.

## חוזים ו־Substrait

קובצי CUE נמצאים ב־src/xlsxflow/schemas/:
- catalog.cue — רשומות XLSX/OPC שמקורן בחבילה.
- target.cue — סכמת היעד היחסית.
- mapping.cue — מיפוי עמודות פשוט.
- plan.cue — חוזה תוכנית DAG.
- database.cue — חוזה מודל מסד נתונים כללי.
- capabilities.cue — יכולות מתאם יעד ודרישות שהוא מסוגל לאכוף.

לכל מיפוי או תוכנית DAG מופקת תוכנית Substrait דרך DataFusionEngine.substrait_json() ו־substrait_bytes(). Substrait הוא ייצוג לתוכניות יחסיות; הוא אינו פורמט כללי לייצוג כל גרף OPC או תוכן בינארי.

## כללי המרה ואובדן מידע

- המרת טיפוסים נעשית מפורשות באמצעות cast_to; היא חייבת להתאים לטיפוס שהוגדר בחוזה היעד.
- ברירת המחדל lossy_conversion_policy="reject" משתמשת ב־CAST מחמיר. המדיניות "null" מאפשרת TRY_CAST והפיכת ערכים שלא הומרו ל־NULL.
- עמודות יעד נדרשות כולן במיפוי. אי־התאמת סכמת Arrow או NULL בעמודה שאינה nullable עוצרים את ההעברה ומפעילים rollback.
- מפתחות ראשיים מוגדרים בחוזה היעד; אכיפתם בפועל נעשית על ידי sink היעד.
- החוזה מתאר את קטלוג XLSX/OPC, לא פענוח סמנטי של כל תכונת Excel.

## ביצועים וגבולות נוכחיים

xlsxopc.iter_xlsx_cells() ו־xlsxopc.iter_xlsx_structures() קוראים worksheet/XML בהדרגה ומנקים nodes שכבר עובדו. write_xlsx_inventory() מזרים את הרשומות האלה ישירות ל־CatalogSink, בלי לבנות tuple של כל התאים או המבנים. במצב storage="parquet", הרשומות נכתבות לקובצי Parquet במנות, ו־DataFusion קורא אותן מהדיסק.

שימור המקור byte-for-byte נעשה באחת משתי דרכים: ב־source_storage="memory" המקור נמצא פעם אחת ב־SourceRecord.raw_blob; ב־source_storage="file" המקור נשמר בקובץ snapshot זמני, וקוראי ZIP/XML עובדים ישירות ממנו בלי להחזיק עותק מלא של ה־XLSX בזיכרון. Shared Strings גדולים נקראים בזרימה ונשמרים באינדקס SQLite זמני; רק טבלאות קטנות נשארות בזיכרון. הזרמת רשומות הקטלוג וה־relations ל־Parquet אינה תלויה עוד במספר התאים כגודל אובייקט Python יחיד.

ראו docs/ARCHITECTURE.md, docs/SCHEMA_ENGINE.md, docs/DATABASE_CONTRACT.md, docs/XLSXOPC.md, ומתאם SQLite ב־examples/sqlite_arrow_sink.py.

### שימור מקור חסכוני בזיכרון

לצד ברירת המחדל התואמת לאחור (`source_storage="memory"`), ניתן לבחור `source_storage="file"`. במצב זה המקור מועתק לקובץ snapshot זמני תוך חישוב SHA-256 בחתיכות של 1 MiB; קוראי ZIP/XML פותחים את הקובץ ישירות ואינם טוענים עותק נוסף של כל ה־XLSX לזיכרון.

```python
with read_xlsx_arrow(
    "large.xlsx",
    storage="parquet",
    source_storage="file",
    batch_size=32768,
) as catalog:
    result = write_execution_plan_results(catalog, target, plan, sink)
```

במצב זה `catalog.source.raw_blob` הוא `None`, ו־`catalog.source.source_path`, `read_bytes()` ו־`iter_chunks()` מספקים גישה למקור. יש להשתמש ב־catalog כ־context manager כדי שקובץ ה־snapshot וקובצי Parquet יימחקו בסיום. מתאמי יעד יכולים להזרים את המקור ל־BLOB; מתאם SQLite לדוגמה משתמש ב־incremental BLOB I/O כשזמין.


### SQLite reference adapter for DatabaseContract

`examples/sqlite_arrow_sink.py` also includes `SQLiteDatabaseSink`, an adapter implementing the DatabaseArrowSink contract. It lowers entities and relationships to SQLite tables, persists the original source, creates unique indexes for declared entity candidate keys, and enforces relationship cardinality with unique indexes on the appropriate edge endpoints.

For a graph relationship:
- one_to_one: source and target endpoints are both unique.
- one_to_many: target endpoint is unique.
- many_to_one: source endpoint is unique.
- many_to_many: no endpoint uniqueness is imposed.

The adapter is a reference implementation of the generic sink contract; other database adapters can use the same logical DatabaseContract and choose native collections, nodes/edges or key/value operations instead of relational tables.


### טיפוסים מורכבים בחוזה היעד

החוזה תומך כעת גם בטיפוסים רקורסיביים שמונמכים ישירות ל־Arrow:
- decimal עם precision ו־scale מפורשים.
- list עם טיפוס איבר רקורסיבי.
- struct עם שדות וטיפוסים פנימיים.
- map עם טיפוס מפתח סקלרי וטיפוס ערך רקורסיבי.

לדוגמה, שדה מסמך מובנה יכול להיות מוגדר כ־`struct` שמכיל `list` של ערכים ו־`decimal`, במקום לאבד את המבנה ולהמיר את כולו למחרוזת JSON. טיפוס JSON עדיין זמין כאשר רוצים לשמור מסמך אטום. מתאם SQLite לדוגמה דוחה טיפוסים מורכבים שאינו יודע לשמור באופן טיפוסי; מתאמים אחרים יכולים לממש אותם לפי יכולות היעד.


### מדידת ביצועים בקובצי XLSX גדולים

המאגר כולל מחולל XLSX תקני ומדידת ingestion שאפשר להריץ מחוץ ל־CI:

```bash
python -m pip install -e ".[engine]"
python benchmarks/benchmark_large_xlsx.py --rows 1000000 --storage parquet --source-storage file
python benchmarks/benchmark_large_xlsx.py --rows 1000000 --shared-strings --storage parquet --source-storage file
```

הכלי יוצר גיליון סינתטי בכתיבה זורמת, מריץ את קורא ה־XLSX/OPC ומדווח זמן, גודל מקור, מספר תאים ו־peak RSS. מצב `--shared-strings` יוצר טבלת Shared Strings ייחודית לכל שורה כדי למדוד את מסלול האינדקס מבוסס הדיסק. אפשר להשוות מול `--storage memory --source-storage memory`. יש להריץ כל מצב בתהליך נפרד כדי להשוות peak RSS בצורה הוגנת. המדידה מתייחסת לשלב ingestion ו־Arrow/Parquet staging, ולא לביצועי יעד מסד נתונים.


### המרת ערכים מספריים ל־Decimal

מיפוי יכול להצהיר על cast ל־decimal, כולל דיוק ומספר ספרות עשרוניות:

```json
{
  "target_column": "amount",
  "source_column": "value_text",
  "cast_to": {"kind": "decimal", "precision": 18, "scale": 4}
}
```

המיפוי נוצר כ־`CAST(... AS DECIMAL(18, 4))` או כ־`TRY_CAST` כאשר מדיניות ההמרה היא `null`. התוצאה מאומתת מול סכמת Arrow של היעד.


List and map contracts also declare element/value nullability:
- `list`: `element_nullable` (defaults to true).
- `map`: `value_nullable` (defaults to true).

These settings are checked against Arrow's nested field metadata and actual values in each RecordBatch. The validator walks child offsets and parent-validity masks without materializing filtered nested arrays, so null containers do not make hidden child buffers appear as visible values.

### Worksheet XML size limits and large-sheet streaming

Worksheet parts are handled separately from small metadata XML. The default `max_xml_size` (16 MiB) applies to workbook, relationships, drawing, and property XML. Worksheet XML is streamed and has a separate optional `max_worksheet_xml_size`; by default this is `None`, meaning the already-enforced `max_total_uncompressed` package budget (512 MiB).

`read_xlsx_manifest()` streams each worksheet to capture only complete `oleObject` and `control` descriptor subtrees. It does not construct a full worksheet XML tree. `iter_xlsx_cells()` and `iter_xlsx_structures()` also use incremental XML parsing and release completed nodes. Large Shared Strings are indexed in a temporary SQLite file; only small tables and current descriptor subtrees remain in memory.

The synthetic large-workbook benchmark accepts `--max-worksheet-xml-size` for an explicit per-worksheet cap; by default it uses the total package budget.


## Typed Excel values

The physical XLSX/OPC inventory remains lossless and does not infer dates from numbers. The optional ExcelSemanticsContext reads workbook date-system and cell-style number formats, then interprets one XlsxCellRecord at a time while preserving its raw value and formula. See docs/EXCEL_VALUE_SEMANTICS.md.


## Additional DAG operations

The execution plan also supports list expansion (`explode` with optional outer semantics), ranking and aggregate window functions (`window`), conditional expressions (`if_else`) and whitelisted scalar `cast`/`try_cast` expressions. These are compiled from structured plan nodes, never from caller-supplied SQL. See [docs/SCHEMA_ENGINE.md](docs/SCHEMA_ENGINE.md).


## Large Shared Strings

Cell iteration uses an independent `max_shared_strings_size` resource cap. Shared-string tables up to 1 MiB are indexed in memory; larger tables are read incrementally into a temporary SQLite lookup index and cleaned up when iteration ends or closes. Configure the cap through `InventoryOptions.max_shared_strings_size`. Use `include_package_part_blobs=False` when optimizing peak memory so decompressed Package Part BLOBs are not retained in each inventory record.
