# ארכיטקטורה

הפרויקט מחולק למקור XLSX/OPC, חוזי נתונים, מנוע המרה וממשקי יעד. מסלול ההמרה התקני אינו פותח תוכן מוטמע ואינו תלוי במסד נתונים מסוים.

## שכבות

### 1. xlsxopc — קורא מקור

קורא את מבנה XLSX התקני: ZIP members, Content Types, Relationships, workbook/sheets, תאים פיזיים ומבני XML. קשרים חיצוניים נשמרים כהפניות ואינם נשלפים. לכל חלק חבילה מחושבים גודל ו־SHA-256 תחת מגבלות משאבים מפורשות.

האובייקטים המוטמעים מזוהים רק באמצעות יחסי OPC, Content Type, שם החלק, מטא־נתוני מיקום ומאפייני צורה זמינים. הבתים המקוריים שלהם נשמרים כחלק OPC ולא נשלחים למפענח ייעודי. Hash של targets בינאריים מחושב במקטעים, בלי להחזיק payload שלם בזיכרון.

### 2. xlsxcontract — חוזה רשומות ניטרלי

מודל רשומות immutable ו־CatalogSink נשארים ממשק פשוט למערכות יעד המעוניינות בכתיבת רשומות: begin(source), write(record), commit(), rollback().

write_xlsx_inventory() מפעיל את ה־sink בתוך טרנזקציה ומזרים את Package Parts, גיליונות, קשרים, תאים, מבני XML, אובייקטים, בקרות ואבחונים בסדר תלות. התאים והמבנים נצרכים דרך iter_xlsx_cells() ו־iter_xlsx_structures(); אין יצירה של tuples מלאים עבור יחסים גדולים. במקרה של כשל parsing או כתיבה מתבצע rollback.

ברירת המחדל של InventoryOptions.include_package_part_blobs=True שומרת את הבתים המפוענחים בכל PackagePartRecord, כפי שנדרש במסלול הרשומות הקיים. אפשר להגדיר False: החלק נקרא ומחושב לו hash במקטעים מוגבלים אך הבינארי אינו נשמר ברשומה; קובץ המקור נשאר מקור השימור.

### 3. xlsxflow — שכבת Arrow והמרה הצהרתית

read_xlsx_arrow() יוצר טבלאות Arrow מהקטלוג. אין בה קוד למסד נתונים. שכבת ההמרה כוללת:

- TargetContract — מודל יחסים, עמודות, טיפוסים לוגיים, nullable ומפתחות.
- MappingPlan — מיפוי הצהרתי פשוט של עמודות, ערכים קבועים, casts וערכי ברירת מחדל.
- ExecutionPlan — DAG של פעולות יחסיות: scan, filter, project, join, aggregate, sort, limit, distinct ו־union_all.
- DataFusionEngine — רישום pyarrow.Table או ParquetRelation, קומפילציה/אופטימיזציה של SQL, הרצה והפקת Substrait.
- ArrowSink — חוזה יעד להעברת RecordBatches בתוך טרנזקציה.

storage="memory" מחזיר pyarrow.Tables כפי שהיה. storage="parquet" מפעיל Collector שכותב את רשומות המקור לקובצי Parquet ב־row groups מוגבלים. ArrowCatalog מחזיק descriptors לנתיבים במקום טבלאות מלאות; DataFusion רושם אותם באמצעות register_parquet וסורק אותם לפי הצורך. קובצי staging נמחקים ב־catalog.close() או ביציאה מ־context manager.

הקומפיילר מקבל AST מוגבל של ביטויים ואינו מקבל SQL חופשי מתוך חוזה המשתמש. כל פלט DAG חייב להתאים לשמות ולסדר העמודות בחוזה היעד; טיפוסים ו־nullability נבדקים לפני כל batch שנכתב.

## התפקיד של כל תקן/רכיב

| רכיב | תפקיד | מה הוא אינו |
|---|---|---|
| CUE | הגדרת סכמות, טיפוסים, אילוצים וחוזי מקור/יעד/תוכנית ופרופילי יכולות adapters. | מנוע הרצה. |
| Apache Arrow | מודל עמודתי בזיכרון ופורמט RecordBatch להעברה. | שפת מיפוי או DB. |
| Apache Parquet | staging עמודתי על הדיסק וקריאה לפי row groups. | פורמט המקור או יעד קבוע. |
| Substrait | ייצוג נייד של תוכנית המרה יחסית/אלגברה יחסית. | סריאליזציה כללית של כל גרף OPC או קובץ בינארי. |
| Apache DataFusion | אופטימיזציה וביצוע של שאילתות יחסיות על Arrow/Parquet. | קורא XLSX או מפענח פורמטים מוטמעים. |

## זרימת המידע

    XLSX bytes (one preserved source snapshot)
       |
       v
    xlsxopc: ZIP / OPC / incremental XML iterators
       |
       v
    xlsxcontract: transactional record stream
       |
       +------------------------------+
       |                              |
       v                              v
    memory CatalogSink          Parquet staging sink
       |                              |
       v                              v
    Arrow Tables                 Parquet relations
       |                              |
       +---------------+--------------+
                       |
                       v
               DataFusion planner
                       |
                       +----> Substrait JSON / protobuf
                       |
                       v
             Arrow RecordBatch streams
                       |
                       v
              consumer-provided ArrowSink
                       |
                       v
              target database / storage

## שמירת בינאריים וגבולות נאמנות

- ה־XLSX המקורי נשמר ב־SourceRecord ללא שינוי: ב־raw_blob במצב memory או בקובץ snapshot במצב file.
- במסלול xlsxcontract, אפשר לשמור כל חלק OPC פעם אחת ב־PackagePartRecord.raw_blob או להשאיר אותו כחלק מה־ZIP המקורי באמצעות include_package_part_blobs=False.
- במסלול xlsxflow, ברירת המחדל היא לא להעתיק את הבינאריים לעמודות Arrow/Parquet. ArrowCatalog.read_part_bytes(part_name) שולף חלק לפי דרישה מתוך קובץ המקור השמור.
- רשומות אובייקט ובקרה מחזיקות הפניות לחלק OPC; מנוע DataFusion אינו ממיר אוטומטית קבצים מוטמעים, תמונות או תוכן בינארי.
- שמירת המקור אינה מבטיחה שכתיבה מחדש של XLSX תהיה זהה byte-for-byte מבחינת מבנה ZIP, סדר חברים או פרטי דחיסה. המקור המדויק נשאר נגיש בנפרד.

## יעדי אחסון

הצרכן מממש ArrowSink ובוחר את סכמת היעד, ה־driver, כתיבת batch, מפתחות/אינדקסים וטרנזקציות. אין דרישה לספק DB מסוים. examples/sqlite_arrow_sink.py הוא adapter עובד המדגים יצירת טבלאות, בדיקת סכמות קיימות, שימור קובץ המקור וכתיבת Arrow batches בטרנזקציה. xlsxduckdb נשאר מתאם שימושי ל־DuckDB; applications/xlsx_to_duckdb נשאר יישום נפרד.

## תאימות וגבולות

xlsxopc ו־xlsxcontract מתארים מבני ZIP/OPC ו־SpreadsheetML תקניים בלבד. שמות XML כגון `oleObject` או הפניה ל־ActiveX הם מטא־נתונים ברמת החבילה; אין פתיחה או פענוח של payload מוטמע. חבילת `olecore` נשארת מבודדת לצורכי תאימות בלבד, אינה מיובאת על ידי xlsxopc/xlsxcontract/xlsxflow ואינה חלק ממסלול הקריאה או ההמרה התקני.

## גבולות ביצועים

Package Parts ויעדים של אובייקטים נקראים ומחושבים להם hashes במקטעים של 1 MiB. iter_xlsx_cells() ו־iter_xlsx_structures() מנקים XML nodes שכבר עובדו, ו־write_xlsx_inventory() מזרים את הרשומות ל־sink.

ב־storage="parquet", ה־collector שומר לכל relation באפר מוגבל לפי batch_size וכותב אותו ל־Parquet. DataFusion רושם את קובצי ה־Parquet כ־table providers וסורק אותם לפי הצורך; אין בנייה של pyarrow.Table בגודל כל relation.

המקור המדויק נשמר ב־SourceRecord: ב־source_storage="memory" הוא נמצא ב־raw_blob, וב־source_storage="file" הוא נשמר ב־snapshot זמני שמנוהל על ידי ArrowCatalog. במצב file אין עותק מלא של ה־XLSX בזיכרון, וקוראי ZIP/XML פותחים את קובץ ה־snapshot ישירות. טבלת Shared Strings קטנה נשמרת בזיכרון, אך מעל 1 MiB היא מאונדקסת בקובץ SQLite זמני ובזרימה; רק איבר rich-text הנוכחי ומנת כתיבה מוגבלת מוחזקים בזיכרון. הנתונים המורחבים (תאים, מבני XML, יחסים) יכולים לעבור דרך staging בלי לגדול כאובייקט Python יחיד.

כשל באימות חוזה, cast, parsing או כתיבת batch מפסיק את ההעברה ומפעיל rollback. ArrowSink אחראי להבטיח אטומיות ביעד; Parquet staging מנוקה עם סגירת ArrowCatalog.

 
## Large worksheet XML

The default 16 MiB XML cap applies to small package metadata (workbook, relationships, drawing and property parts). Worksheet XML has a separate `max_worksheet_xml_size` limit, defaulting to `max_total_uncompressed` when unset. The manifest does not build a worksheet ElementTree: it streams only complete object/control descriptor subtrees and detaches all other nodes as they close. Cell and structure catalog readers likewise use incremental parsing and bounded per-row/per-element buffers. Large Shared Strings use a temporary SQLite lookup index; only small tables, the current rich-text item and selected descriptor subtrees are retained in memory.


## Shared Strings and bounded-memory lookup

Worksheet cell iteration has a separate `max_shared_strings_size` cap (default: `max_total_uncompressed`). Small `sharedStrings.xml` parts are indexed in memory; once the uncompressed XML exceeds the 1 MiB internal threshold, the part is parsed incrementally and the resulting index is stored in a temporary SQLite database. Only the current rich-text `si` item and a bounded insertion batch are held while indexing. The temporary database is closed and removed when iteration completes, fails, or the generator is closed early.

`max_xml_size` remains dedicated to small workbook/relationship metadata. This avoids rejecting large shared-string parts merely because they exceed the metadata XML limit. `InventoryOptions.max_shared_strings_size` exposes the independent cap through the database-neutral inventory pipeline.

The disk-backed lookup bounds the *lookup index* memory; it does not override `include_package_part_blobs`. When package-part BLOB retention is enabled, the caller has explicitly requested those decompressed parts to be retained in the sink. For lower peak memory use `include_package_part_blobs=False` and preserve the original XLSX through the source snapshot.
