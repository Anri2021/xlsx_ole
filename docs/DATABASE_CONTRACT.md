# חוזה רשומות ניטרלי למסדי נתונים

xlsxopc הוא קורא המקור, ו־xlsxcontract הוא חוזה הרשומות הניטרלי. אף אחד מהם אינו מייבא דרייבר מסד נתונים או מגדיר סכמת יעד. פרויקט צורך מממש CatalogSink או ArrowSink לפי מסלול ההעברה הרצוי.

## CatalogSink — זרם רשומות

write_xlsx_inventory() מפיק את רשומת המקור ואז מעביר את חלקי החבילה, הגיליונות, הקשרים, התאים, המבנים, האובייקטים, הבקרות והאבחונים ל־sink בתוך טרנזקציה. תאים ומבני XML מוזרמים מתוך iter_xlsx_cells() ו־iter_xlsx_structures(); הם אינם נאספים מראש לטופס tuple מלא.

ה־sink מממש:
- begin(source) — פתיחת טרנזקציה ושמירת רשומת המקור.
- write(record) — כתיבת רשומת קטלוג מטיפוס מוגדר.
- commit() — אישור הייבוא.
- rollback() — ביטול הכתיבות במקרה של שגיאה.

## ArrowSink — כתיבת תוצאות יחסיות

ArrowSink מממש:
- begin(source, target_contract)
- write_batch(relation_name, record_batch)
- commit()
- rollback()

הוא מחבר Arrow RecordBatches ליעד, מגדיר את טבלאות היעד ומנהל טרנזקציות. מנוע ההמרה אינו תלוי בספק DB.

## Arrow in-memory או Parquet staging

read_xlsx_arrow() תומכת בשני מצבים:
- storage="memory" — מחזירה pyarrow.Tables; מתאים לקטלוגים קטנים ובינוניים.
- storage="parquet" — write_xlsx_inventory מזרים את הרשומות ל־Parquet collector בכתיבות מוגבלות. ArrowCatalog.tables מכיל ParquetRelation descriptors ו־DataFusion רושם אותם ישירות מהדיסק.

יש להשתמש ב־ArrowCatalog כ־context manager במצב Parquet כדי שקובצי staging יימחקו לאחר ההמרה:

    with read_xlsx_arrow("input.xlsx", storage="parquet") as catalog:
        result = write_execution_plan_results(catalog, target, plan, sink)

## בעלות על BLOB ודיוק המקור

- SourceRecord שומר את קובץ המקור byte-for-byte: ב־raw_blob במצב memory, או ב־source_path לקובץ snapshot זמני במצב file.
- PackagePartRecord.raw_blob הוא אופציונלי. ב־xlsxflow הוא מושמט כברירת מחדל ומוחזר לפי דרישה באמצעות catalog.read_part_bytes(part_name).
- EmbeddedObjectRecord, ControlRecord ורשומות Relationship מכילות מטא־נתונים והפניות לחלקי OPC; הן אינן משכפלות BLOB.
- יעדים חיצוניים נשמרים כמחרוזת ואינם נשלפים מהרשת.
- חלק שאינו ניתן לקריאה נשמר עם גודל/סטטוס/שגיאה, ולא מוחלף במחרוזת או בבייטים ריקים.
- Parquet staging מכיל מטא־נתונים ותוכן תאים/מבנים לפי החוזה; הוא אינו מחליף את מקור ה־XLSX או את תוכן חלקי ה־OPC.

## גבולות התוכן

החוזה מתאר את מבנה ZIP/OPC ו־SpreadsheetML התקניים בלבד. תוויות XML כגון `oleObject` והפניות ActiveX הן descriptors ברמת החבילה. אובייקט מוטמע מזוהה לפי קשרי OPC, Content Type, מיקום והפניה לחלק; הבתים נשמרים אטומים. אין פענוח של OLE/CFB, ActiveX, PDF, תמונות או פורמטים פרטיים בשכבת xlsxcontract/xlsxflow.

olecore נשאר חבילת תאימות מבודדת ואינו חלק ממסלול XLSX/OPC הרגיל. xlsxopc, xlsxcontract ו־xlsxflow אינם מייבאים או מפעילים אותו.


## DatabaseContract — מודל יעד לוגי כללי

בנוסף ל־TargetContract היחסי, xlsxflow מספק DatabaseContract לתיאור מודל יעד בלתי תלוי בספק:

- model_kind: relational, document, graph, key_value, columnar או hybrid.
- entities: אוספי רשומות, מסמכים, nodes או key/value items; לכל ישות שדות, טיפוסים לוגיים ומפתח.
- relationships: קשרים בין ישויות עם מפתחות מקור/יעד, cardinality, כיווניות ושדות מאפיין.
- שדות json מאפשרים לשמר מבנים מקוננים של מסמכים; שדות binary מועברים כ־bytes ואינם מפוענחים.

החוזה מונמך ל־Arrow relations באופן יציב: כל ישות הופכת ליחס, וכל relationship הופך ליחס edge עם עמודות source_* ו־target_*. מנוע DAG היחסי יכול לבצע פעולות על היחסים האלה, בעוד DatabaseArrowSink מקבל את החוזה הלוגי המלא ומחליט כיצד לממש אותו ביעד.

נקודות כניסה:
- write_database_plan_results(catalog, database_contract, execution_plan, sink)
- write_database_mapping_results(catalog, database_contract, mapping_plan, sink)

ה־sink מממש begin(source, database_contract), write_batch(relation, batch), commit() ו־rollback(). הוא יכול לתרגם את היחסים לטבלאות SQL, מסמכים/collections, nodes/edges או key/value entries.

המודל הוא בסיס כללי משותף ולא תחליף להרחבות ספק. תכונות כגון indexes מיוחדים, TTL, partitioning, consistency/transaction semantics או מנגנוני הרשאות חייבות להיות מתוארות בהרחבות מפורשות של adapter, ולא להיכנס למודל הליבה באופן מנחש.

## Snapshot מקור file-backed

`read_xlsx_arrow(source_storage="file")` שומר את קובץ המקור המקורי בקובץ snapshot זמני, תוך hashing בחתיכות. `SourceRecord.raw_blob` אינו נטען לזיכרון; `source_path` מצביע לקובץ, ו־`open()`, `read_bytes()` ו־`iter_chunks()` מספקים ממשק אחיד. ה־snapshot שייך ל־ArrowCatalog ונמחק בעת `close()`.

מתאמי יעד צריכים להעדיף `iter_chunks()` כאשר הם כותבים את ה־XLSX המקורי כ־BLOB. מתאם SQLite לדוגמה משתמש ב־`Connection.blobopen()` אם גרסת Python/SQLite תומכת בכך, וב־fallback קורא את המקור בשלמותו.


### SQLite reference adapter for DatabaseContract

`examples/sqlite_arrow_sink.py` also includes `SQLiteDatabaseSink`, an adapter implementing the DatabaseArrowSink contract. It lowers entities and relationships to SQLite tables, persists the original source, creates unique indexes for declared entity candidate keys, and enforces relationship cardinality with unique indexes on the appropriate edge endpoints.

For a graph relationship:
- one_to_one: source and target endpoints are both unique.
- one_to_many: target endpoint is unique.
- many_to_one: source endpoint is unique.
- many_to_many: no endpoint uniqueness is imposed.

The adapter is a reference implementation of the generic sink contract; other database adapters can use the same logical DatabaseContract and choose native collections, nodes/edges or key/value operations instead of relational tables.


The SQLite reference adapter also verifies that pre-existing tables have the exact declared primary-key order and that previously created unique indexes still belong to the expected table, cover the expected columns, and are full (non-partial) unique indexes. It rejects stale or conflicting schema objects rather than silently treating an old index as satisfying a changed contract.


## טיפוסים מורכבים

שדה entity או relationship יכול להגדיר טיפוס רקורסיבי:
- `{"kind":"decimal","precision":18,"scale":4}`
- `{"kind":"list","element_type":"utf8"}`
- `{"kind":"struct","fields":[{"name":"city","type":"utf8"}]}`
- `{"kind":"map","key_type":"utf8","value_type":"int64"}`

אפשר לשלב את המבנים זה בתוך זה. הם מונמכים ל־Arrow DataTypes ומאומתים לפני פתיחת טרנזקציה. שדות מפתח חייבים להישאר סקלריים. JSON נשאר אפשרות נפרדת למסמכים שרוצים לשמור כמחרוזת JSON.


### Referential integrity in the SQLite adapter

In addition to candidate-key uniqueness and relationship cardinality, `SQLiteDatabaseSink` installs transactional triggers for each declared relationship:

- An edge insert or endpoint update is rejected unless both referenced entity rows exist.
- Deleting an entity row that is still referenced by an edge is rejected.
- Changing a referenced candidate-key value is rejected while edges still use the old value.

The adapter uses restrictive semantics (no implicit cascade, nullification or orphan creation). These checks are enforced by SQLite even when callers execute SQL directly on the same connection, not only when they write through the Arrow sink. Other destination adapters should implement equivalent referential semantics using their native constraint mechanisms.


אפשר להגדיר nullability גם לאיברי מבנים מקוננים:
- `{"kind":"list","element_type":"int64","element_nullable":false}`
- `{"kind":"map","key_type":"utf8","value_type":"int64","value_nullable":false}`

ברירת המחדל היא true. סכמת CUE, מודל Python ואימות Arrow שומרים על אותה סמנטיקה. null בתוך container תקין שאינו null נדחה כאשר האיברים הוגדרו כ־non-nullable; תוכן child שמאוחסן מאחורי parent list/map שהוא null אינו נחשב לערך גלוי. האימות משתמש ב־offsets וב־parent-validity masks ואינו יוצר מערכי Arrow מסוננים.


## יכולות יעד (TargetCapabilities)

חוזה הנתונים מתאר את הדרישות הלוגיות; הוא אינו מניח שכל מתאם מסוגל לאכוף כל דרישה. מתאם יכול לפרסם `TargetCapabilities` עם:
- סוגי המודלים הנתמכים (relational/document/graph/key_value/columnar/hybrid).
- טיפוסים לוגיים נתמכים, כולל רכיבים רקורסיביים של list/struct/map ו־decimal.
- cardinalities נתמכות לקשרים.
- תמיכה באכיפת מפתחות, unique constraints, referential integrity, טרנזקציות ושימור מקור.

`check_database_contract_capabilities(contract, capabilities)` מחזירה את כל הפערים לפני כתיבה. `require_database_contract_capabilities()` זורקת `TargetCapabilityError` אם קיים פער. מתאם שאינו מפרסם יכולות ממשיך לעבוד לפי ההתנהגות הקיימת; מתאם שמפרסם אותן מקבל בדיקת preflight אוטומטית ב־`write_database_plan_results()` וב־`write_database_mapping_results()`.

מתאם SQLite לדוגמה מפרסם במפורש את הטיפוסים והאילוצים שהוא אוכף. הוא אינו מצהיר על תמיכה ב־decimal או בטיפוסים מקוננים, ולכן חוזה כזה נדחה לפני פתיחת טרנזקציה במקום להיכשל באמצע יצירת הסכמה.

## Schema Evolution

ל־`DatabaseContract` יש `model_version` אופציונלי, שנבדל מ־`contract_version`: הראשון מזהה גרסת מודל עסקי; השני מזהה את מבנה פורמט החוזה עצמו.

`compare_database_contracts(previous, current)` מחזירה דו"ח שינויים:
- הוספת שדה nullable והרחבת int/uint/float או decimal עשויות להיות backward-compatible.
- הוספת שדה required, הסרת שדה, צמצום nullability, שינוי מפתח או שינוי קשר/cardinality מסווגים כ-breaking.
- שינוי טיפוס מקונן מסווג בזהירות כ-breaking אלא אם הוא זהה לחלוטין.

הדו"ח הוא ניתוח תאימות, לא מיגרציה אוטומטית. מתאם היעד אחראי לתכנון והרצת DDL/מיגרציה; כך הליבה אינה מניחה שפעולות migration זהות בין SQL, graph ו־document stores.


### Declarative adapter capability schema

Adapter capability profiles can be validated with the packaged CUE schema `schemas/capabilities.cue`:

```python
from xlsxflow import validate_with_cue

validate_with_cue(adapter.capabilities(), "capabilities", "#TargetCapabilities")
```

When an adapter advertises `TargetCapabilities`, the database writer preflights the contract before opening the destination: it requires support for the model kind, declared logical types and constraints, relationship cardinalities and referential integrity where applicable. It also requires the adapter to guarantee transactional behavior because the writer's public contract is `begin/write_batch/commit/rollback`. A custom sink that does not advertise capabilities retains the previous protocol behavior; a sink that advertises capabilities cannot claim transactional support as false and still be used by these writers.
