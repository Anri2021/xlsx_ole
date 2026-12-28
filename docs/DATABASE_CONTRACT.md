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

- SourceRecord.raw_blob הוא קובץ XLSX המקורי byte-for-byte ונשמר פעם אחת ב־ArrowCatalog.source.
- PackagePartRecord.raw_blob הוא אופציונלי. ב־xlsxflow הוא מושמט כברירת מחדל ומוחזר לפי דרישה באמצעות catalog.read_part_bytes(part_name).
- EmbeddedObjectRecord, ControlRecord ורשומות Relationship מכילות מטא־נתונים והפניות לחלקי OPC; הן אינן משכפלות BLOB.
- יעדים חיצוניים נשמרים כמחרוזת ואינם נשלפים מהרשת.
- חלק שאינו ניתן לקריאה נשמר עם גודל/סטטוס/שגיאה, ולא מוחלף במחרוזת או בבייטים ריקים.
- Parquet staging מכיל מטא־נתונים ותוכן תאים/מבנים לפי החוזה; הוא אינו מחליף את מקור ה־XLSX או את תוכן חלקי ה־OPC.

## גבולות התוכן

החוזה מתאר את מבנה XLSX/OPC. אובייקט מוטמע מזוהה לפי הקשר OPC, Content Type, מיקום והפניה לחלק. הבתים עצמם נשמרים אטומים. אין פענוח של פורמטים מוטמעים במסלול xlsxflow.

olecore נשאר חבילת תאימות מבודדת ואינו חלק ממסלול XLSX/OPC הרגיל. הקורא ומנוע ההמרה החדשים אינם תלויים בו.
