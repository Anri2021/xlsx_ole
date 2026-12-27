# חוזה רשומות ניטרלי למסדי נתונים

`xlsxopc` הוא קורא המקור, ו־`xlsxcontract` הוא חוזה הרשומות הניטרלי. אף אחד מהם אינו מייבא דרייבר מסד נתונים או מגדיר סכמת יעד. פרויקט צורך מממש את `CatalogSink` או את `ArrowSink` לפי מסלול ההעברה הרצוי.

## מסלול הרשומות: CatalogSink

```python
from xlsxcontract import write_xlsx_inventory

report = write_xlsx_inventory("input.xlsx", MyRecordSink())
```

ה־sink מממש:
- `begin(source)` — פתיחת טרנזקציה ושמירת רשומת המקור.
- `write(record)` — כתיבת רשומת קטלוג מטיפוס מוגדר.
- `commit()` — אישור הייבוא.
- `rollback()` — ביטול הכתיבות במקרה של שגיאה.

זהו המסלול הפשוט למערכות המעוניינות לקבל כל רשומת קטלוג אחת-אחת.

## מסלול עמודתי: ArrowSink ו־DataFusion

להמרות יחסיות מבוססות סכמות, המסלול המומלץ הוא `xlsxflow`. הוא קורא את אותו קטלוג דרך `xlsxcontract`, בונה Arrow tables, ומיישם תוכנית מיפוי דרך DataFusion. תיאור הארכיטקטורה והדוגמאות המלאות נמצאים ב־[SCHEMA_ENGINE.md](SCHEMA_ENGINE.md).

`ArrowSink` מממש:
- `begin(source, target_contract)`
- `write_batch(relation_name, record_batch)`
- `commit()`
- `rollback()`

אין צורך לממש מנוע המרה או שכבת מיפוי נפרדת לכל מסד נתונים. ה־sink נשאר adapter קטן שמחבר את ה־Arrow RecordBatches ליעד, מגדיר את טבלאות היעד ומנהל את הטרנזקציות.

## בעלות על BLOB ודיוק המקור

- `SourceRecord.raw_blob` הוא קובץ XLSX המקורי byte-for-byte.
- `PackagePartRecord.raw_blob` הוא התוכן של חלק OPC לאחר חילוץ חבר ה־ZIP.
- `EmbeddedObjectRecord`, `ControlRecord` ורשומות Relationship מכילות מטא־נתונים והפניות לחלקי OPC; הן אינן משכפלות BLOB.
- יעד חיצוני נשמר כמחרוזת ואינו נשלף מהרשת.
- חלק שאינו ניתן לקריאה נשמר עם גודל/סטטוס/שגיאה, ולא מוחלף במחרוזת או בבייטים ריקים.

שמירת המקור המדויק אינה מבטיחה שכתיבת חבילת ZIP חדשה תפיק רצף בתים זהה. ה־XLSX המקורי נשמר בנפרד.

## גבולות התוכן

החוזה מתאר את מבנה XLSX/OPC. אובייקט מוטמע מזוהה לפי הקשר OPC, Content Type, מיקום והפניה לחלק. הבתים עצמם נשמרים אטומים. אין פענוח של פורמטים מוטמעים במסלול `xlsxflow`.

`olecore` נשאר חבילת תאימות מבודדת ואינו חלק ממסלול XLSX/OPC הרגיל. הקורא ומנוע ההמרה החדשים אינם תלויים בו.
