# xlsx_ole — ספריות עזר ל־XLSX/OPC, חוזה ניטרלי למסד נתונים ו־OLE/CFB

הפרויקט מפריד בין שלוש שכבות ספרייה לבין יישומים ויעדי אחסון:

- **`xlsxopc`** — קוראת XLSX/OPC ומחזירה קטלוג של כל חלקי ה־ZIP, קשרי OPC, גיליונות, תאים פיזיים, מבני XML, אובייקטים מוטמעים ובקרות. היא שומרת תוכן לא מוכר כבתים מקוריים ואינה מפענחת פורמטים מוטמעים.
- **`olecore`** — ספרייה אופציונלית ונפרדת לקריאת CFB/OLE כללי ומבני OLE ציבוריים. אין בה מפענחי MSG, MSI, BIFF/XLS או VBA.
- **`xlsxcontract`** — חוזה העברת נתונים ניטרלי למסד נתונים. הוא מפיק רשומות מטיפוס מוגדר ומעביר אותן ל־sink שהפרויקט הצורך מממש. אין בו SQL, דרייבר DB או תלות ב־DuckDB.
- **`xlsxduckdb`** — מתאם DuckDB קיים לשימוש מוכן, כולל הקרנות SQL של גיליונות. זהו יעד אחסון לדוגמה, לא חלק מספריית הקריאה.

היישום `applications/xlsx_to_duckdb` הוא מוצר/סקריפט נוסף שמייצא קבצים וקישורים. הוא אינו מגדיר את החוזה הכללי.

## המרת XLSX לכל מסד נתונים

מסלול אוניברסלי משתמש ב־`xlsxcontract`. הפרויקט שלך מממש ארבע פעולות בלבד — פתיחת טרנזקציה, כתיבת רשומה, commit ו־rollback — ומחליט בעצמו כיצד למפות את הרשומות לטבלאות/אינדקסים/ORM שלו:

```python
from xlsxcontract import write_xlsx_inventory
from my_project.database_sink import MyDatabaseSink

with MyDatabaseSink(connection) as sink:
    report = write_xlsx_inventory("book.xlsx", sink)

if not report.complete:
    print(report.incomplete_reasons)
```

יש דוגמת adapter עובדת ל־SQLite ב־`examples/sqlite_contract_sink.py` ומפרט מלא של החוזה ב־[DATABASE_CONTRACT.md](docs/DATABASE_CONTRACT.md).

### כללי אחסון חשובים

- `SourceRecord.raw_blob` הוא קובץ XLSX המקורי, byte-for-byte.
- `PackagePartRecord.raw_blob` מכיל פעם אחת את הבתים המקוריים של כל חלק OPC.
- `EmbeddedObjectRecord.target_part` מפנה לחלק המקורי; אין עותק BLOB שני בתוך רשומת האובייקט.
- `ControlRecord.control_part`, `binary_part` ו־`properties_part` מפנים לחלקים המקוריים; אין BLOB כפול לטבלאות בקרות.
- יעדים חיצוניים נשמרים ככתובות ואינם נשלפים מהרשת.
- פורמט לא מוכר אינו שגיאה: הוא נשמר כ־`object_kind='unknown'` ומקבל אבחון מידע בלבד.
- חריגה ממגבלת קריאה מסומנת במפורש ב־`read_status`, `read_error` וב־`InventoryReport`; היא אינה הופכת לתוכן ריק.

## מה החוזה מבקש ממסד הנתונים

`CatalogSink` הוא Protocol פשוט:

```python
class MyDatabaseSink:
    def begin(self, source): ...
    def write(self, record): ...
    def commit(self): ...
    def rollback(self): ...
```

המפתח של כל רשומה הוא `source_id` יחד עם מפתח מקומי יציב. לדוגמה, חלקי ZIP מזוהים לפי `(source_id, part_name)`, והאובייקטים לפי `(source_id, object_id)`. קישורים בין רשומות נעשים באמצעות שמות החלקים המדויקים. החוזה אינו כופה שמות טבלאות, SQL, טיפוסי נתונים או ספק DB.

## קריאת XLSX/OPC באופן ישיר

```python
from xlsxopc import (
    read_xlsx_sheets, read_xlsx_objects, read_xlsx_object_blobs,
    read_xlsx_manifest, read_xlsx_package_parts,
    read_xlsx_relationships, read_xlsx_cells, read_xlsx_structures,
)

sheets = read_xlsx_sheets("book.xlsx")
objects = read_xlsx_objects("book.xlsx")
parts = read_xlsx_package_parts("book.xlsx")
relationships = read_xlsx_relationships("book.xlsx")
cells = read_xlsx_cells("book.xlsx")
structures = read_xlsx_structures("book.xlsx")
object_blobs = read_xlsx_object_blobs("book.xlsx")
```

`read_xlsx_manifest(..., include_blobs=False)` מאפשר לקבל מטא־דאטה ומיקומים של OLE/ActiveX/VML בלי להחזיק עותקים נוספים של הבינאריים בזיכרון. הבתים נשמרים כחלקי OPC בספריית החלקים.

## בדיקת CFB/OLE אופציונלית

```python
from olecore import read_cfb_catalog, parse_ole

catalog = read_cfb_catalog("object.cfb")
parsed = parse_ole("object.cfb")
```

או להפעיל קטלוג CFB לחלקים מוטמעים בזמן העברה לחוזה:

```python
from xlsxcontract import InventoryOptions, write_xlsx_inventory

report = write_xlsx_inventory(
    "book.xlsx", sink,
    options=InventoryOptions(inspect_cfb_parts=True),
)
```

בדיקת CFB היא opt-in ודורשת `pip install olecore-xlsx[ole]`. היא אינה מפעילה מפענחים ייעודיים או קוד מוטמע. שמירת BLOB של Stream בנפרד כבויה כברירת מחדל, משום שה־CFB המקורי נשמר כחלק OPC.

## התקנה

```bash
# קריאת XLSX/OPC וחוזה DB-neutral — ללא דרייבר מסד נתונים
python -m pip install -e .

# מתאם DuckDB
python -m pip install -e ".[duckdb]"

# קריאת CFB/OLE כללית
python -m pip install -e ".[ole]"

# כל התלויות לבדיקות
python -m pip install -e ".[test]"
```

## מתאם DuckDB

`xlsxduckdb.convert_xlsx_to_duckdb()` שומר את ה־XLSX המקורי ואת חלקי ה־OPC כ־BLOBs, יוצר קטלוג גיליונות/תאים/יחסים/אובייקטים והקרנות SQL. זו אפשרות נוחה כאשר היעד הוא DuckDB; לפרויקט אחר יש לממש את `CatalogSink` ולא להשתמש בקוד DB-ספציפי זה.

## גבולות הכיסוי

הספריות מספקות כיסוי קטלוגי ושימור של חלקי XLSX/OPC, לרבות חלקים לא מוכרים, ולא מבטיחות פענוח סמנטי מלא של כל תכונת Excel. למשל, VBA, נוסחאות מורכבות, Pivot caches, מודלים פנימיים של Excel ופורמטים בינאריים פרטיים נשמרים בחלקי המקור ואינם מפוענחים. XLSB או קובץ Office מוצפן אינם קובץ XLSX/OPC רגיל ואינם מפוענחים על ידי `xlsxopc`.

תיעוד: [ארכיטקטורה](docs/ARCHITECTURE.md), [XLSXOPC](docs/XLSXOPC.md), [חוזה מסדי נתונים](docs/DATABASE_CONTRACT.md), [יישום DuckDB](applications/xlsx_to_duckdb/README.md).
