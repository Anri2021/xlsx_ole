# xlsx_ole — XLSX/OPC, DuckDB ו־OLE/CFB

הפרויקט מחולק לשלוש חבילות בעלות גבולות ברורים:

- **xlsxopc** — קריאת ZIP/OPC וקטלוג מבנה XLSX: Content Types, Relationships, גיליונות, תאים, XML, אובייקטים, תרשימים, תמונות, ActiveX ו־Form Controls. תוכן יעד מוטמע נשמר כבתים מקוריים; אין ניסיון לפענח אותו.
- **xlsxduckdb** — מתאם המרה ל־DuckDB. הוא צורך את קטלוג OPC ושומר את הקובץ המקורי ואת חלקי החבילה כ־BLOBs. טבלת האובייקטים מפנה ל־target_part במקום לשכפל את ה־BLOB.
- **olecore** — ספריית בדיקה נפרדת ל־CFB/OLE כללי ולמבנים ציבוריים של Microsoft OLE. היא אינה כוללת מפענחים למסמכים כמו MSG, MSI, BIFF/XLS או VBA.

מסלול ההמרה XLSX→DuckDB אינו מייבא את olecore, אינו פותח Streams מתוך אובייקטים מוטמעים ואינו מחליף BLOB מקורי בתוכן שפוענח. אובייקט שאינו מוכר נשאר בקטלוג כ־unknown, והבתים שלו נשמרים בחלק המקורי של חבילת OPC.

## התקנה

```bash
python -m pip install -e ".[duckdb]"
python -m pip install -e ".[ole]"
python -m pip install -e ".[test]"
python -m pip install -e ".[cfbwriter]"  # אופציונלי, ניסיוני
```

## קריאת XLSX/OPC

```python
from xlsxopc import read_xlsx_sheets, read_xlsx_objects, read_xlsx_object_blobs

sheets = read_xlsx_sheets("book.xlsx")
objects = read_xlsx_objects("book.xlsx")
original_object_parts = read_xlsx_object_blobs("book.xlsx")
```

read_xlsx_objects() מחזירה Relationship Type מלא, Content Type, סיווג, sheet/cell/shape כאשר הם זמינים, יעד חיצוני או קישור לחלק פנימי. קשרים לא מוכרים נשמרים. read_xlsx_object_blobs() מחזירה את הבתים המקוריים של יעדים פנימיים בלבד; היא אינה קוראת Stream מתוך CFB ואינה ניגשת ליעדים חיצוניים.

ב־DuckDB, _internal.source_workbook.raw_blob הוא עותק מדויק של קובץ המקור, ו־_internal.xlsx_package_parts.raw_blob שומר את חלקי החבילה. הטבלה _internal.embedded_objects מכילה מטא־דאטה וקישור ל־target_part, ולכן הנתונים הבינאריים אינם משוכפלים בטבלת אובייקטים. טבלאות נוספות שומרות גיליונות, תאים פיזיים, מבני XML, קשרים, בקרות ויחסים יתומים.

## בדיקת CFB/OLE כללית

```python
from olecore import read_cfb_catalog, parse_ole

catalog = read_cfb_catalog("object.cfb")
for stream in catalog.streams:
    print(stream.path, stream.size, stream.sha256, stream.read_status)
    raw_stream_bytes = catalog.stream_data.get(stream.path)

parsed = parse_ole("object.cfb")
```

read_cfb_catalog() קוראת את מעטפת MS-CFB ומחזירה את רשומות ה־Directory, נתיבי Storage/Stream, גודל, CLSID, זמני יצירה/עדכון, SHA-256 והבתים הגולמיים של Streams שנקראו. היא אינה מנסה להבין את משמעותם של Streams פרטיים.

parse_ole() מוסיפה קריאה מוגבלת־גבולות של מבנים ציבוריים כגון CompObj, Ole, Ole10Native/Package ו־OlePresNNN. בנוסף זמינים parse_property_set_stream() עבור MS-OLEPS, parse_moniker() לזיהוי Moniker ללא פתרון קישורים, ו־parse_ole1_object() עבור מבנה OLE 1.0. קובץ או Stream שלא זוהו נשארים זמינים כ־BLOB מקורי.

כדי לנתח פורמט מסמך ייעודי, יש לחלץ את ה־BLOB דרך xlsxopc או מתוך CfbCatalog.stream_data ולהעביר אותו לכלי מתאים או למפענח עצמאי. ספריית olecore אינה מספקת מפענחי MSG/MSI/BIFF/VBA ואינה מנחשת מבנים פרטיים של ספקים.

## עקרונות ואחריות

- **שימור לפני פירוש:** ה־XLSX המקורי וחלקי ה־OPC נשמרים ללא שינוי.
- **ללא ניחושים:** Relationship URI ו־Content Type הם עובדות נפרדות מ־ProgID או משם קובץ.
- **ללא החלפת תוכן:** המרה ל־DuckDB לעולם אינה בוחרת Stream בשם CONTENTS ואינה מחליפה את היעד המקורי ב־Payload מפוענח.
- **לא מוכר אינו אובדן:** כל יעד פנימי לא מוכר נשמר כחלק OPC גולמי.
- **ללא ביצוע קוד:** אין הפעלת מסמכים מוטמעים, פקודות, מאקרואים או יישומי Office.
- **הפרדת שכבות:** xlsxopc ו־xlsxduckdb אינם תלויים ב־olecore.

## מגבלות וגבולות

XLSX הוא חבילת OPC, לא קובץ CFB יחיד. לא כל יחס הוא אובייקט מוטמע, ולא כל אובייקט משויך לתא יחיד. קטלוגים שומרים את המידע שנמצא במבנה ה־XML וה־Relationships, וערכים שלא ניתן לקבוע נשארים null. מגבלות גודל, מספר חלקים וכמות XML ניתנות להגדרה בממשקי הקריאה וההמרה; דילוג עקב מגבלה או שגיאת Relationship מסומנים בסטטוס ובדיאגנוסטיקה.

קריאת CFB נשענת על olefile; כתיבת CFB חדש באמצעות cfbpy היא תוספת נפרדת וניסיונית ואינה עורך כללי של CFB. בדיקת מבני OLE היא קריאתית בלבד ואינה מפרשת זרמים פרטיים של כל יצרן.

תיעוד: [ארכיטקטורה](docs/ARCHITECTURE.md), [XLSXOPC](docs/XLSXOPC.md) ו־[יישום XLSX to DuckDB](applications/xlsx_to_duckdb/README.md).
