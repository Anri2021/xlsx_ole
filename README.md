# xlsx_ole — XLSX/OPC, DuckDB ו־OLE/CFB

הפרויקט מחולק כעת לשלוש חבילות עצמאיות:

- `xlsxopc` — קוראת XLSX/ZIP ו־OPC, מזהה סוגי אובייקטים תקניים, מקטלגת גיליונות וקשרים ושומרת גישה לבתים המקוריים. אינה מפענחת את תוכן האובייקטים.
- `xlsxduckdb` — מתאם ייצוא של XLSX ל־DuckDB, ללא תלות במפענחי OLE/CFB.
- `olecore` — כלי בדיקה נפרד ל־CFB/OLE ולפורמטים ייעודיים, למי שזקוק לניתוח פנימי של BLOB שכבר חולץ.

מסלול ההמרה הרגיל XLSX→DuckDB משתמש רק ב־`xlsxopc` וב־`xlsxduckdb`. מפענחי OLE אינם מופעלים בו ואינם נדרשים להתקנת `.[duckdb]`.

## עקרונות

- **Lossless first** — הבתים המקוריים נשמרים ב־raw_blob; תוכן שחולץ נשמר בנפרד ב־payload_blob.
- **No guessing** — לא ממציאים שם, סיומת, טקסט או סוג על סמך שם זרם מקרי. ANSI מפוענח רק אם המשתמש סיפק קידוד מפורש.
- **Opaque is valid** — כל Stream/Storage מקוטלג לפי הנתיב המקורי. Stream לא מוכר נשאר BLOB גולמי עם גודל, CLSID, זמני יצירה/עדכון ו־SHA-256; כשל או דילוג בגלל מגבלת משאבים מסומנים במפורש.
- **Generic CFB first** — אפשר לקרוא CFB בלי להריץ אף מפענח OLE/Office, באמצעות `read_cfb_catalog()`.
- **Parsers are additive** — מפענח רשום מוסיף ExtractedContent/metadata/Object ואינו מחליף, צורך או משנה את הבתים המקוריים. גם תוצאת parser ללא payload נשמרת.
- **Separated responsibilities** — קריאת XLSX/OPC והייצוא ל־DuckDB אינם תלויים ב־olefile או oletools; כלי OLE/CFB נשארים חבילה נפרדת.
- **Small glue code** — API חד־קריאתי למשימות הנפוצות, ו־Registry דקלרטיבי להרחבות.
- **No execution** — הספרייה קוראת ומחלצת bytes; אינה מפעילה קבצים מוטמעים, פקודות, מאקרואים או יישומי Office.



## שימוש — קטלוג XLSX/OPC ללא פענוח OLE

~~~python
from xlsxopc import read_xlsx_sheets, read_xlsx_objects, read_xlsx_object_blobs

sheets = read_xlsx_sheets("book.xlsx")
objects = read_xlsx_objects("book.xlsx")
original_object_parts = read_xlsx_object_blobs("book.xlsx")
~~~

`read_xlsx_objects()` מחזירה Relationship Type מלא, Content Type, סוג אובייקט,
מיקום/Shape ID כאשר זוהו, יעד חיצוני או קישור ל־package part. סוג לא מוכר נשמר
כ־`unknown`. `read_xlsx_object_blobs()` מחזירה את הבתים המקוריים של היעדים
הפנימיים בלבד; היא אינה קוראת Streams מתוך CFB ואינה בוחרת Payload חלופי.

ב־DuckDB, `_internal.embedded_objects.target_part` מקשר אל
`_internal.xlsx_package_parts.raw_blob`. כך ה־BLOB אינו משוכפל בטבלה נוספת.
הטבלאות `_internal.xlsx_sheets` ו־`_internal.embedded_objects` מציגות את
קטלוג הגיליונות והאובייקטים התקניים.

תיעוד נוסף: [XLSXOPC](docs/XLSXOPC.md) ו־[יישום XLSX to DuckDB](applications/xlsx_to_duckdb/README.md).

## התקנה

~~~bash
# CFB/OLE, OLE1 ו־RTF
python -m pip install -e ".[ole]"

# קריאת XLSX והמרה ל־DuckDB
python -m pip install -e ".[duckdb]"

# כל התלויות לבדיקות
python -m pip install -e ".[test]"
~~~

כתיבת CFB חדש באמצעות cfbpy היא תוספת נפרדת וניסיונית, זמינה ב־Python 3.12 ומעלה:

~~~bash
python -m pip install -e ".[cfbwriter]"
~~~

## שימוש — קריאת CFB כללית או פענוח OLE

~~~python
from olecore import read_cfb_catalog, parse_ole

# שכבת container בלבד: אין ניסיון לפענח פורמטים של Microsoft או ספקים.
catalog = read_cfb_catalog("object.cfb")
for stream in catalog.streams:
    print(stream.path, stream.size, stream.sha256, stream.read_status)
    raw_bytes = catalog.stream_data.get(stream.path)

# אותו קובץ, בתוספת מפענחי MS-OLEDS ו-extensions שנרשמו במפורש.
parsed = parse_ole("object.cfb")
~~~

`read_cfb_catalog()` מחזירה את הבתים המקוריים, כותרת CFB, את כל רשומות ה־Storage/Stream ואת bytes של Streams שנקראו בהצלחה. היא אינה מפרשת CompObj/Ole/Ole10Native/Property Sets ואינה מפעילה decoder. בנוסף, `directory_entries` מציגה את רשומות ה־Directory הפיזיות: Directory ID, סוג/צבע, קישורי left/right/child, CLSID, State Bits, ערכי FILETIME גולמיים, start sector וגודל. רשומה שאינה נגישה מעץ ה־Storage נשמרת עם `path=None` ואינה נעלמת. `is_referenced=False` ניתן רק כאשר עץ ה־Storage זמין והרשומה אינה מגיעה אליו; אם העץ עצמו אינו זמין, הערך הוא `None` והמונה אינו מסווג את כל הרשומות כ־orphan. ברירת המחדל סורקת עד 100,000 רשומות (`max_directory_entries`); ניתן להעביר `None` לסריקה ללא תקרה. `directory_entry_catalog_complete` ו־`directory_entry_catalog_truncated` מציינים במפורש אם האינדקס מלא. `inspect_cfb_header()` מאמת גם את CLSID האפסי, את שלמות סקטור הכותרת (512 בייט ב־v3 ו־4096 בייט ב־v4), את padding האפס ב־v4, ואת עקביות הפניות ה־DIFAT שבכותרת מול מספר סקטורי FAT/DIFAT. אורך הקובץ חייב להיות סקטור הכותרת המלא ועוד מספר שלם של סקטורי נתונים; זנב חלקי נדחה במפורש עם `CfbError`, וגודל הקובץ המדויק זמין ב־`container_info.file_size_bytes`. שדות SHOULD כגון Minor Version שונה מ־`0x003E` נשמרים ב־`container_info.header_warnings` וגם ב־`metadata.header_warnings` ואינם גורמים לדחיית הקובץ. בנוסף, שרשראות FAT/MiniFAT של כל Stream ושל Root MiniStream נבדקות עם זיהוי לולאות, מצביעים מיוחדים, מזהי sectors מחוץ לטבלה ואורך שרשרת חריג. `sector_chain_file_offsets` ממפה כל sector ל־byte offset בקובץ המקורי; ב־MiniFAT המיפוי נעשה דרך שרשרת ה־Root MiniStream. נתוני השרשרת מבוססים על טבלאות ש־`olefile` כבר פענחה. שכבת ownership משווה בין כל שרשראות ה־FAT של Streams, ה־Root MiniStream, זרם ה־Directory וטבלת ה־MiniFAT, ובנפרד בין שרשראות MiniFAT של Streams קטנים. היא מזהה sectors משותפים, חפיפה עם שרשראות מערכת ושימוש לא תקין במגזרי FAT/DIFAT שמורים. תוצאות מרוכזות ב־`sector_chain_overlap_anomalies`, `sector_chain_reserved_sector_anomalies` ו־`sector_chain_ownership_audit_complete`; שגיאות פר־רשומה נשמרות ב־`sector_chain_overlap_errors` וב־DuckDB `sector_chain_overlap_errors_json`. ה־ownership audit מאתר גם FAT sectors ו־MiniFAT mini-sectors שהוקצו בטבלאות אך אינם משויכים לשרשרת Directory או system מוכרת (`sector_chain_orphan_allocated_fat_sectors` ו־`sector_chain_orphan_allocated_mini_sectors`). קיבולת הסריקה מוגבלת למגזרים שבקובץ ול־Root MiniStream בפועל. כל הממצאים נשמרים גם בטבלת DuckDB `_internal.ole_allocation_anomalies` ובמונה `ConversionReport.allocation_anomaly_count`. מוני FAT/DIFAT שבכותרת נבדקים גם מול מגזרי FATSECT/DIFSECT שזוהו בפועל (`sector_chain_allocation_table_anomalies`). שרשרת ארוכה מהנדרש נשמרת כאזהרת over-allocation (`sector_chain_overallocated_count`) ולא כשגיאה, משום שהמפרט דורש אורך גדול או שווה לגודל הזרם. נוסף לכך, קישורי left/right/child נבדקים מול מספר הרשומות, מזהי self-reference, הצבעה לרשומה ריקה, הפניות כפולות ומחזורים. לכל Storage נבדקים גם כללי red-black: root שחור, איסור red-red ושוויון black-height. התוצאות מפורטות ב־`directory_link_anomalies`, `directory_tree_anomalies` וב־`CfbDirectoryEntry.link_errors`; קטלוג שנחתך מסומן כבדיקה לא מלאה. בנוסף, `directory_record_validation_*` בודקים את סמנטיקת הרשומה לפי MS-CFB: סוגי Object חוקיים, Root Entry יחיד עם ID ושם נכונים, שמות UTF-16 ותווים אסורים, אפס בשדות Storage שאינם בשימוש, ו־CLSID/FILETIME אפסיים ב־Streams. שגיאות נשמרות ב־`CfbDirectoryEntry.validation_errors` וב־DuckDB `validation_errors_json`. שדות Stream State Bits ו־DWORD עליון לא מאופס ב־CFB v3 מדווחים כאזהרות תאימות ולא ככשל קריאה. אפשר להגדיר `max_stream_bytes` ו־`max_total_stream_bytes`; גם כאשר Stream לא נקרא בגלל מגבלה, נתיבו וגודלו נשמרים עם `read_status` ו־`parse_error`.

`parse_ole()` משתמשת באותה שכבת CFB ומוסיפה פענוח מבנים סטנדרטיים, זיהוי קבצים מקוננים ו־Registry אופציונלי. כל Stream שלא הוכר מוצג ב־`streams` וב־`metadata["unclassified_stream_paths"]`. תוצאות Extensions נמצאות גם ב־`decoded_formats` וגם ב־`objects`, גם כשאין להן Payload.

parse_ole() מקבלת bytes, נתיב לקובץ או אובייקט בינארי עם read(). עבור CFB היא מחזירה את כל ה־Storages וה־Streams; עבור קובץ רגיל היא מזהה רק חתימות מפורשות ומשאירה את ה־BLOB המקורי.

read_xlsx_attachments() מחזירה זוגות של (XlsxOleObject, OleParseResult | None). כך מתקבלים האובייקט, האייקון, ה־BLOB המקורי, התוכן שחולץ, תוצאת הפענוח והקישור לתא — בלי לכתוב קוד XML או ZIP.

## כיסוי OLE

### מעטפת CFB / OLE2

קריאת המעטפת נעשית דרך olefile, ולא באמצעות מימוש FAT/MiniFAT/DIFAT עצמאי בספרייה. מתקבלים נתיבי Storage ו־Stream, תוכן Streams, CLSID, חותמות זמן, מאפייני Property Sets ופרטי כותרת CFB. תמיכת CFB בפועל נשענת על גרסת olefile המותקנת; הקוד מאמת את כותרת v3/v4 ואינו מנסה לתקן קובץ פגום.

### מבני MS-OLEDS סטנדרטיים

הליבה כוללת פענוח מוגבל־גבולות של:

- \x01CompObj — שם UserType ב־ANSI/Unicode ומידע Clipboard.
- \x01Ole — Embedded/Linked OLEStream, Moniker streams, CLSID, DisplayName וזמני FILETIME.
- \x01Ole10Native ו־Package — שם/נתיבים כאשר ניתן לפענחם, metadata ו־payload מקורי.
- \x02OlePresNNN — פורמט Clipboard, TargetDevice, Aspect, מידות, נתוני Presentation ו־TOC.
- OLE1.0 — parse_ole1_object() למבנה OLE1 עצמאי; חילוץ OLE1 מתוך RTF מבוצע באמצעות oletools.rtfobj.

Property Sets סטנדרטיים נקראים דרך olefile. זרמים שאינם מזוהים נשמרים כ־StreamRecord עם הנתיב והבתים שלהם.

### שכבות OLE ו־extensions

- **MS-OLEPS:** `parse_property_set_stream()` מפענחת PropertySetStream ו־sections, CodePage, Dictionary, יישור של scalar/vector values, ומגוון VARTYPEs נפוצים (כולל LPSTR/LPWSTR, BSTR, FILETIME, CY, DECIMAL, CLSID, CF ו־VersionedStream). טיפוסים שאינם נתמכים נשארים כ־raw bounded values. מגבלת ברירת המחדל היא 2 MiB, וניתן לעקוף אותה במפורש עם `max_size=None`. ב־`parse_ole()` התוצאה זמינה ב־`metadata["property_sets_detailed"]`.
- **Monikers:** `parse_moniker()` מזהה File/URL/Item/Anti/Composite Monikers ומחזירה רמז טקסטואלי מוגבל כאשר ניתן לפענח אותו בבטחה. הספרייה לא פותחת URL, לא פותרת נתיב ולא מפעילה COM.
- **OLE Presentation:** תוצאות Presentation כוללות DVASPECT, TargetDevice מפוענח (שמות Driver/Device/Port וה־DEVMODE הגולמי), ומידות DIB. יחידות Width/Height מדווחות לפי פורמט ה־Clipboard: DIB ו־EMF משתמשים ב־MM_HIMETRIC; MetaFilePICT משתמש ב־MM_ANISOTROPIC. הערכים הגולמיים נשמרים ללא המרה גורפת לפיקסלים או לסנטימטרים.
- **XLS/BIFF:** `parse_biff_drawing_stream()` סורקת רשומות OBJ ו־MSODRAWING/MSODRAWINGGROUP, מזהה OBJ/Cmo, Shape IDs, Escher ClientAnchor וגבולות Shape. `parse_biff_xls()` מוסיפה רשומת `biff_drawing_inventory`, ושומרת את Workbook/Book stream ואת קטלוג ה־CFB. היא אינה מבטיחה התאמה חד־ערכית בין כל OBJ ל־Storage פרטי של יצרן.
- **XLSX Controls:** `read_xlsx_manifest()` ו־`read_xlsx_controls()` מחזירות ActiveX וגם Form Controls שמוגדרים דרך VML `ClientData`, כולל Shape IDs, מיקום, תכונות כגון Checked/FmlaLink, XML, persistence בינארי ו־ctrlProp. הייצוא ל־DuckDB שומר את המידע ב־`_internal.controls` (כולל `fields_json`) ואת יחסי OLE היתומים ב־`_internal.orphan_relationships`.
- **קינון:** `parse_ole()` סורקת OLE/CFB מוטמע בתוך payload באופן רקורסיבי עד `max_nesting_depth=1` כברירת מחדל, עם מגבלת גודל `max_nested_bytes=32 MiB`, זיהוי כפילויות/מחזוריות ו־parent/object IDs. ניתן להגדיל או לכבות את העומק לפי הצורך. פענוח מקונן אינו מריץ קובץ מוטמע.

**מגבלות קריאת XLSX:** `read_xlsx_manifest()` מגדירה ברירות מחדל של עד 100,000 ZIP entries, עד 512 MiB גודל לא־דחוס מצטבר, 16 MiB לכל XML part ו־64 MiB לכל embedding/icon/control binary. ניתן להעביר `max_entries`, `max_total_uncompressed`, `max_xml_size` ו־`max_blob_size`; חלקים בינאריים שגדולים מהמותר נשארים ברשומה עם `read_error` ולא נטענים לזיכרון.

הרחבות אלו מכוונות לכיסוי מבנים ציבוריים נפוצים, לא להבטחת פענוח סמנטי של כל OLE/Excel. קובצי CFB יכולים להכיל Streams פרטיים של יצרנים, ActiveX persistence בפורמטים שונים, ונתוני BIFF/Escher לא תקניים. כל תוכן שאינו מזוהה נשמר כ־bytes; יש להתייחס ל־"לא נמצא" כתוצאה של המפענחים הזמינים ולא כהוכחה שאין תוכן נוסף.

### קובצי Office ופורמטים של יצרנים

קובצי Word/Excel/PowerPoint/Visio ישנים, Outlook MSG, MSI ומסמכי Structured Storage הם משפחות תוכן שיושבות מעל מעטפת CFB. הספרייה מזהה כמה משפחות לפי שמות Streams מפורשים ומחזירה את כל התוכן הגולמי. **זיהוי המשפחה אינו טענה שכל פורמט המסמך מפוענח סמנטית.** למשל, VBA, מאפייני MSG, טבלאות Word/Excel ומבני MSI דורשים שכבות פורמט ייעודיות.

אין דרך אמינה לפענח באופן סמנטי כל Stream פרטי של כל יצרן: CFB הוא container שמאפשר Streams שרירותיים. את המבנים הלא־מוכרים שומרים ללא שינוי, ואת הפענוח שלהם מוסיפים דרך Decoder או Schema מפורשים.

## מפענחי מסמכים מוכנים: MSG, MSI, BIFF ו־VBA

ה־API האחיד מחזיר `DocumentParseResult`: את ה־BLOB המקורי, הפורמט שזוהה, הספרייה/כלי שבו נעשה שימוש, סטטוס, מטא־דאטה ורשומות שחולצו.

~~~python
from olecore import parse_document

result = parse_document("mail.msg")     # זיהוי מבני אוטומטי
result = parse_document("legacy.xls")   # גיליונות וערכי תאים
result = parse_document("macro.xlsm")   # מקור VBA וממצאי ניתוח סטטי
result = parse_document("setup.msi")    # טבלאות ו־Streams של MSI
~~~

אפשר גם לכפות מפענח כאשר הקובץ מגיע כ־bytes או כשהסיומת אינה זמינה:

~~~python
result = parse_document(raw_bytes, format_id="msg")
~~~

### תלויות

~~~bash
# MSG, BIFF, VBA וכל מפענחי Office המובנים
python -m pip install -e ".[office]"

# התקנת backend ל־MSI ב־Ubuntu/Debian
sudo apt-get install msitools
~~~

המתאמים נשענים על ספריות קיימות: `extract-msg` ל־MSG, `xlrd` ל־BIFF/XLS ו־`oletools` ל־VBA. MSI משתמש בפקודת `msiinfo` מתוך `msitools`; אם פקודת `pymsi` קיימת במערכת, מתווסף גם ניתוח סטטי של Custom Actions. `pymsi` אינו תלות חובה של חבילת Python.

- MSG: נשלפים פרטי הודעה, גוף טקסט/HTML/RTF, וקבצים מצורפים כ־BLOB. הודעות מצורפות מזוהות כרשומות מקוננות.
- BIFF/XLS: נשלפים שמות גיליונות, ממדים, ערכים וסוגי תאים; ערכי תאריך מומרים ל־datetime. ברירת המחדל מגבילה את החילוץ ל־100,000 שורות ו־2,000,000 תאים לגיליון, ומסמנת במפורש תוצאה שנחתכה. אפשר לבטל את הגבולות באמצעות `max_rows_per_sheet=None` ו־`max_cells_per_sheet=None`.
- VBA: נשלפים מודולים מפוענחים וממצאי ניתוח סטטי. המאקרו אינו מורץ.
- MSI: נשלפים שמות הטבלאות וה־Streams, Summary Information ויצוא טבלאות. אפשר לבקש גם את ה־BLOBs של Streams באמצעות `include_stream_data=True`. פקודות התקנה/Custom Actions אינן מורצות.

הגבולות נשמרים: `xlrd` אינו מפענח VBA, תרשימים ואובייקטים מוטמעים בתוך XLS; אלה נשארים בשכבת OLE או מפוענחים באמצעות `parse_vba()`. `oletools` אינו מזהה פרויקטי VBA בכל מבנה PowerPoint ישן, ולכן תוצאת "לא נמצא" אינה הבטחה שאין קוד מאקרו בפורמט שאינו נתמך. ב־MSI, `msiinfo` מספק את הטבלאות וה־Streams; ניתוח ה־Custom Actions דרך `pymsi` הוא תוספת סטטית בלבד.

## קריאת CFB כללית ופענוח סמנטי כשכבות נפרדות

החוזה הציבורי מחולק לשתי שכבות:

1. **CFB catalog** — `read_cfb_catalog()` / `catalog_cfb()` קוראות את מבנה המעטפת בלבד ומחזירות כל Storage/Stream, כולל נתיב, גודל, CLSID, זמני יצירה/עדכון, SHA-256, bytes גולמיים וסטטוס קריאה.
2. **OLE/format parsers** — `parse_ole()` מפעילה מפענחי תקנים מובנים ומפענחים שנרשמו ב־`OleFormatRegistry`. התוצאות הן תוספת למודל הגולמי. Parser רשאי להחזיר מטא־דאטה בלבד בלי Payload; התוצאה עדיין נשמרת.

דוגמה למגבלות קריאה ב־CFB:

~~~python
catalog = read_cfb_catalog(
    "large-object.cfb",
    include_stream_blobs=True,
    max_stream_bytes=64 * 1024 * 1024,
    max_total_stream_bytes=512 * 1024 * 1024,
)

print(catalog.metadata["stream_catalog_complete"])
print(catalog.metadata["stream_content_complete"])
for item in catalog.streams:
    if item.read_status != "read":
        print(item.path, item.size, item.read_status, item.parse_error)
~~~

`stream_catalog_complete` אומר שכל רשומות ה־Directory נקטלגו. `stream_content_complete` אומר שכל תוכן ה־Streams נקרא. אין להסיק שהקובץ ריק או שאין בו נתונים פרטיים כאשר Stream סומן כלא־נקרא.

כאשר `parse_ole()` משתמשת ב־Registry, תוצאות ה־Parsers נשמרות ב־`OleParseResult.decoded_formats`. אובייקט סמנטי מופיע גם ב־`objects`, עם `object_id`, נתיבי המקור, שם/טקסט/שדות ו־Payload אופציונלי. ה־BLOB הגולמי נשאר בנפרד ב־`streams`.

## הרחבת פורמט בלי לשנות את הליבה

ה־Registry תומך ב־Schema יחיד לנתיב Stream מדויק וב־Decoder שמרכיב אובייקט מכמה Streams. אפשר להשתמש ישירות ב־Construct או בכל Schema עם parse(bytes):

~~~python
from construct import Struct, Int32ul, Bytes
from olecore import OleFormatRegistry, StreamFormatSpec, parse_ole

schema = Struct(
    "magic" / Bytes(4),
    "payload_size" / Int32ul,
    "payload" / Bytes(lambda ctx: ctx.payload_size),
)

registry = OleFormatRegistry().register(
    StreamFormatSpec(
        format_id="vendor-object",
        stream_path=("VendorStorage", "Contents"),
        schema=schema,
        payload_field="payload",
        required_values={"magic": b"VND1"},
    )
)

result = parse_ole("vendor.cfb", registry=registry)
~~~

לפורמט שמורכב ממספר Streams מממשים PayloadDecoder.decode(streams, parsed) ומרשמים אותו באמצעות register_decoder(). זהו מנגנון ההרחבה של הפורמטים הפרטיים; אין צורך לשנות את מנוע CFB, את שכבת XLSX או את מתאם DuckDB.

## ייצוא ל־DuckDB

~~~python
from olecore import convert_xlsx_to_duckdb

report = convert_xlsx_to_duckdb(
    "input.xlsx",
    "output.duckdb",
    header_row=1,
    ansi_encoding="cp1252",  # רק אם זהו הקידוד המתאים למקור
)
print(report)
~~~

- ערכי Excel נשמרים בטיפוסים מתאימים ככל שניתן להסיק אותם באופן עקבי.
- תא שיש בו OLE מקבל STRUCT(value, ole STRUCT(...)[]) — גם אם קיימים כמה אובייקטים באותו תא.
- בקרי ActiveX/Form ויחסי OLE יתומים נשמרים ב־`_internal.controls` וב־`_internal.orphan_relationships`; שדות בקרי VML נשמרים גם ב־`fields_json`. אובייקטי CFB שנמצאים בתוך כל attachment (רמה ראשונה וגם descendants) נשמרים ב־`_internal.nested_objects` עם parent IDs ורמת קינון.
- _internal.attachments מכילה את כל האובייקטים, כולל אובייקטים חיצוניים/לא משויכים לתא, יחד עם icon, raw BLOB, payload, סטטוס ושגיאות.
- _internal.ole_streams ו־_internal.ole_storages שומרות את קטלוג ה־CFB הגולמי לכל attachment: נתיבים, גדלים, CLSID, זמנים, SHA-256, read_status ושגיאות; Stream bytes נשמרים ב־BLOB אם `include_stream_blobs=True`.
- _internal.ole_directory_entries שומרת את ה־Directory ID, קישורי העץ, State Bits, CLSID, FILETIME, start sector וגודל; גם רשומות orphan נשמרות. מגבלת ברירת המחדל היא 100,000 רשומות (`max_directory_entries`) והקטיעה מסומנת. הטבלה כוללת גם `sector_chain_json`, היסטי bytes, סוג שרשרת וסטטוס; `ConversionReport.sector_chain_anomaly_count` מסכם חריגות.
- _internal.ole_decoded_formats שומרת תוצאות Parser רשומות, כולל תוצאות metadata-only, decoder_id, source_streams, fields ו־Payload אופציונלי.
- שם או טקסט לא ידועים נשארים NULL; ProgID נשמר בשדה נפרד ולא מוצג בתור שם קובץ.
- `_internal.source_workbook` שומרת את קובץ ה־XLSX המקורי בשלמותו כ־BLOB, יחד עם שם קובץ, גודל ו־SHA-256. זו העותקה הקנונית לשחזור ללא אובדן; טבלאות הגיליונות הן projections לניתוח ואינן תחליף למקור.
- ניתן לשחזר את הקובץ המקורי מהמסד באמצעות קריאת `raw_blob` מתוך `_internal.source_workbook`. בדיקת האינטגרציה משווה את ה־BLOB שחזר לבתים המקוריים, ולא רק את הגודל או מספר השורות.

## קטלוג XLSX מלא ושימור מטא־נתוני תאים

ה־DuckDB adapter שומר את קובץ המקור ב־`_internal.source_workbook` ומוסיף שתי שכבות ניתוח:

- `_internal.xlsx_package_parts` — כל חלקי ZIP/OPC, כולל חלקים לא מוכרים, Content Type, גדלים דחוסים/לא־דחוסים, CRC32, SHA-256 ו־BLOB של כל Part שנקרא.
- `_internal.xlsx_cells` — כל תאי worksheet שמסודרים פיזית ב־XML, כולל כתובת, טיפוס, Style ID, נוסחה, מאפייני נוסחה, ערך XML גולמי, טקסט מפוענח ו־Shared String Index.
- `_internal.xlsx_structures` — מאפייני מבנה XML של workbook וגיליונות, כולל מיזוגים, hyperlinks ויעדיהם, row/column settings, views/freeze panes, הגנות, validations, conditional formatting, print/page settings, tables, drawings, VML, comments, styles ו־defined names. תאי ערך/נוסחה עצמם נשמרים בנפרד ב־`xlsx_cells`.
- `_internal.xlsx_relationships` — כל קשרי OPC מכל קובצי `.rels`, עם Part מקור, Relationship ID וסוג, target מקורי ופתור, TargetMode, קישור חיצוני וסטטוס אימות.

`_internal.conversion_diagnostics` ו־`ConversionReport` מסכמים חלקים/Streams שלא נטענו, שגיאות קריאה, ספירת נוסחאות והאם הקטלוג הממומש שלם. קובץ מקור שמור במדויק אינו שקול לקטלוג מפוענח מלא; לכן מגבלת גודל או חלק שלא נקרא מסומנים בנפרד. תוכן לא מוכר נשמר כ־BLOB ואינו נחשב לכישלון פענוח.

לבחירת payload של אובייקט מוטמע, `select_xlsx_attachment_payload()` מעדיפה payload שפוענח על ידי OLE parser, אחריו Stream יחיד בשם `CONTENTS`, ולבסוף את ה־BLOB המקורי אם הפורמט אינו מוכר או שיש כמה מועמדים. `extract_emf_caption_name()` מספקת רמז שם אופציונלי מתוך אייקון EMF; הבתים המקוריים נשמרים תמיד.

## יישום מלא: XLSX → קישורים + CSV + DuckDB

הספריות תחת `src/olecore` נשארות אוניברסליות. היישום שמריץ את תהליך העבודה נמצא בנפרד תחת `applications/xlsx_to_duckdb`:

```bash
python -m pip install -e ".[duckdb]"
xlsx-to-duckdb input.xlsx output_directory
```

היישום נארז גם כפקודת CLI ניתנת להתקנה, אך נשאר בתיקיית `applications`
ומופרד מקוד הספריות. מתוך checkout ניתן עדיין להריץ את קובץ ה־Python ישירות.

היישום משאיר את המקור ללא שינוי, מחלץ כל payload לתיקיית `attachments/`, יוצר `ole_map.csv`, מייצר `*_fixed.xlsx` שבו אובייקטי OLE מוחלפים במזהי `OLE_XXXX` וקישורים יחסיים, ולבסוף יוצר DuckDB מהקובץ המקורי. מסד הנתונים כולל את המיפוי וה־BLOBs של הקבצים שחולצו. קובץ ה־XLSX המתוקן הוא תוצר נוחות; ה־BLOB המקורי ב־DuckDB נשאר מקור האמת לשחזור בינארי.

ההיטל האנליטי לגליונות מוגבל ב־5 מיליון תאים כברירת מחדל דרך `--max-projection-cells`. אם הגבול נחצה, ה־BLOB המקורי וקטלוג התאים נשארים שלמים, אבל דוח ההמרה מסמן שהטבלאות האנליטיות נחתכו.

פירוט, מגבלות וקוד CLI: [applications/xlsx_to_duckdb/README.md](applications/xlsx_to_duckdb/README.md).

## כתיבה ועדכון

- build_stream() בונה Stream יחיד לפי Schema.
- patch_compound_file() / OleFileStreamPatcher מעדכנים Stream קיים באותו גודל בלבד — מגבלה מפורשת של API הכתיבה של olefile.
- CfbpyCompoundFileBuilder הוא adapter אופציונלי לבניית CFB v3 חדש ממיפוי נתיבי Streams ל־bytes. אחרי הכתיבה הספרייה פותחת מחדש את הקובץ באמצעות olefile ומשווה את כל ה־Streams בייט־לבייט. זוהי תלות ניסיונית ונפרדת; היא אינה כותבת CFB v4 ואינה משחזרת metadata מקורי של קובץ קיים.
- build_stream() לבדו אינו יצירת Compound File מלא.

## בדיקות

ה־CI מריץ את מטריצת הבדיקות על Python 3.10–3.15, כולל build של sdist/wheel והתקנה נקייה של ה־wheel. Python 3.10 נשמרת במטריצה לבדיקת תאימות לאחור; גרסאות פעילות חדשות נבדקות גם הן.

~~~bash
python -m pip install -e ".[test,cfbwriter]"
python -m pytest -q

בנוסף, שכבת ה־Directory מאמתת את קישורי left/right/child ואת עצי ה־red-black (root שחור, ללא red-red, ו־black-height מאוזן), מזהה מצביעים מחוץ לטווח, הפניות כפולות ומחזורים. תוצאות זמינות ב־`directory_link_anomalies`, `directory_tree_anomalies` וב־`CfbDirectoryEntry.link_errors`. בדיקות ה־CFB כוללות גם property-based fuzzing באמצעות Hypothesis: כותרות אקראיות, רשומות Directory פגומות ושרשראות FAT/MiniFAT אקראיות נבדקות תחת מגבלות זמן/גודל, כדי לוודא סיום מבוקר וזיהוי חריגות.
~~~

GitHub Actions מריץ את מטריצת Python 3.10–3.15, כולל קומפילציה, pytest, בניית sdist/wheel והתקנה נקייה של wheel. Python 3.10 נשמרת לבדיקת תאימות לאחור; בדיקות CFB writer מדלגות כאשר cfbpy אינו זמין.
