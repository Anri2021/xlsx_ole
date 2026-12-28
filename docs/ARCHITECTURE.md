# ארכיטקטורה

הפרויקט מחולק למקור XLSX/OPC, חוזי נתונים, מנוע המרה וממשקי יעד. מסלול ההמרה התקני אינו פותח תוכן מוטמע ואינו תלוי במסד נתונים מסוים.

## שכבות

### 1. xlsxopc — קורא מקור

קורא את מבנה XLSX התקני: ZIP members, Content Types, Relationships, workbook/sheets, תאים פיזיים ומבני XML. קשרים חיצוניים נשמרים כהפניות ואינם נשלפים. לכל חלק חבילה מחושבים גודל ו־SHA-256 תחת מגבלות משאבים מפורשות.

אובייקט מוטמע מזוהה רק באמצעות יחסי OPC, Content Type, שם החלק, מטא־נתוני מיקום ומאפייני צורה זמינים. הבתים המקוריים שלו נשמרים כחלק OPC ולא נשלחים למפענח ייעודי.

### 2. xlsxcontract — חוזה רשומות ניטרלי

מודל רשומות immutable ו־CatalogSink נשארים ממשק פשוט למערכות יעד המעוניינות בכתיבת רשומות: begin(source), write(record), commit(), rollback().

כברירת מחדל, InventoryOptions.include_package_part_blobs=True שומרת את הבתים המפוענחים בכל PackagePartRecord, כפי שנדרש במסלול הרשומות הקיים. אפשר להגדיר False: החלק נקרא ומחושב לו hash במקטעים מוגבלים אך הבינארי אינו נשמר ברשומה; הקובץ המקורי נשאר מקור השימור.

### 3. xlsxflow — שכבת Arrow והמרה הצהרתית

read_xlsx_arrow() משתמשת ב־xlsxcontract כדי ליצור טבלאות Arrow מהקטלוג. אין בה קוד למסד נתונים. שכבת ההמרה כוללת:

- TargetContract — מודל יחסים, עמודות, טיפוסים לוגיים, nullable ומפתחות.
- MappingPlan — מיפוי הצהרתי פשוט של עמודות, ערכים קבועים, casts וערכי ברירת מחדל.
- ExecutionPlan — DAG של פעולות יחסיות: scan, filter, project, join, aggregate, sort, limit, distinct ו־union_all.
- DataFusionEngine — רישום טבלאות Arrow, קומפילציה/אופטימיזציה של SQL, הרצה והפקת Substrait.
- ArrowSink — חוזה יעד להעברת RecordBatches בתוך טרנזקציה.

הקומפיילר מקבל AST מוגבל של ביטויים ואינו מקבל SQL חופשי מתוך חוזה המשתמש. כל פלט DAG חייב להתאים לשמות ולסדר העמודות בחוזה היעד; טיפוסים ו־nullability נבדקים לפני כל batch שנכתב.

## התפקיד של כל תקן/רכיב

| רכיב | תפקיד | מה הוא אינו |
|---|---|---|
| CUE | הגדרת סכמות, טיפוסים, אילוצים וחוזי מקור/יעד/תוכנית. | מנוע הרצה. |
| Apache Arrow | מודל עמודתי בזיכרון ופורמט RecordBatch להעברה. | שפת מיפוי או DB. |
| Substrait | ייצוג נייד של תוכנית המרה יחסית/אלגברה יחסית. | סריאליזציה כללית של כל גרף OPC או קובץ בינארי. |
| Apache DataFusion | אופטימיזציה וביצוע של שאילתות יחסיות על Arrow. | קורא XLSX או מפענח פורמטים מוטמעים. |

## זרימת המידע

    XLSX bytes
       |
       v
    xlsxopc: ZIP / OPC / XML inventory
       |
       v
    xlsxcontract: typed source records
       |
       v
    xlsxflow: Arrow relations
       |                       CUE target + DAG plan
       |                                  |
       +----------------------------------+
                      |
                      v
              DAG SQL compiler
                      |
                      v
         DataFusion logical + physical plan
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

- ה־XLSX המקורי נשמר ב־SourceRecord.raw_blob ללא שינוי.
- במסלול xlsxcontract, ניתן לשמור כל חלק OPC פעם אחת ב־PackagePartRecord.raw_blob.
- במסלול xlsxflow, ברירת המחדל היא לא להעתיק את הבינאריים לעמודות Arrow. ArrowCatalog.read_part_bytes(part_name) שולף חלק לפי דרישה מתוך קובץ המקור השמור.
- רשומות אובייקט ובקרה מחזיקות הפניות לחלק OPC; מנוע DataFusion אינו ממיר אוטומטית קבצים מוטמעים, תמונות או תוכן בינארי.
- שמירת המקור אינה מבטיחה שכתיבה מחדש של XLSX תהיה זהה byte-for-byte מבחינת מבנה ZIP, סדר חברים או פרטי דחיסה. המקור המדויק נשאר נגיש בנפרד.

## יעדי אחסון

הצרכן מממש ArrowSink ובוחר את סכמת היעד, ה־driver, כתיבת batch, מפתחות/אינדקסים וטרנזקציות. אין דרישה לספק DB מסוים. examples/sqlite_arrow_sink.py הוא adapter עובד המדגים יצירת טבלאות, בדיקת סכמות קיימות, שימור קובץ המקור וכתיבת Arrow batches בטרנזקציה. xlsxduckdb נשאר מתאם שימושי ל־DuckDB; applications/xlsx_to_duckdb נשאר יישום נפרד.

## תאימות

olecore נשאר כרכיב תאימות נפרד. הוא אינו מיובא על ידי xlsxopc או במסלול ברירת המחדל של xlsxflow, ואינו חלק מהיקף הקריאה וההמרה של XLSX תקני. התוספות החדשות אינן תלויות בו.

## ביצועים וגבולות

ה־Package Parts נקראים ומחושבים להם hashes במקטעים של 1 MiB. במסלול xlsxflow, אין שמירת עותק מפוענח של כל חלקי ZIP כברירת מחדל, ו־Arrow אינו מחזיק עמודות BLOB כפולות. חלקים בינאריים ניתנים לשליפה לפי דרישה מהמקור השמור.

xlsxopc.iter_xlsx_cells() ו־xlsxopc.iter_xlsx_structures() מספקים קריאה מדורגת של XML, מנקים nodes שכבר עובדו ושומרים על ordinal/path. פונקציות read_xlsx_cells() ו־read_xlsx_structures() נשארו wrappers תואמים המממשים את החוזה הישן על ידי החזרת tuples.

עם זאת, write_xlsx_inventory() עדיין בונה את רשומות התאים והמבנים לפני העברתן ל־sink, ו־read_xlsx_arrow() בונה את Arrow tables בזיכרון. לכן המערכת אינה מבטיחה עדיין streaming מלא מקובץ ZIP ועד DB. השלב הבא הוא כתיבה של batches ישירות ל־CatalogSink או ל־Parquet staging, ולאחר מכן רישום מקורות ה־Parquet ב־DataFusion.

כשל באימות חוזה, cast, או כתיבת batch מפסיק את ההעברה ומפעיל rollback. ArrowSink אחראי להבטיח אטומיות ביעד.
