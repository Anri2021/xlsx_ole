# xlsx_ole — XLSX/OPC, CUE, Arrow, Substrait ו־DataFusion

הפרויקט מספק מסלול קריאה והמרה של קובצי XLSX תקניים בלבד. הוא מפריד בין מבנה המקור, חוזי הנתונים, מנוע ההמרה ויעד האחסון.

## הארכיטקטורה

| רכיב | אחריות |
|---|---|
| xlsxopc | קריאת ZIP/OPC של XLSX: חלקי החבילה, Content Types, Relationships, גיליונות, תאים ומבני XML. |
| xlsxcontract | מודל רשומות ניטרלי ליעד, כולל שימור מקור ו־Package Parts. |
| xlsxflow | המרת הקטלוג ל־Arrow, חוזי CUE, קומפילציית DAG והרצת DataFusion. |
| CUE | הגדרת טיפוסים, אילוצים וחוזי קטלוג, יעד ותוכנית DAG. |
| Arrow | ייצוג הנתונים העמודתי בזיכרון. |
| Substrait | ייצוג נייד של תוכניות המרה יחסיות. |
| DataFusion | אופטימיזציה והרצת השאילתות ותוכניות ההמרה. |
| ArrowSink | ממשק קטן שמממש יעד האחסון הנבחר. |

xlsxduckdb נשאר מתאם אופציונלי ל־DuckDB, ו־applications/xlsx_to_duckdb נשאר יישום נפרד. הם אינם מגדירים את מודל הנתונים האוניברסלי.

## גבול שימור התוכן

- SourceRecord.raw_blob שומר את קובץ ה־XLSX המקורי byte-for-byte.
- PackagePartRecord.raw_blob זמין במסלול הרשומות של xlsxcontract; אפשר גם לקרוא ולחשב hash לכל חלק בלי לשמור את הבינארי בזיכרון.
- אובייקטים מוטמעים, תמונות, מסמכים וקובצי בינארי אחרים מזוהים ברמת OPC באמצעות קשרים, Content Types, מיקום והפניה ל־Package Part.
- במסלול xlsxflow, חלקי OPC אינם מועתקים לעמודות Arrow כברירת מחדל. הבינארי המקורי נשאר בתוך ה־XLSX השמור ונשלף לפי דרישה באמצעות catalog.read_part_bytes(part_name).
- הבתים המוטמעים נשמרים כפי שהם. אין ניסיון לפענח את תוכנם, להפעילם או להמירם לנתונים סמנטיים.
- כתיבה מחדש של קובץ ZIP אינה מובטחת להיות זהה ברמת סדר החברים, דחיסה או מטא־נתונים; המקור המקורי נשמר בנפרד בדיוק.

מסלול xlsxflow אינו מבצע בדיקת CFB/OLE ואינו מייבא את olecore. חבילת olecore נשמרת כרכיב תאימות מבודד בלבד ואינה חלק ממסלול XLSX התקני.

## התקנה

קריאת XLSX/OPC וחוזה הרשומות אינם דורשים מנוע נתונים חיצוני:

    python -m pip install -e .

להפעלת Arrow ו־DataFusion:

    python -m pip install -e ".[engine]"

אימות CUE בזמן ריצה דורש התקנה נפרדת של CUE CLI והוספת הפקודה cue ל־PATH. אין תלות Python חובה ב־Go או ב־CUE.

## המרה פשוטה באמצעות MappingPlan

מסלול MappingPlan מתאים להקרנות ישירות: בחירת עמודות, ערכים קבועים, casts וערכי ברירת מחדל. דוגמת השימוש המלאה נמצאת בבדיקות tests/test_xlsxflow.py ובמסמך SCHEMA_ENGINE.

## תוכניות DAG יחסיות

לזרימות מורכבות משתמשים ב־ExecutionPlan. התוכנית היא DAG הצהרתי של פעולות נתונים — ללא SQL חופשי:

- scan — מקור מתוך טבלת Arrow.
- filter — תנאי סינון מבוסס AST של ביטויים.
- project — בחירת עמודות וחישוב ביטויים.
- join — חיבור יחסים מסוג inner/left/right/full עם מפתחות שוויון.
- aggregate — group by ו־count/sum/avg/min/max.
- sort, limit, distinct, union_all.

הקומפיילר בודק שמות, קישורים בין צמתים, היעדר מעגלים, שמות וסדר עמודות, ופלט מול חוזה היעד. הוא מייצר CTEs ו־SQL מוגבל למפעילים המותרים; DataFusion מבצע אופטימיזציה ומפיק Substrait.

חוזה DAG נמצא ב־src/xlsxflow/schemas/plan.cue. אפשר לבדוק תוכנית באמצעות validate_with_cue(plan, "plan", "#ExecutionPlan"), ולהריץ אותה באמצעות write_execution_plan_results(catalog, target, plan, sink).

## יעד אחסון לדוגמה

ArrowSink הוא הממשק היחיד שהמנוע דורש מהיעד: begin, write_batch, commit ו־rollback. הוא אחראי לחיבור, ליצירת הסכמות הפיזיות, לכתיבת batch ולטרנזקציות.

קיים מתאם SQLite עובד לדוגמה ב־examples/sqlite_arrow_sink.py. המתאם שומר גם את קובץ המקור בטבלת _xlsxflow_sources, יוצר טבלאות יעד מתוך TargetContract, בודק התאמה של סכמות קיימות ומבצע rollback אם כתיבה נכשלת.

## חוזים ו־Substrait

קובצי CUE נמצאים ב־src/xlsxflow/schemas/:
- catalog.cue — רשומות XLSX/OPC שמקורן בחבילה.
- target.cue — סכמת היעד היחסית.
- mapping.cue — מיפוי עמודות פשוט.
- plan.cue — חוזה תוכנית DAG.

לכל מיפוי או תוכנית DAG מופקת תוכנית Substrait דרך DataFusionEngine.substrait_json() ו־substrait_bytes(). Substrait הוא ייצוג לתוכניות יחסיות; הוא אינו פורמט כללי לייצוג כל גרף OPC או תוכן בינארי.

## כללי המרה ואובדן מידע

- המרת טיפוסים נעשית מפורשות באמצעות cast_to; היא חייבת להתאים לטיפוס שהוגדר בחוזה היעד.
- ברירת המחדל lossy_conversion_policy="reject" משתמשת ב־CAST מחמיר. המדיניות "null" מאפשרת TRY_CAST והפיכת ערכים שלא הומרו ל־NULL.
- עמודות יעד נדרשות כולן במיפוי. אי־התאמת סכמת Arrow או NULL בעמודה שאינה nullable עוצרים את ההעברה ומפעילים rollback.
- מפתחות ראשיים מוגדרים בחוזה היעד; אכיפתם בפועל נעשית על ידי sink היעד.
- החוזה מתאר את קטלוג XLSX/OPC, לא פענוח סמנטי של כל תכונת Excel.

## ביצועים וגבולות נוכחיים

read_xlsx_arrow() שומר את XLSX המקורי פעם אחת וקורא/מחשב hash של חלקי OPC במקטעים של 1 MiB; כברירת מחדל הוא לא שומר עותקים מפוענחים של כל חלקי ZIP ולא מכניס אותם ל־Arrow. קריאת חלק בודד נעשית לפי דרישה.

יש כעת iterators ציבוריים xlsxopc.iter_xlsx_cells() ו־xlsxopc.iter_xlsx_structures() שקוראים worksheet/XML בהדרגה ומנקים nodes שכבר עובדו. read_xlsx_cells() ו־read_xlsx_structures() נשארו wrappers תואמים שמחזירים tuples. עם זאת, write_xlsx_inventory() ו־read_xlsx_arrow() עדיין אוספים את הרשומות/Arrow Tables לפני ההעברה; לכן מסלול ZIP-to-DB עדיין אינו streaming מלא. השלב הבא הוא לחבר את ה־iterators ל־CatalogSink ול־Parquet/Arrow staging בלי לשנות את חוזי המקור/יעד.

ראו docs/ARCHITECTURE.md, docs/SCHEMA_ENGINE.md, docs/DATABASE_CONTRACT.md, docs/XLSXOPC.md, ומתאם SQLite ב־examples/sqlite_arrow_sink.py.
