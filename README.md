# xlsx_ole — XLSX/OPC, CUE, Arrow, Substrait ו־DataFusion

הפרויקט מספק מסלול קריאה והמרה של קובצי **XLSX תקניים בלבד**. הוא מפריד בין מבנה המקור, חוזי הנתונים, מנוע ההמרה ויעד האחסון.

## הארכיטקטורה

| רכיב | אחריות |
|---|---|
| `xlsxopc` | קריאת ZIP/OPC של XLSX: חלקי החבילה, Content Types, Relationships, גיליונות, תאים ומבני XML. |
| `xlsxcontract` | מודל רשומות ניטרלי ליעד, כולל שימור מקור ו־Package Parts. |
| `xlsxflow` | המרת הקטלוג ל־Arrow, חוזי CUE, קומפילציית מיפוי והרצת DataFusion. |
| **CUE** | הגדרת טיפוסים, אילוצים וחוזי מקור/יעד/מיפוי. |
| **Arrow** | ייצוג הנתונים העמודתי בזיכרון. |
| **Substrait** | ייצוג נייד של תוכניות המרה יחסיות. |
| **DataFusion** | אופטימיזציה והרצת השאילתות ותוכניות ההמרה. |
| `ArrowSink` | ממשק קטן שמממש יעד האחסון הנבחר. |

`xlsxduckdb` נשאר מתאם אופציונלי ל־DuckDB, ו־`applications/xlsx_to_duckdb` נשאר יישום נפרד. הם אינם מגדירים את מודל הנתונים האוניברסלי.

## גבול שימור התוכן

- `SourceRecord.raw_blob` שומר את קובץ ה־XLSX המקורי byte-for-byte.
- `PackagePartRecord.raw_blob` שומר את התוכן המקורי של כל חלק OPC לאחר פתיחת חבר ה־ZIP.
- אובייקטים מוטמעים, תמונות, מסמכים וקובצי בינארי אחרים מזוהים ברמת OPC באמצעות קשרים, Content Types, מיקום והפניה ל־Package Part.
- הבתים המוטמעים נשמרים כפי שהם. אין ניסיון לפענח את תוכנם, להפעילם או להמירם לנתונים סמנטיים.
- כתיבה מחדש של קובץ ZIP אינה מובטחת להיות זהה ברמת סדר החברים, דחיסה או מטא־נתונים; המקור המקורי נשמר בנפרד בדיוק.

המסלול `xlsxflow` אינו מבצע בדיקת CFB/OLE ואינו מייבא את `olecore`. חבילת `olecore` נשמרת כרכיב תאימות מבודד בלבד ואינה חלק ממסלול XLSX התקני.

## התקנה

קריאת XLSX/OPC וחוזה הרשומות אינם דורשים מנוע נתונים חיצוני:

```bash
python -m pip install -e .
```

להפעלת Arrow ו־DataFusion:

```bash
python -m pip install -e ".[engine]"
```

אימות CUE בזמן ריצה דורש התקנה נפרדת של CUE CLI והוספת הפקודה `cue` ל־PATH. אין תלות Python חובה ב־Go או ב־CUE.

## דוגמת שימוש מקצה לקצה

```python
from xlsxflow import (
    MappingPlan,
    TargetContract,
    read_xlsx_arrow,
    write_datafusion_results,
)

catalog = read_xlsx_arrow("book.xlsx")

target = TargetContract.from_dict({
    "contract_version": "1",
    "relations": [{
        "name": "sheet_cells",
        "columns": [
            {"name": "sheet_name", "type": "utf8", "nullable": False},
            {"name": "cell_ref", "type": "utf8", "nullable": False},
            {"name": "value", "type": "utf8"},
        ],
        "primary_key": ["sheet_name", "cell_ref"],
    }],
})

mapping = MappingPlan.from_dict({
    "mapping_version": "1",
    "lossy_conversion_policy": "reject",
    "relations": [{
        "source_relation": "cells",
        "target_relation": "sheet_cells",
        "projections": [
            {"target_column": "sheet_name", "source_column": "sheet_name"},
            {"target_column": "cell_ref", "source_column": "cell_reference"},
            {"target_column": "value", "source_column": "value_text"},
        ],
    }],
})

class MyArrowSink:
    def begin(self, source, target_contract):
        # Open the target transaction and prepare its target tables.
        ...

    def write_batch(self, relation_name, record_batch):
        # Persist one Arrow RecordBatch in the destination database.
        ...

    def commit(self):
        ...

    def rollback(self):
        ...

sink = MyArrowSink()
result = write_datafusion_results(catalog, target, mapping, sink)
print(result.row_counts)
```

ה־sink הוא המקום היחיד שמכיר את מסד הנתונים המסוים. הוא אחראי לחיבור, ל־SQL/driver, לסכימת היעד ולטרנזקציות; מנוע ההמרה נשאר בלתי תלוי בספק DB.

## חוזים ו־Substrait

קובצי CUE נמצאים ב־`src/xlsxflow/schemas/`:
- `catalog.cue` — רשומות XLSX/OPC שמקורן בחבילה.
- `target.cue` — סכמת היעד היחסית.
- `mapping.cue` — מיפוי בין יחסי מקור ליחסי יעד.

אפשר לאמת ערך מול חוזה CUE באמצעות:

```python
from xlsxflow import validate_with_cue

validate_with_cue(target_definition, "target", "#TargetContract")
```

הפונקציה מפעילה את CUE CLI; בדיקות המבנה הבסיסיות של Python נעשות גם על ידי `TargetContract.from_dict()` ו־`MappingPlan.from_dict()`.

לכל מיפוי מופקת תוכנית Substrait בפורמט JSON ו־protobuf bytes דרך `DataFusionEngine.substrait_json()` ו־`DataFusionEngine.substrait_bytes()`. DataFusion מריץ את התוכנית האופטימלית שלו ומחזיר Arrow RecordBatches ל־sink. Substrait הוא ייצוג לתוכניות יחסיות; הוא אינו פורמט כללי לייצוג כל גרף OPC או תוכן בינארי.

## כללי המרה ואובדן מידע

- המרת טיפוסים נעשית מפורשות באמצעות `cast_to`; היא חייבת להתאים לטיפוס שהוגדר בחוזה היעד.
- ברירת המחדל `lossy_conversion_policy="reject"` משתמשת ב־CAST מחמיר. המדיניות `"null"` מאפשרת TRY_CAST והפיכת ערכים שלא הומרו ל־NULL.
- עמודות יעד נדרשות כולן במיפוי. אי־התאמת סכמת Arrow או NULL בעמודה שאינה nullable עוצרים את ההעברה ומפעילים rollback.
- מפתחות ראשיים מוגדרים בחוזה היעד; אכיפתם בפועל נעשית על ידי sink היעד.
- חוזה המקור הוא קטלוג XLSX/OPC. הוא אינו מבטיח פענוח סמנטי של כל תכונת Excel; תוכן שלא מפוענח עדיין נשמר כחלקי חבילה אטומים.

## תאימות ותחזוקה

`xlsxcontract.CatalogSink` נשאר זמין עבור צרכנים שמעדיפים העברת רשומות אחת-אחת. `xlsxflow.ArrowSink` הוא המסלול המיועד להמרות עמודתיות באמצעות DataFusion. שני הממשקים בלתי תלויים במסד הנתונים.

ראו [מסמך הארכיטקטורה](docs/ARCHITECTURE.md), [מפרט מנוע הסכמות וההמרה](docs/SCHEMA_ENGINE.md), [חוזה הרשומות](docs/DATABASE_CONTRACT.md), ו־[XLSX/OPC](docs/XLSXOPC.md).
