# חוזי CUE, Arrow, Substrait ו־DataFusion

המסמך הזה מגדיר את מסלול ההמרה ההצהרתי. הוא מתמקד ביחסים ובטבלאות; לא בפענוח קבצים מוטמעים או במעבר בין מבנים בינאריים.

## שלוש שכבות חוזה נפרדות

1. **קטלוג מקור** — `xlsxopc` ו־`xlsxcontract` מתארים את המבנה הפיזי של חבילת XLSX/OPC, את החלקים, היחסים, הגיליונות, התאים והמטא־נתונים.
2. **חוזה יעד** — CUE ו־`TargetContract` מתארים יחסים, עמודות, טיפוסים לוגיים, nullable ומפתחות.
3. **תוכנית מיפוי** — CUE ו־`MappingPlan` מגדירים מאילו עמודות מקור נבנית כל עמודת יעד, אילו cast נדרשים ואילו ערכי קבוע/ברירת מחדל יש להחיל.

החוזים מתארים מבנים; הם אינם מבצעים את ההמרה. התוכנית היחסית נבנית ומורצת באמצעות DataFusion.

## זרימת המרה

```text
XLSX/OPC -> xlsxcontract -> Arrow Catalog
                               |
                  CUE target + mapping
                               |
                      Mapping Compiler
                               |
                      DataFusion Planner
                         /          \
                 Substrait IR     Optimized Execution
                                      |
                               Arrow RecordBatches
                                      |
                                  ArrowSink
                                      |
                                Target Database
```

## התקנה

```bash
python -m pip install -e ".[engine]"
```

ה־extra מתקין PyArrow ו־DataFusion. קורא XLSX/OPC הבסיסי נשאר ללא תלות ב־Arrow או DataFusion.

אימות CUE נעשה על ידי CUE CLI. יש להתקין את CLI באופן עצמאי ולוודא שהפקודה `cue` זמינה ב־PATH. כך CUE אינה הופכת לתלות בזמן ריצה לכל מי שרק קורא XLSX.

## דוגמה: חוזה יעד

```python
target = {
    "contract_version": "1",
    "relations": [{
        "name": "sheet_cells",
        "columns": [
            {"name": "sheet_name", "type": "utf8", "nullable": False},
            {"name": "cell_ref", "type": "utf8", "nullable": False},
            {"name": "value", "type": "utf8", "nullable": True},
        ],
        "primary_key": ["sheet_name", "cell_ref"],
    }],
}
```

## דוגמה: תוכנית מיפוי

```python
mapping = {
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
}
```

כל עמודות היעד חייבות להיות ממופות פעם אחת. אפשר למפות ערך קבוע במקום עמודת מקור, ולהגדיר `cast_to` או `default_value`. cast מפורש חייב להיות תואם לטיפוס שהוגדר בחוזה היעד.

`lossy_conversion_policy="reject"` הוא ברירת המחדל ומפיק CAST מחמיר. `"null"` משתמש ב־TRY_CAST, כך שערך שלא ניתן להמיר יהפוך ל־NULL; עמודת יעד שאינה nullable עדיין תכשיל את האימות.

## הפעלת המרה

```python
from xlsxflow import (
    MappingPlan,
    TargetContract,
    read_xlsx_arrow,
    write_datafusion_results,
)

catalog = read_xlsx_arrow("book.xlsx")
target_contract = TargetContract.from_dict(target)
mapping_plan = MappingPlan.from_dict(mapping)

class DatabaseSink:
    def begin(self, source, target):
        # Begin a database transaction; persist source identity/metadata.
        ...
    def write_batch(self, relation, record_batch):
        # Write one Arrow RecordBatch to the target relation.
        ...
    def commit(self):
        ...
    def rollback(self):
        ...

result = write_datafusion_results(
    catalog,
    target_contract,
    mapping_plan,
    DatabaseSink(),
)
```

ה־sink חייב לממש ארבע פעולות: `begin`, `write_batch`, `commit`, `rollback`. זהו ממשק היעד היחיד שהמנוע דורש. ה־sink אחראי לפרטי החיבור, יצירת הטבלאות, כתיבת Arrow/SQL והטרנזקציות של ספק היעד.

## אימות עם CUE

קובצי הסכמה ארוזים בחבילה:
- `schemas/catalog.cue` — מודלי רשומות XLSX/OPC.
- `schemas/target.cue` — `#TargetContract`.
- `schemas/mapping.cue` — `#MappingPlan`.

דוגמה:

```python
from xlsxflow import validate_with_cue

validate_with_cue(target, "target", "#TargetContract")
validate_with_cue(mapping, "mapping", "#MappingPlan")
```

שכבת Python מספקת ולידציה מוקדמת ל־TargetContract ול־MappingPlan. CUE מוסיף אימות הצהרתי פורמלי ושימוש חוזר בסכמות מחוץ ל־Python.

## Substrait ותוכנית הביצוע

`DataFusionEngine.substrait_json(sql)` מפיק ייצוג JSON, ו־`substrait_bytes(sql)` מפיק protobuf bytes של תוכנית Substrait. התוכנית נוצרת מהתוכנית הלוגית של DataFusion. DataFusion מריץ את התוכנית המקומית שלו ומבצע אופטימיזציה; הייצוג Substrait נועד לשיתוף, שמירה או העברה למנוע תואם.

Substrait מייצג תוכניות יחסיות. הוא אינו מחליף את קטלוג OPC ואינו מתאר את הבתים של חלקי ZIP. יחסי OPC עצמם יכולים להישמר כטבלת מקור ולהיות ממופים כטבלה אם היישום זקוק לכך; התוכן של חלק מוטמע נשאר BLOB אטום.

## אחריות ומגבלות

- `read_xlsx_arrow()` בונה כעת את הקטלוג והטבלאות בזיכרון; רק תוצאות DataFusion מועברות ל־sink ב־RecordBatches. אין לטעון שמסלול ZIP-to-DB הוא streaming מלא.
- עמודות דינמיות ונתונים הטרוגניים נדרשים למיפוי מפורש ולטיפוס יעד.
- DataFusion אינו כותב בעצמו לכל DB. ה־sink/connector הוא שכבת היעד.
- מפתחות ראשיים מוגדרים בחוזה, אך האכיפה הפיזית עליהם היא באחריות יעד האחסון.
- שמירת BLOB המקור וחלקי OPC אינה מתחלפת בהמרת טבלאות ואינה תלויה בתוצאת DataFusion.
