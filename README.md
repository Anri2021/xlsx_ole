# xlsx_ole — olecore

ספריות עזר מודולריות לפענוח OLE, לקריאת אובייקטים מתוך XLSX, לקישור אובייקטים לתאים ולשמירתם במסד נתונים. ליבת הפענוח אינה תלויה ב-XLSX או ב-DuckDB.

## עקרונות
- **Lossless first:** הבתים המקוריים נשמרים ללא שינוי; payload שחולץ נשמר בנפרד.
- **No guessing:** שם, טקסט וסוג ימולאו רק על בסיס שדות מפורשים או חתימות רשומות.
- **Opaque is valid:** תוכן לא מוכר נשמר כ-BLOB עם סטטוס opaque.
- **Declarative extensions:** פורמט חדש נרשם באמצעות StreamFormatSpec או Decoder.
- **Separation:** parsing, XLSX relationships, cell mapping ו-database adapters הן שכבות נפרדות.

## התקנה
```bash
python -m pip install -e ".[duckdb,test]"
```

## מבנה
- `olecore.model` — חוזי נתונים.
- `olecore.signatures` — זיהוי חתימות בינאריות.
- `olecore.registry` — Registry דקלרטיבי ל-Schemas ול-Decoders.
- `olecore.parser` — מנוע CFB/OLE שומר-מידע.
- `olecore.xlsx` — קריאת XLSX relationships ו-anchors.
- `olecore.cells` — שיוך אובייקטים לתאים.
- `olecore.table_mapping` — ייצוג ניטרלי למסד.
- `olecore.duckdb_export` — מתאם DuckDB.
- `examples/xlsx_to_duckdb` — דוגמת המרה.

## מדיניות נתונים
`raw_blob` הוא תמיד ה-Embedding המקורי. `payload_blob` נוצר רק לאחר זיהוי ופענוח חיובי. אין להסיק שם מתוך objectN.bin, אין להתייחס לכל Stream בשם CONTENTS כקובץ, ו-ANSI לא מפוענח ללא קידוד מפורש. אובייקטים לא מוכרים נשמרים ולא נזרקים.

## הרחבת פורמט
השתמשו ב-`StreamFormatSpec` כדי להגדיר נתיב Stream מדויק, Schema, שדות שם/טקסט ושדה payload. לפורמט מרובה Streams רשמו `PayloadDecoder`. ראו `docs/ARCHITECTURE.md`.

## דוגמה
```bash
python examples/xlsx_to_duckdb/convert.py input.xlsx output.duckdb
```

## כתיבה
`build_stream()` בונה Stream יחיד לפי Schema. יצירת Compound File מלא מחייבת CFB writer שמנהל Directory, FAT ו-MiniFAT; אין לבלבל בין Stream לבין קובץ OLE שלם.
