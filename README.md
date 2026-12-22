# מלאי חכם — סנכרון ספירת מלאי ומכירות מול Google Sheets

אפליקציית ווב בעברית (RTL) המותאמת למסעדות ובתי קפה: מאפשרת להעלות קובץ ספירת מלאי (`CSV`/`XLSX`/`XLS`) או תמונה/צילום מצלמה של ספירת מלאי ותמונת מכירות (דוח Z / מסך קופה), לפענח את הנתונים, לערוך ולאשר בטבלה, ולעדכן ישירות בגיליון Google Sheets.

## הגיליון שכבר נוצר עבורך
- **קישור ישיר:** https://docs.google.com/spreadsheets/d/1PTKcJAHeoRtK_3u4K38eKwVU2gh3dEhiijxA2jfKiy8/edit
- **לשוניות:**
  1. `מלאי ומכירות` — עמודות `מק"ט`, `שם פריט`, `מלאי פתיחה`, `מכירות`, `מלאי צפוי` (נוסחה), `ספירה נוכחית`, `פער / חוסר` (נוסחה), `סטטוס` (נוסחה + צבעים אוטומטיים) ו`תאריך עדכון`.
  2. `היסטוריית עדכונים` — לוג מלא של כל סנכרון מהאפליקציה.
  3. `סיכום` — לוח בקרה מסכם עם מדדי מלאי, חוסרים ועודפים.

## קבצים בפרויקט
- [index.html](file:///home/antigravity/inventory-sync-app/index.html) — ממשק האפליקציה
- [styles.css](file:///home/antigravity/inventory-sync-app/styles.css) — עיצוב רספונסיבי ומותאם למובייל
- [app.js](file:///home/antigravity/inventory-sync-app/app.js) — פענוח Excel/CSV (דרך SheetJS), פענוח תמונות (דרך Gemini Vision API), עריכה וסנכרון ל-Google Sheets
- [Code.gs](file:///home/antigravity/inventory-sync-app/Code.gs) — קוד צד-השרת ל-Google Apps Script

## חיבור חד-פעמי (דקה אחת)
1. פתח את הגיליון → **Extensions (תוספים) → Apps Script**.
2. העתק והדבק את התוכן של `Code.gs` (זמין גם בכפתור "העתק קוד" בתוך האפליקציה).
3. לחץ **Deploy (פריסה) → New deployment → Web app**.
4. בחר:
   - **Execute as:** `Me`
   - **Who has access:** `Anyone`
5. העתק את כתובת ה-Web App URL והדבק אותה ב**הגדרות וחיבור** באפליקציה.
6. כדי לפענח **תמונות** (כתב יד / דוח Z / צילום קופה), הדבק באותו חלון גם מפתח **Gemini API Key** (המפתח נשמר מקומית בדפדפן שלך בלבד). קבצי **Excel ו-CSV** עובדים גם בלי מפתח AI!
