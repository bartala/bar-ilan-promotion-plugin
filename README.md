# Bar-Ilan University Academic Promotion Dossier — Universal AI Skill & Plugin

חבילת הפצה אוניברסלית (Plugin / Skill / Custom GPT) שממירה קורות חיים קיימים של חבר/ת סגל לשני המסמכים הרשמיים של **אוניברסיטת בר-אילן** בפורמט Word (`.docx`):

1. **טופס הצעה לוועדת המינויים (עברית, RTL מלא)** — סעיפים 1–19, כולל סימון משבצות אוטומטי, קישורי מקור לכל מאמר, חישוב אוטומטי של **טופס ריכוז ההישגים האקדמיים** ונספחים מותנים (נספח א', ב', ג').
2. **קובץ קורות חיים באנגלית (לוועדה המקצועית ולממליצים)** — כותרות עליונות ותחתונות, טבלאות מובנות, חלוקה ל-`I. UNTIL LAST PROMOTION` ו-`II. SINCE LAST PROMOTION`, מספור רציף ל-`*ACCEPTED FOR PUBLICATION`, רצף כרונולוגי לפרסומים לא-שפיטים וכנסים, וניסוח `ACADEMIC PROFILE` בגוף ראשון.

---

## איך מתקינים ומשתמשים בכל פלטפורמה?

### 1. Antigravity
התקנה בפקודה אחת מ-GitHub:
```bash
agy plugin install https://github.com/<YOUR_ORG>/bar-ilan-promotion-plugin
```
*(דרישת קדם מקומית: `uv` או `python3` עם `python-docx`.)*

### 2. Claude Code
אותו ריפו כולל `.claude-plugin/plugin.json` ותיקיית `skills/bar-ilan-promotion/` — ניתן להתקין ישירות כ-Plugin או להעתיק את `skills/bar-ilan-promotion/` לתיקיית `.claude/skills/`.

### 3. Claude.ai (ווב / אפליקציה)
1. הורד את הקובץ המוכן: `dist/bar-ilan-promotion-claude-skill.zip`
2. ב-Claude.ai היכנס ל-**Settings → Capabilities → Skills** והעלה את קובץ ה-ZIP.
3. פתח שיחה חדשה, צרף קורות חיים ובקש להכין את הטפסים של בר-אילן.

### 4. ChatGPT (Custom GPT — הכי נוח לחברי סגל לא-טכניים)
עקוב אחר המדריך הקצר ב-`chatgpt/SETUP_GUIDE.md`:
- הדבק את `chatgpt/CUSTOM_GPT_INSTRUCTIONS.md`
- העלה את 5 הקבצים מ-`skills/bar-ilan-promotion/{references,scripts}`
- הפעל **Code Interpreter** ושתף קישור אחד לכולם.

### 5. Codex (OpenAI CLI)
העתק את `skills/bar-ilan-promotion/` לתיקיית `.agents/skills/` בפרויקט או בתיקייה הגלובלית.

---

## איך מפרסמים ל-GitHub?
```bash
cd bar-ilan-promotion-plugin
git init
git add .
git commit -m "Initial release: Bar-Ilan University promotion dossier plugin"
git branch -M main
git remote add origin https://github.com/<YOUR_ORG>/bar-ilan-promotion-plugin.git
git push -u origin main
```
