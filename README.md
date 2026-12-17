# Bar-Ilan University Academic Promotion - Universal AI Skill & Plugin

> [!IMPORTANT]
> **הצהרת פרטיות ואחריות / Privacy & Verification Disclaimer**
> - **עיבוד ענן באמצעות AI:** הנתונים המוזנים לצ'אט מעובדים באמצעות מודלי בינה מלאכותית בענן. **כל משתמש/ת אחראי/ת באופן בלעדי** לשיקול הדעת לגבי שיתוף מידע אישי או רגיש (כגון מס' ת"ז, תאריך לידה או מידע חסוי) — ניתן להשאיר שדות רגישים ריקים ולהשלים אותם ידנית בקובץ ה-Word הסופי.
> - **אחריות לאימות ובדיקה:** תוצרי AI עלולים להכיל אי-דיוקים או הזיות (hallucinations). **האחריות הבלעדית לבדיקה, אימות ודיוק** של כל הנתונים, הפרסומים, הקישורים, המספרים והטבלאות לפני הגשה לוועדות האוניברסיטה חלה על המועמד/ת בלבד.
>
> *Data submitted to this tool is processed by cloud-based AI models. Each user is solely responsible for deciding what personal or sensitive data to share (sensitive fields such as ID numbers can be left blank and filled in manually in the exported `.docx`). Users are also solely responsible for verifying that all generated files are completely accurate and free of AI errors or hallucinations prior to submission.*

חבילת הפצה אוניברסלית (Plugin / Skill / Custom GPT) שממירה קורות חיים קיימים של חבר/ת סגל לשני המסמכים הרשמיים של **אוניברסיטת בר-אילן** בפורמט Word (`.docx`):

1. **טופס הצעה לוועדת המינויים (עברית, RTL מלא)** — סעיפים 1–19, כולל סימון משבצות אוטומטי, השלמת קישורי מקור (DOI/URL) למאמרים שחסרים, דירוגי כתבי עת (**SJR** ו-**WOK/JCR JIF**), חישוב אוטומטי של **טופס ריכוז ההישגים האקדמיים** ונספחים מותנים (נספח א', ב', ג').
2. **קובץ קורות חיים באנגלית (לוועדה המקצועית ולממליצים)** — כותרות עליונות ותחתונות, טבלאות מובנות, חלוקה ל-`I. UNTIL LAST PROMOTION` ו-`II. SINCE LAST PROMOTION`, מספור רציף ל-`*ACCEPTED FOR PUBLICATION`, דירוגי כתבי עת (SJR + JIF), רצף כרונולוגי לפרסומים לא-שפיטים וכנסים, וניסוח `ACADEMIC PROFILE` בגוף ראשון.

---

## איך מתקינים ומשתמשים בכל פלטפורמה?

### 1. Antigravity
התקנה בפקודה אחת מ-GitHub:
```bash
agy plugin install https://github.com/bartala/bar-ilan-promotion-plugin
```
*(דרישת קדם מקומית: `uv` או `python3` עם `python-docx`.)*

### 2. Claude Code
אותו ריפו כולל `.claude-plugin/plugin.json` ותיקיית `skills/bar-ilan-promotion/` — ניתן להתקין ישירות כ-Plugin או להעתיק את `skills/bar-ilan-promotion/` לתיקיית `.claude/skills/`.

### 3. Claude.ai (ווב / אפליקציה)
1. הורד את הקובץ המוכן: [bar-ilan-promotion-claude-skill.zip](https://github.com/bartala/bar-ilan-promotion-plugin/raw/main/dist/bar-ilan-promotion-claude-skill.zip)
2. ב-Claude.ai היכנס ל-**Settings → Capabilities → Skills** והעלה את קובץ ה-ZIP.
3. פתח שיחה חדשה, צרף קורות חיים ובקש להכין את הטפסים של בר-אילן.

### 4. ChatGPT (Custom GPT — הכי נוח לחברי סגל לא-טכניים)
עקוב אחר המדריך הקצר ב-`chatgpt/SETUP_GUIDE.md`:
- הדבק את `chatgpt/CUSTOM_GPT_INSTRUCTIONS.md`
- העלה את 5 הקבצים מ-`skills/bar-ilan-promotion/{references,scripts}`
- הפעל **Code Interpreter** ושתף קישור אחד לכולם.

### 5. Codex (OpenAI CLI)
העתק את `skills/bar-ilan-promotion/` לתיקיית `.agents/skills/` בפרויקט או בתיקייה הגלובלית.
