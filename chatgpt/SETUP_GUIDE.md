# הקמת Custom GPT ב-ChatGPT (תוך 2 דקות)

כדי לאפשר לכל חבר/ת סגל להשתמש בכלי ישירות דרך ChatGPT בלי להתקין שום דבר על המחשב:

1. היכנס ל-ChatGPT ולחץ על **Explore GPTs** → **Create** (למעלה מימין).
2. עבור ללשונית **Configure**:
   - **Name**: `מסייע לקידום אקדמי — אוניברסיטת בר-אילן` (או `Bar-Ilan Promotion Dossier Assistant`)
   - **Description**: `ממיר קורות חיים קיימים לטופס ההצעה בעברית (כולל טופס ריכוז הישגים) ולקובץ קורות החיים באנגלית לפי הפורמט הרשמי של אוניברסיטת בר-אילן.`
   - **Instructions**: העתק והדבק את כל התוכן של הקובץ `CUSTOM_GPT_INSTRUCTIONS.md`.
   - **Conversation starters** (מומלץ):
     - `העליתי את קורות החיים שלי — עזור לי להכין טופס הצעה וקובץ קורות חיים באנגלית לקידום בבר-אילן`
     - `בדוק מה חסר בקורות החיים שלי עבור טופס ההצעה לוועדת המינויים`
3. תחת **Knowledge**, לחץ על **Upload files** והעלה את **6 הקבצים הבאים** מתוך `skills/bar-ilan-promotion/`:
   - `references/english_cv_format.md`
   - `references/proposal_form_format.md`
   - `references/journal_rankings_guide.md`
   - `references/candidate_schema.json`
   - `scripts/generate_english_cv.py`
   - `scripts/generate_proposal_form.py`
4. תחת **Capabilities**, ודא שמסומן **`Code Interpreter & Data Analysis`** (זה מה שמאפשר ל-ChatGPT להריץ את סקריפטי ה-Python ולייצר קובצי `.docx` להורדה!).
5. לחץ **Create / Save** ובחר **Anyone with the link** (או פרסם ל-GPT Store) ושתף את הקישור עם חברי הסגל.
