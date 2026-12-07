# Auto Typer

כלי קטן שמקליד או מדביק טקסט וקוד בכל חלון – גם בתוך שולחן עבודה מרוחק (VMware/Omnissa Horizon, Citrix, RDP) שבו העתק-הדבק חסום או מוגבל.
עובד ב-**Windows** וב-**Mac**.

A small tool that types or pastes text and code into any window – including remote desktops where copy-paste is blocked or capped. Works on Windows and macOS. (English summary at the bottom.)

---

## 🤖 התקנה בעזרת Claude (הכי קל)

לא צריך להבין בקוד. פותחים את Claude במחשב (אפליקציית Claude לדסקטופ), מדביקים את זה ושולחים:

```
תתקין לי בבקשה את הכלי הזה במחשב ותסביר לי איך להשתמש בו:
https://github.com/yuval-e-code/auto-typer
תעקוב אחרי ההוראות ב-README של הריפו.
```

Claude יקרא את ההוראות למטה ויעשה את ההתקנה. ב-Mac הוא יבקש מכם להריץ פקודה אחת ב-Terminal ולאשר שתי הרשאות – זה הכול.

---

## התקנה ידנית

### Mac

1. אם אין Python במחשב: להוריד ולהתקין מ-<https://www.python.org/downloads/macos/> (ההתקנה הרגילה, הבא-הבא-סיום).
2. לפתוח **Terminal** (Spotlight → להקליד Terminal), להדביק את השורה הזו וללחוץ Enter:

   ```
   curl -fsSL https://raw.githubusercontent.com/yuval-e-code/auto-typer/main/install_mac.sh | bash
   ```

   זה מוריד את הכלי לתיקייה `AutoTyper` בתיקיית הבית, מתקין את מה שצריך, ויוצר קובץ **Auto Typer.command** שלוחצים עליו פעמיים כדי להפעיל.

3. **הרשאות (פעם אחת):** System Settings ← Privacy & Security ←
   - **Accessibility** ← להוסיף את **Terminal** ולהדליק.
   - **Input Monitoring** ← להוסיף את **Terminal** ולהדליק.

   אם Terminal לא מופיע ברשימה לבחירה: לוחצים **+**, ואז **⌘ + Shift + G**, מדביקים `/System/Applications/Utilities/Terminal.app` ולוחצים Open.
   בדרך כלל macOS פשוט שואל בעצמו בהפעלה הראשונה – לוחצים Allow, סוגרים את האפליקציה ופותחים שוב.

4. להפעלה: Finder ← תיקיית הבית ← `AutoTyper` ← לחיצה כפולה על **Auto Typer.command**.

### Windows

1. להתקין Python מ-<https://www.python.org/downloads/windows/> – **לסמן "Add python.exe to PATH"** במסך הראשון של ההתקנה.
2. בדף הריפו: **Code ← Download ZIP**, לחלץ לתיקייה כלשהי.
3. לחיצה כפולה על **run_windows.bat**. בפעם הראשונה זה מתקין את מה שצריך (דקה), ואז האפליקציה נפתחת.

---

## שימוש

1. מדביקים טקסט/קוד לחלון, או פותחים קובץ, או טוענים קטע שמור.
2. בוחרים מצב (ראו למטה), לוחצים **▶ הקלד**, ובזמן הספירה לאחור עוברים לחלון היעד ולוחצים במקום שבו רוצים שהטקסט יופיע.
3. או: מציבים את הסמן בחלון היעד ולוחצים **F8** (ב-MacBook: **Fn+F8**).

| מקש | פעולה |
|---|---|
| F8 | הקלדה/הדבקה מיידית במקום הסמן |
| F9 | השהיה / המשך |
| Esc | עצירה |
| Ctrl+V (כשמצב Ctrl+V פעיל, Windows בלבד) | הקלדת תוכן הלוח |
| Ctrl+Shift+V (Windows) | הדבקה רגילה |

### מצבי הקלדה

- **הדבקה מהירה** – הכי מהיר. מעתיק ללוח ושולח Ctrl+V / ⌘V.
  **הדבקה בחלקים:** אם שולחן העבודה המרוחק מגביל את גודל ההדבקה (למשל 6,000 תווים), מגדירים בשדה *"הדבקה בחלקים של: ___ תווים"* את המגבלה, והכלי מחלק את הטקסט לבד לחלקים בגבולות שורה, מדביק אותם אחד-אחד ומחכה ביניהם (שדה *"המתנה"*, בשניות, זמן לסנכרון הלוח למחשב המרוחק). בשורת הסטטוס רואים "מדביק חלק 3 מתוך 15". אם חלק מגיע חתוך – להקטין את המספר (ל-5,000); אם חלק מדולג או מוכפל – להגדיל את ההמתנה (ל-3–4).
- **אנושי** – מקליד תו-תו בקצב משתנה עם הפסקות (ושגיאות הקלדה ותיקון, אופציונלי).
- **קבוע** – מקליד תו-תו בקצב קבוע.
- **טורבו** – מקליד תו-תו הכי מהר שאפשר.

להדבקה של קוד לתוך RStudio וכדומה: להדביק לתוך **עורך הסקריפט**, לא לקונסול (הקונסול מריץ כל חלק ברגע שהוא נוחת).

### עוד פיצ'רים

- **שולחן עבודה מרוחק (מקשים פיזיים):** ב-Windows לוחץ על מקשים פיזיים (scancode) עם Shift אמיתי ומגביל ל-40 תווים/שנייה, כדי שהחיבור המרוחק לא יאבד הקשות.
- **מצב קוד:** נותן לעורך (RStudio וכו') להזיח לבד, ומוחק סוגריים שהעורך סגר אוטומטית.
- **עברית בקוד בלי החלפת שפה:** עברית במחרוזות מוקלדת כ-`\uXXXX`, הערות בעברית מושמטות.
- **התחל משורה / המשך אחרי עצירה**, הקלדת קטע מסומן בלבד, חזרות.
- **פתיחת קבצים:** טקסט וקוד בכל קידוד, Word, PowerPoint, Excel, PDF, Jupyter, HTML, RTF.
- **תקן תווים:** מחליף אימוג'י, `±`, מרכאות מסולסלות וכו' בתווים רגילים.
- קטעים שמורים, ערכת נושא כהה/בהירה, חלונית צפה עם התקדמות.

---

## הערות ל-Mac

- מפעילים תמיד דרך **Auto Typer.command** (או `auto_typer_mac.py`), לא ישירות את `auto_typer.py`: הקובץ הזה עוקף קריסה של macOS 26 (Tahoe) ומעלה שהורגת את התוכנית ברגע שמתחילים להקליד.
- מקשי F8/F9 ב-MacBook הם מקשי מדיה: ללחוץ **Fn+F8 / Fn+F9**, או להדליק "Use F1, F2, etc. keys as standard function keys" בהגדרות המקלדת.
- קיצורי Ctrl מתורגמים אוטומטית ל-⌘ (למשל ההדבקה היא ⌘V).
- "מקשים פיזיים" (scancode) ומצב Ctrl+V הם של Windows בלבד; ב-Mac ההקלדה היא רגילה – בדרך כלל עובד מצוין גם ל-Horizon.
- לפני הקלדה (לא הדבקה) לשולחן עבודה מרוחק: לוודא שהמקלדת במחשב המרוחק על אנגלית (ENG).

## קבצים

| קובץ | מה זה |
|---|---|
| `auto_typer.py` | האפליקציה |
| `auto_typer_mac.py` | מפעיל ל-Mac (עוקף את הקריסה ב-macOS 26) |
| `install_mac.sh` | התקנה ל-Mac בפקודה אחת |
| `run_windows.bat` | התקנה + הפעלה ל-Windows בלחיצה כפולה |
| `requirements.txt` | החבילות: customtkinter, pynput, pypdf, openpyxl |

מבוסס על [Auto Typer 3.3](https://gist.github.com/BMW-dev-BMW/5b7224aa0f4d7e01c61e69e8b2d1fa68), עם תמיכה ב-Mac והדבקה בחלקים.

---

## English summary

**Install on Mac:** install Python from python.org if you don't have it, then paste into Terminal:
`curl -fsSL https://raw.githubusercontent.com/yuval-e-code/auto-typer/main/install_mac.sh | bash`
Then grant Terminal the *Accessibility* and *Input Monitoring* permissions (System Settings → Privacy & Security) and double-click `~/AutoTyper/Auto Typer.command`. Always launch through that launcher — it works around a macOS 26 crash in the keyboard library.

**Install on Windows:** install Python from python.org (tick "Add python.exe to PATH"), download this repo as a ZIP, extract, double-click `run_windows.bat`.

**Use:** paste your text, pick a mode, press ▶ and click into the target window during the countdown (or press F8 / Fn+F8 with the cursor already there). F9 pauses, Esc stops.

**Chunked paste:** in *fast paste* mode, set *"paste in chunks of ___ characters"* to your remote desktop's paste limit (e.g. 6000). The text is split at line boundaries and pasted piece by piece, with a configurable wait between pieces for the clipboard to sync to the remote. Paste into a script editor, not a console.

**Mac notes:** F8/F9 on a MacBook keyboard are Fn+F8 / Fn+F9; Ctrl shortcuts map to ⌘ automatically; the scancode "remote desktop" mode and the Ctrl+V-interception mode are Windows-only.

Based on [Auto Typer 3.3](https://gist.github.com/BMW-dev-BMW/5b7224aa0f4d7e01c61e69e8b2d1fa68) with Mac support and chunked paste added.
