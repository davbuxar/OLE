# Online Exam App (GitHub Pages + Google Sheets)

## 1. Backend (Google Sheet)
1. Create a new Google Sheet → **Extensions → Apps Script**. Paste `Code.gs`. Change `ADMIN_KEY`.
2. Select function `setup` → **Run** (authorise). This creates the sheets **Students, Questions, Results** with sample data.
3. **Deploy → New deployment → Web app** → Execute as: *Me*, Access: *Anyone* → copy the Web App URL.
   (Re-deploy as a *new version* after any code change.)

## 2. Frontend (GitHub)
1. Open `index.html`, set `API` (Web App URL) and `WA` (WhatsApp number with country code, no +).
2. Push `index.html` + `sample_questions.csv` to a GitHub repo → **Settings → Pages → Deploy from branch (main /root)**.
3. Open `https://<user>.github.io/<repo>/`.

## 3. Questions
Admin link (login screen) → enter admin key → upload CSV. Columns:
`Class, Subject, Chapter, Question, OptionA, OptionB, OptionC, OptionD, Answer(A-D)`. Use `sample_questions.csv` as template.

## Notes
- Correct answers never reach the browser; grading is done in Apps Script.
- Negative marking = -0.25 per wrong answer (`NEG` in Code.gs). Certificate unlocks at ≥75%.
- Browsers cannot truly block minimise/tab-switch. The app forces full screen, detects leaving it or switching tabs, warns, and auto-submits on the 3rd violation. iPhone Safari has no Fullscreen API: use *Add to Home Screen* for full-screen launch.
