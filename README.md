# GAA Fixture Generator

## Project Structure
```
gaa-app/
├── frontend/       → GitHub Pages (index.html)
└── backend/        → Railway (Flask API)
```

---

## Backend — Railway

1. Push the `backend/` folder to a GitHub repo (or a subfolder of one)
2. Go to [railway.app](https://railway.app) → New Project → Deploy from GitHub
3. Point Railway at the `backend/` directory
4. Railway auto-detects Python via `requirements.txt` and uses the `Procfile`
5. Once deployed, copy the public URL (e.g. `https://gaa-api-xyz.railway.app`)

**Files:**
- `app.py` — Flask API with `/generate` endpoint
- `requirements.txt` — `flask`, `flask-cors`, `openpyxl`, `gunicorn`
- `Procfile` — `web: gunicorn app:app`

---

## Frontend — GitHub Pages

1. Push the `frontend/` folder to a GitHub repo
2. Go to repo Settings → Pages → Source: `main` branch, `/frontend` folder (or root)
3. Your app will be live at `https://yourusername.github.io/repo-name`

**Then:**
- Open the app in your browser
- Paste your Railway backend URL into the field at the top
- Add/edit competitions, set team names and start dates
- Click **Download Excel**

---

## How it works

- Frontend is a plain HTML file — no build step, no framework
- On "Download Excel", it POSTs competition data as JSON to `/generate` on Railway
- Railway runs Python/openpyxl to build the colour-coded calendar spreadsheet
- The `.xlsx` file is returned and downloaded directly in the browser

---

## Adding competitions

- Click **+ Add Competition** to add a new row (Football, Hurling, U16, etc.)
- Each competition gets its own colour automatically
- Set team names, start date, and number of teams per competition
- Fixtures are fortnightly Wednesdays until 29 Mar 2026, then fortnightly Sundays

---

## Extending

To add **day constraints per team**, update:
- `app.py` → pass `blockedDays` per team into `build_date_map()` and skip blocked dates
- `index.html` → add day-blocker pills per team (like in the chat widget)
