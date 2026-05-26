# PRP Excel Formatter

Converts flat Production Requirements Planning (PRP) Excel exports into professionally formatted PRP sheets matching the A&K Finishing layout standard.

## How It Works

**Input format:** Flat `.xlsx` where each part has 7 rows (one per demand type: Customer Releases, Job Demand, Net Demand Job, Net Demand, Scheduled, Net, Net without Scheduled). Columns A–U.

**Output format:** Grouped layout with 4 rows per part (Customer Releases, Net Demand, Scheduled, Net), columns A–V with:
- Navy blue header row
- Merged part info cells (A–L) across all 4 rows per part
- Color-coded Net row: **yellow** for positive inventory, **red** for shortages
- Alternating row backgrounds for readability
- Custom title with company name, workcenter, date

## Deploying to Render

### 1. Push to GitHub
Create a new GitHub repository and push all files:
```bash
git init
git add .
git commit -m "Initial commit"
git remote add origin https://github.com/YOUR_USERNAME/prp-formatter.git
git push -u origin main
```

### 2. Create a Render Web Service
1. Go to [render.com](https://render.com) and sign in
2. Click **New** → **Web Service**
3. Connect your GitHub account and select the `prp-formatter` repository
4. Render will auto-detect `render.yaml` and fill in settings

### 3. Manual Settings (if not using render.yaml)
| Field | Value |
|-------|-------|
| **Runtime** | Python 3 |
| **Build Command** | `pip install -r requirements.txt` |
| **Start Command** | `gunicorn app:app --bind 0.0.0.0:$PORT --timeout 120 --workers 2` |
| **Instance Type** | Free (or Starter for faster cold starts) |

### 4. Deploy
Click **Create Web Service**. Render will build and deploy. Your URL will be:
`https://prp-formatter.onrender.com` (or similar)

### 5. Environment Variables (optional)
No required env vars. The app uses `PORT` automatically (provided by Render).

## Local Development

```bash
pip install -r requirements.txt
python app.py
```
Then open `http://localhost:5000`

## File Structure
```
prp-formatter/
├── app.py              # Flask application
├── requirements.txt    # Python dependencies
├── render.yaml         # Render deployment config
├── README.md           # This file
└── templates/
    └── index.html      # Web UI
```

## Notes
- Max file size: 50 MB
- Supports `.xlsx` files with corrupted `numFmtId="undefined"` stylesheets (auto-repaired)
- The **Rework Inventory** column (col I in output) is not present in the input format and defaults to 0
- Free Render instances spin down after 15 min of inactivity; first request after sleep may take ~30 seconds
