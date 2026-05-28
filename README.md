# Shipping Invoice Updater — Web App

A browser-based tool for processing FedEx and UPS invoices and updating
the master Shipping Charges Excel file. No Python installation needed for users.

## Files

| File | Purpose |
|------|---------|
| `app.py` | Flask web server |
| `process_invoices.py` | Invoice processing engine |
| `requirements.txt` | Python dependencies |
| `render.yaml` | Render.com deployment config |

---

## Deploy to Render.com (Free) — One Time Setup

### Step 1 — Create GitHub Account
1. Go to **github.com** and sign up (free)
2. Click **New Repository**
3. Name it `shipping-invoice-updater`
4. Click **Create repository**

### Step 2 — Upload Files to GitHub
1. In your new repository, click **uploading an existing file**
2. Drag ALL files from this folder into the upload area:
   - `app.py`
   - `process_invoices.py`
   - `requirements.txt`
   - `render.yaml`
3. Click **Commit changes**

### Step 3 — Deploy on Render.com
1. Go to **render.com** and sign up (free)
2. Click **New** → **Web Service**
3. Connect your GitHub account
4. Select the `shipping-invoice-updater` repository
5. Render auto-detects settings from `render.yaml`
6. Click **Create Web Service**
7. Wait ~3 minutes for deployment

### Step 4 — Get Your URL
After deployment you will get a URL like:
```
https://shipping-invoice-updater.onrender.com
```

**Share this URL with your team — that's all they need!**

---

## How Your Team Uses It

1. Open the URL in any browser
2. Upload the master Excel file (`Shipping_Charges_Apr_2026.xlsx`)
3. Upload all invoice files (FedEx PDFs, UPS PDFs, UPS Ann XLSXs)
4. Click **Process Invoices**
5. Download the updated Excel
6. Replace the old Excel with the downloaded file

---

## Notes

- **Free tier**: Render free plan sleeps after 15 minutes of inactivity.
  First request after sleep takes ~30 seconds to wake up — normal.
- **Upgrade**: Render paid plan ($7/month) keeps it always awake.
- **Security**: Files are processed in memory and deleted immediately.
  Nothing is stored on the server.
- **Timeout**: Large batches (50+ files) may take 2-3 minutes — this is normal.

---

## Updating the App

If you need to update the processing logic:
1. Replace `process_invoices.py` in GitHub
2. Render automatically redeploys within 2 minutes
