# Group 4 Environmental Monitoring Dashboard

This package contains a standalone Dash web app built from the supplied
`Group4_Environmental_Monitoring_Dashboard.ipynb` and `data set.xlsx`.

## Files
- `app.py` — standalone web dashboard
- `data set.xlsx` — source workbook (the app reads the `Group 4 Environment` worksheet)
- `requirements.txt` — Python dependencies
- `render.yaml` — Render deployment configuration

## Deploy to Render
1. Create a GitHub account if you do not already have one.
2. Create a new **public or private** GitHub repository.
3. Upload all four files from this package to the repository root.
4. Sign in to Render and choose **New + → Blueprint** (if using `render.yaml`),
   or **New + → Web Service** and connect your GitHub repository.
5. If creating a Web Service manually, set:
   - Runtime: Python
   - Build command: `pip install -r requirements.txt`
   - Start command: `gunicorn app:server`
6. Choose the Free plan if available, then deploy.
7. When deployment succeeds, open the `onrender.com` URL shown by Render.
8. Test the site and share that URL. Viewers only need a web browser.

## Important
- Keep `data set.xlsx` in the same repository folder as `app.py`.
- Do not upload passwords, API keys, or private information.
- The free service may spin down after inactivity, so the first visit after a quiet
  period may take a little longer to load.
- If you update the dashboard or dataset, commit the changed files to GitHub;
  Render can redeploy from the repository.
