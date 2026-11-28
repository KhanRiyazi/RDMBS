# Rizwan Ali · Trainer Workspace (KhanRiyazi)

Single page application (plain HTML, CSS, vanilla JS) that shows my GitHub projects, STEM work, blogs, videos, Kaggle work and daily learning.
**The Google Sheet is the database.** Apps Script is the backend. A Colab notebook analyzes the data.

Website: https://khanriyazi.in · GitHub: https://github.com/KhanRiyazi · LinkedIn: https://www.linkedin.com/in/rizwan-ali-389660156/ · Kaggle: https://www.kaggle.com/affiliatemath · X: https://x.com/RizwanA96852028

## Folders
| Path | Purpose |
|---|---|
| `index.html` | The website (single page app) |
| `apps-script/Code.gs`, `Editor.html` | Backend: tables, CRUD, GitHub sync, dashboard, web API |
| `colab/Portfolio_Analytics.ipynb` | Learn → Practice → Analyze → Decide in Python |
| `.github/workflows/pages.yml` | CI/CD: check and deploy to GitHub Pages |
| `assets/`, `resume/` | Your images and resume PDF |

## 1. Create the Google Sheet database
1. Create a new Google Sheet named **Portfolio RDBMS**.
2. **Extensions → Apps Script**. Replace `Code.gs` with `apps-script/Code.gs`. Add an HTML file named `Editor` and paste `apps-script/Editor.html`.
3. In `Code.gs`, check `GITHUB_USER`. Save, reload the Sheet, then use the new **Portfolio** menu: **First-time setup**.
4. **Project Settings → Script Properties**: add `GH_TOKEN` (GitHub token with read-only access to public data) and `API_KEY` (any long secret you invent).
5. **Portfolio → Sync from GitHub**, then **Install daily sync**.

### Tables (sheets)
`Projects` (repo URL, live URL, screenshot URL, metadata, category Project/STEM, status) · `Learning` (date, topic, official URL, hours, status, project_id) · `Blogs` · `Videos` · `Kaggle`.
`project_id` is a foreign key to `Projects.id`. Deleting a project clears it in the other tables.

### Editing (CRUD)
- **Portfolio → Open editor**: create, update (rename) and delete records in a form. Rows are validated (URLs, dropdowns, numbers).
- Or edit cells directly. Paste a screenshot URL (or a Google Drive share link) into `screenshot_url`; `screenshot_preview` shows it in the sheet.
- `display_name` is your own name for a project; `name` is the GitHub repository name. Set `status = Hidden` to hide a row from the website.

## 2. Connect the website
1. Apps Script: **Deploy → New deployment → Web app**. Execute as **Me**, access **Anyone**. Copy the web app URL.
2. In `index.html` set `APPS_SCRIPT_URL` (web app URL) and `SHEET_URL` (your Sheet link, used by the Google Sheet button).
3. Commit and push. GitHub Actions deploys it.

Write access through the web API needs the `API_KEY`. Anyone can read the public data (notes are never exposed).

## 3. Analyze in Google Colab
Open `colab/Portfolio_Analytics.ipynb` in Colab, set `SHEET_NAME`, run all cells. It writes a **Decisions** sheet with next actions.

## Deploy to GitHub Pages
Settings → Pages → Source: **GitHub Actions**. For khanriyazi.in add the custom domain and the DNS records GitHub shows.
