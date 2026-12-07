# Multi-temperature structures in the PDB

A dashboard and spreadsheet showing how few PDB structural datasets were collected at
two or more temperatures between −20 °C and 121 °C. Crystallography uses the data-collection
temperature; cryo-EM uses the temperature at which grids were vitrified (chamber temperature).

```
scripts/build_data.py         queries the RCSB PDB, writes docs/data.js and docs/multitemp_pdb.xlsx
docs/index.html               the dashboard (static HTML, no build step)
docs/data.js                  generated data
docs/multitemp_pdb.xlsx       generated spreadsheet
.github/workflows/update-data.yml   weekly automatic refresh
```

## Refresh the data locally

```
pip install -r requirements.txt
python scripts/build_data.py
```

The definition (temperature window, minimum span, unit-cell tolerance, ligand additive list) is set
at the top of `scripts/build_data.py`. A full run fetches ~26,000 entries and takes a few minutes; set
`PDB_CACHE=/some/path/prefix` to reuse downloaded metadata between local runs while experimenting.

## Publish on GitHub Pages

### 1. Create the repository
1. Sign in at github.com (a free account is fine) and click **New repository**.
2. Name it, e.g. `multitemp-pdb`, set it to **Public**, leave "Add a README" unticked, click **Create repository**.

### 2. Upload this folder
Use GitHub Desktop or the command line. Do not use drag-and-drop on github.com: macOS hides the
`.github` folder, so the weekly-update workflow would be left behind.

**GitHub Desktop** (no command line): install from desktop.github.com and sign in. Choose
**File → Add Local Repository**, pick this folder, accept "create a repository", then
**Publish repository** (untick "Keep this code private").

**Command line** (in this folder):

```
git init -b main
git add .
git commit -m "Multi-temperature PDB dashboard"
git remote add origin https://github.com/<your-username>/multitemp-pdb.git
git push -u origin main
```

### 3. Turn on GitHub Pages
In the repository: **Settings → Pages → Build and deployment → Source: Deploy from a branch**,
branch `main`, folder **`/docs`** → **Save**. After 1-2 minutes the dashboard is live at
`https://<your-username>.github.io/multitemp-pdb/`.

### 4. Turn on the weekly refresh
1. **Settings → Actions → General → Workflow permissions → Read and write permissions** → **Save**.
2. **Actions** tab → enable workflows if asked → **Update PDB data** → **Run workflow**. It takes about
   3 minutes; afterwards it runs every Monday and commits fresh `data.js`/spreadsheet, and Pages republishes.

## Embed in Google Sites

1. Open your site in Google Sites and go to the page you want (or **Pages → +** for a new one).
2. **Insert → Embed → By URL**, paste the GitHub Pages URL, choose **Whole page**, click **Insert**.
3. Drag the frame's handles to full width and make it tall (about 1,000 px or more); the dashboard
   scrolls inside the frame.
4. Add two **Buttons** (Insert → Button) above or below the frame:
   - "Open full-screen dashboard" → `https://<your-username>.github.io/multitemp-pdb/`
   - "Download the data (Excel)" → `https://<your-username>.github.io/multitemp-pdb/multitemp_pdb.xlsx`
   Embedded frames on Google Sites can block downloads, so the button is the reliable way to get
   the spreadsheet.
5. Click **Publish**.

Because the frame shows the live GitHub Pages site, weekly refreshes appear on Google Sites
automatically; you never need to edit the Google Site again.

## Changing the analysis later
Edit the parameters at the top of `scripts/build_data.py` (or `docs/index.html` for the page),
commit and push. Run the **Update PDB data** workflow to rebuild the data immediately.
