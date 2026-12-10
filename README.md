# Global Farmer Field School Dashboard

An interactive dashboard of Farmer Field School (FFS) activities reported by FAO projects in the PAID database.
It has five tabs: **Overview**, **Trends**, **Comparison**, **Build your own** and **Reports** (with *Ask the data*),
in English, French and Spanish. It runs entirely in the browser: no server code, no database.

## What is in this folder

| Path | What it is |
|---|---|
| `index.html` | The dashboard page |
| `css/styles.css` | Colours, fonts and layout |
| `js/app.js` | Data loading, filters, map, charts, comparison, build-your-own, Ask the data |
| `js/report.js` | Reports: preview, PDF, Word and Excel |
| `js/i18n.js` | All interface text in English, French and Spanish |
| `data/FFS_PAID_Database.xlsx` | The data. The dashboard reads the sheets `FFS_master_2019_2026` and `Lists` |
| `geo/` | Map shapes: countries and admin 1 areas built from the FFS_Admin1 shapefile (other countries from Natural Earth / world-atlas), admin 2 points from FFS_Admin2, land layer, and disputed boundary lines (Natural Earth, public domain) |
| `data/FFS_chatbot_keywords.xlsx` | Keywords and follow-up questions for “Ask the data” (see below) |
| `lib/flags/` | Country flags (flag-icons, MIT licence) |
| `lib/` | Libraries used by the page (SheetJS, Chart.js, Leaflet, jsPDF, docx), stored here so nothing loads from outside |
| `embed-example.html` | How to place the dashboard inside another web page |

## Publish on GitHub Pages

1. Create a repository on GitHub (for example `ffs-dashboard`) and upload **everything in this folder**, keeping the folders.
2. In the repository, open **Settings → Pages**. Under *Build and deployment*, choose **Deploy from a branch**, branch `main`, folder `/ (root)`, and save.
3. After a minute the dashboard is live at `https://<your-account>.github.io/ffs-dashboard/`.

> **The Excel file becomes public.** Anyone can download `data/FFS_PAID_Database.xlsx` from a public GitHub Pages site.
> Before publishing, check that every sheet in it can be shared, or upload a copy that keeps only the sheets `FFS_master_2019_2026` and `Lists`.

## Update the data

Replace `data/FFS_PAID_Database.xlsx` with the new file (same name, same sheet names) and commit.
The dashboard reads it again automatically at the next visit. To use another file name, change `DATA_FILE` near the end of `index.html`.

## Put it on the Global FFS website

Paste this where the dashboard should appear (replace the address with yours):

```html
<iframe id="ffs-dashboard" src="https://<your-account>.github.io/ffs-dashboard/"
        title="Global Farmer Field School Dashboard" style="width:100%;height:1200px;border:0" loading="lazy"></iframe>
<script>
  // grow the frame to the dashboard's height so there is no inner scroll bar
  window.addEventListener('message', function (e) {
    if (e.data && e.data.type === 'ffs-dashboard-height') {
      document.getElementById('ffs-dashboard').style.height = (e.data.height + 20) + 'px';
    }
  });
</script>
```

To open a given tab, add it after `#`, for example `…/ffs-dashboard/#reports`.
If the website team prefers, the folder can also be copied to the website's own server instead of GitHub.

## Try it on your computer

The page must be opened through a small local web server (browsers block reading the Excel when a file is double-clicked).
Run `start_dashboard.bat` (Windows) or `start_dashboard.sh` (Mac or Linux), which opens <http://localhost:8000>. Python 3 is needed.

## How the figures are counted

- **Number of FFS**: the quantity implemented in records whose unit is *FFS*.
- **FFS running**: sum of `quantity_implemented` for records whose `unit_of_measure` is *FFS*.
- **People trained, female trained, male trained**: `n_individuals_trained`, `n_female_trained`, `n_male_trained`, **excluding** Training of Facilitators (ToF) and Training of Master Trainers (ToMT), as in Tableau.
- **Individuals trained by type of activity**: all activities, including ToF and ToMT.
- **Records to check**: a record reporting 1,000 FFS or more in a single row is included by default (as in Tableau). Untick *Include records to check* to leave them out. Change the limit with `FLAG_LIMIT` in `index.html`.
- **FFS target**: `quantity_target_annual` in FFS records; the KPI compares it with the FFS reported in the same records.
- **Maps**: reported admin 1 and admin 2 names are matched to the FAO boundary layers by name. Unmatched areas still count in all totals. Disputed or undetermined boundaries are drawn as a dotted line, and the UN map disclaimer is shown under every map.

## Change the text or add a language

All labels are in `js/i18n.js`. Copy the `en` block, give it a new code (for example `pt`), translate it, and add the language to the two `<select>` lists in `index.html`.


## Teaching “Ask the data” new words

The assistant in the Reports tab is rule-based (no AI service, nothing leaves the browser). It reads `data/FFS_chatbot_keywords.xlsx` every time the page opens:

- **Keywords** sheet: words people may type (separated by `;`) and what they mean: an intent (women, trend, where, donor…), or a country, region, sub-region, activity, sector or donor exactly as named in the database. Names already in the database are recognised automatically; add abbreviations, other spellings and translations.
- **Follow-ups** sheet: the question buttons offered after each kind of answer, in English, French and Spanish.
- The **Read me** sheet explains every column, and the **Lists** sheet gives the allowed values.

Edit the file in Excel, upload it to the `data` folder with the same name, and refresh the page. If the file is missing or damaged, the assistant falls back to a built-in copy of the original list.

The assistant remembers the conversation: after “How many FFS in Pakistan in 2024?” you can ask “and women?”, “what about 2022 to 2025?” or “compare with Bangladesh”. Type “start over” or click *New conversation* to reset.

## Reports

The report follows the filters at the top of the page (years, region, sub-region, country, sector, activity, project, donor, project type). One country gives a country report with a province map; one region or sub-region gives a regional report; otherwise a global report. Any other filters in use are listed under the title. You can add a **header image** (shown at the top) and up to 12 **photos for the annex** (shown at the end with captions). Images stay in the browser.

## Ask the data: history

Each conversation is saved in the browser. *New conversation* starts a fresh one, and *Previous conversations* lists the last 30 so you can reopen or delete them. The history is kept per browser and is not shared with anyone.

The assistant also recognises provinces, districts, project symbols, implementing partners, species and words in project titles straight from the Excel database.
