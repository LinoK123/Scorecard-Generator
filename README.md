# Kallibr Facility Scorecard Generator

Turns the weekly single-site scorecard Excel file into the branded one-page A4
PDF. Runs 100% in the browser — no server, nothing uploaded, nothing stored
between uses. Closing or refreshing the page resets it.

## How to use (weekly workflow)

1. Open the page (GitHub Pages URL, or just double-click `index.html`).
2. Drag the site's `.xlsx` onto the drop zone (or click it to browse).
   - The file must have the data block in **A1:G87** with the site label in
     **A1** (`SITE: Salisbury` / `SITE: NSW` / `SITE: VIC`).
   - If a multi-site master file is dropped instead, the app detects every
     `SITE:` block in row 1 and asks which one you want.
3. Check the preview. Adjust the **Reporting date** if you're generating a day
   or two late (Period follows the chosen date's month).
4. Click **Print / Save as PDF** and choose "Save as PDF" as the destination.
   The suggested filename is `Kallibr_Scorecard_<Site>_<date>`.
5. **Start over** (or refresh) to do the next site.

## Data rules the app applies

- `-`, `#Text here` and empty cells render as a grey dash — no data is ever
  invented. A section with no rows at all (e.g. no courses under 50%) shows a
  single grey dash.
- The `Open Quotes inactive for >60 days` pipeline bar appears only when that
  row exists in the file.
- Utilisation ring colours: **≥75% green · 60–74% amber · <60% red**.
- Budget gauge: **≥90% green · 80–89% yellow-green · 60–79% amber · <60% red**.
- Column G (internal notes) is ignored.

## Course short names

Ring captions use the short names from `js/courses.js`, generated from
*aXc course codes - with short names.xlsx*. Matching ignores case and extra
whitespace.

**If a course isn't in the dictionary** the report shows its full name and the
app displays a yellow on-screen notice (never printed) listing what was
missing. To add a course, edit `js/courses.js` and add one line inside
`COURSE_SHORT_NAMES` — key must be the UPPERCASE aXc name, single-spaced:

```js
"NEW COURSE NAME - XY LICENCE": "Short Name",
```

## Publishing on GitHub Pages

1. Create a repository and push this folder's contents (`index.html` at the
   repo root).
2. Repo **Settings → Pages → Source: Deploy from a branch**, branch `main`,
   folder `/ (root)`.
3. The app is live at `https://<user>.github.io/<repo>/` a minute later.

> Note: if the repo is public, so is the page (the app itself contains no
> business data — only course names and the logo). Data only ever exists in
> the browser of the person using it.

## Files

| File | Purpose |
|---|---|
| `index.html` | App shell |
| `css/app.css` | Screen UI + the locked report format + print rules |
| `js/app.js` | Excel parsing, report rendering, print |
| `js/courses.js` | Course → short-name dictionary (edit to add courses) |
| `js/logo.js` | Kallibr logo embedded as base64 |
| `js/xlsx.full.min.js` | SheetJS library (reads .xlsx in the browser) |

## Dev note

`index.html?autoload=<same-origin-file.xlsx>&site=<0-based-index>` auto-loads a
workbook when served over HTTP — used for automated testing, harmless otherwise.
