# UW-Stout XR Lab – Experience Finder

A search page that helps faculty find VR/XR experiences that fit their department, courses, degree programs and research interests.

**Live site:** `https://<your-github-username>.github.io/<repository-name>/` (replace with your GitHub username and repository name)

## What's in this repository

| File | Purpose |
|---|---|
| `index.html` | The website itself. It's self-contained, with all the data inside, so this is the only file GitHub Pages needs. |
| `build_finder.py` | Rebuilds `index.html` from the spreadsheet *UW-Stout VR Program to Degree & Course Map.xlsx*. |
| `finder_template.html` | The page design and behavior. `build_finder.py` fills it with the spreadsheet data. |

The spreadsheet itself isn't stored here.

## Updating the site after the spreadsheet changes

1. Put `build_finder.py` and `finder_template.html` in the same folder as the spreadsheet, or pass the spreadsheet's path as shown below.
2. Run:
   ```
   py build_finder.py
   ```
   or
   ```
   py build_finder.py "C:\path\to\UW-Stout VR Program to Degree & Course Map.xlsx"
   ```
   The script needs the `openpyxl` package. Install it once with `py -m pip install openpyxl`.
3. On GitHub, open the repository, choose **Add file → Upload files**, upload the new `index.html` and commit. The site updates within a minute or two.

## Settings

The settings are near the top of `build_finder.py`:
- `LAB_EMAIL`: the address that the "Email list to the XR Lab" button sends to.
- `LAB_NAME`: the name shown in the page footer.
- `SUBJECTS`: maps course prefixes to readable subject names (for example, `RC` → Risk Control & Safety).
