# feedback_vis

Frontend web app to visualize instructor feedback from uploaded Excel response files.

## Features
- Upload one or more `.xlsx` feedback files directly in the UI
- Parses rating questions and normalizes mixed formats such as `6` and `7 (Strongly Agree)`
- Filters by term, course, and group
- Shows KPI cards, question average chart, and course trend chart
- Extracts top recurring words from positive and improvement comments
- Displays recent comments with context

## Run
1. From project root, start a local static server:
	- `python3 -m http.server 8000`
2. Open `http://localhost:8000` in your browser.
3. Use the upload control at the top of the page to select `.xlsx` files.
4. Click `Load Uploaded Files`.

## Data Source
- The dashboard visualizes only the files you upload in the current browser session.
- No backend is required.

## Notes
- Browser security may block local script/module behavior in some environments, so using a local server is recommended.
- This app uses CDN dependencies (`xlsx` and `chart.js`) so internet access is needed on first load.