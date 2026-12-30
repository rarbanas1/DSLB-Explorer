# DSLB explorer

Interactive companion to the paper *Could a Debt Incurrence Covenant Have Stopped the Euro Crisis?*
Pick one or several euro-area countries, change the DSLB (debt-sustainability-linked bond) settings, and see what the step-up would have charged and how much of the squeezable budget it would have used. Countries appear side by side.

**It is a what-if tool, not a forecast and not investment advice.**

Two coupon grids are built into the same workbook. **v8** is the paper's grid and the default. **v9** is the revised grid from post 5 (smooth slopes instead of cliffs, a credit charge that keeps rising above the old ceiling). Use the "Which grid?" switch in the sidebar. v9's slopes were chosen after the crisis, so it is a design fix, not evidence.

## How it works

- `data/model.xlsx` is the paper's Excel workbook. It is the only source of the calculations.
- The page loads it in your browser, recalculates it with HyperFormula, and draws charts with Chart.js.
- Your changes are never written to the workbook. "Download my results (Excel)" makes a separate temporary file with your settings and results.
- Nothing is sent to a server. "Copy link with my settings" stores your choices in the URL.

## Run it

Online: publish with GitHub Pages (Settings > Pages > deploy from the `main` branch, root folder). `.nojekyll` is included.

Locally (browsers block loading the workbook from `file://`):

    python3 -m http.server 8000      # then open http://localhost:8000

Or open `dist/dslb-explorer-standalone.html` directly. It has everything inlined and works offline.

## Update the model

Replace `data/model.xlsx` with a new version of the workbook (keep the Control, Country View, Engine and Pools sheets and cell positions), then:

    npm install
    npm test            # re-checks the engine against the workbook's saved runs
    npm run build       # rebuilds the standalone file

The test recalculates 66 parameter sets across 10 countries (5,280 checks) against the v8 results saved in the workbook, and checks v9 against an independent build of the revised grid (150 country-years) and against the workbook's own saved v9 sheet. At release: 0 mismatches.

## Licences

- This project: GNU GPL v3 (see `LICENSE`).
- HyperFormula 3.5.0: dual-licensed; used here under GPL-3.0. Do not upgrade to 4.x, which is proprietary.
- SheetJS CE 0.18.5: Apache-2.0. Chart.js: MIT.
- See `THIRD_PARTY_NOTICES.md`.

## Data

Debt, revenue and spending: Eurostat. Sovereign spreads: ECB. Credit gap: BIS. Full sources are in Appendix B of the paper and the workbook's README sheet.
