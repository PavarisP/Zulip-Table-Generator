# Zulip Table Generator

A lightweight browser-based utility for turning tabular data into Zulip-ready Markdown tables.

**Live app:** https://pavarisp.github.io/Zulip-Table-Generator/

## What it does

This project converts spreadsheet-style data into the table syntax Zulip expects, so you can paste the result directly into a conversation or message.

It supports two workflows:

- Upload a `.csv` or `.xlsx` file locally in the browser
- Build a table manually in an editable grid

After conversion, the app shows a live preview and generates copyable Markdown output.

## Highlights

- Runs entirely client-side in the browser
- No backend or server-side processing
- Works with CSV and Excel workbook files
- Supports selecting different delimiters for CSV input
- Allows choosing which sheets to convert from an `.xlsx` workbook
- Provides a copy-to-clipboard action for the generated Markdown

## How to use

1. Open the app in your browser.
2. Either upload a supported file or switch to the manual build mode.
3. Choose the desired table options.
4. Review the generated preview.
5. Copy the Markdown output into Zulip.

## Project structure

```
index.html          markup only — links the stylesheets, loads the scripts
css/base.css        page shell: header, footer, reset, inline-SVG icon sizing
css/csv-zulip.css   converter styles and the light/dark colour palette
js/theme.js         light/dark toggle, remembered in localStorage
js/util/xlsx.js     .xlsx workbook reader (no third-party libraries)
js/csv-zulip.js     the converter: parsing, preview, and Markdown output
```

Plain HTML, CSS, and JavaScript — no framework, no bundler, no dependencies. `js/util/xlsx.js` must load before `js/csv-zulip.js`, which is why the scripts are ordered as they are at the bottom of `index.html`.

## Running it locally

Clone the repository and open `index.html` in a browser — the scripts are classic (non-module) scripts, so it works straight from the filesystem with no server. If you prefer to serve it, any static server will do:

```bash
python -m http.server 8000
```

Then visit `http://localhost:8000`.

## Browser support

Reading `.xlsx` files relies on the browser's built-in `DecompressionStream` API (Chrome, Edge, Safari 16.4+, and Firefox 113+). CSV input and the manual grid work everywhere.

## License

This project is licensed under the MIT License. See [LICENSE](LICENSE) for details.
