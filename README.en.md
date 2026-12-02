# Excel-CSV-Converter

**English** | [日本語](README.md)

A small, lightweight tool that converts an Excel file to CSV — you pick a file, choose what to do with each column, and download the result. Nothing more, nothing less.

It shares the look and feel of [Excel_Multi-Sheet_Search](https://github.com/Yakushi894/Excel_Multi-Sheet_Search), and is designed to run as a tiny Docker container on a Synology NAS (or anywhere Docker runs). It uses only the Python standard library plus openpyxl, with a fast built-in XML reader for large sheets.

## What it does

1. **Pick an Excel file** (.xlsx / .xlsm) — drag & drop it onto the page. The first row is treated as the header row, and a preview appears immediately. Multi-sheet workbooks are supported.
2. **Choose a treatment per column:**
   | Option | Effect |
   |---|---|
   | Keep | Leave values as they are |
   | Cut | Drop the column from the CSV |
   | Strip spaces | Turn space-only cells into empty cells and trim surrounding spaces (optionally remove *all* spaces inside cells) |
   | Round | Round numbers Excel-style (`ROUND`, half up), e.g. `5.999999…` → `6`. Decimal places are configurable (default 2) |
   | Strip + Round | Both of the above |
   
   Bulk buttons can apply "Strip" to all text columns or "Round" to all numeric columns at once. In the preview, space-only cells are highlighted yellow and suspicious long-decimal numbers in red.
3. **Check the output preview** — the first 10 rows after conversion, before downloading.
4. **Download the CSV** — streamed generation, so even ~160k-row files work without loading everything into memory.

## Other options

- **Rows to delete**: Excel row numbers to omit (e.g. `3,5-7`; the header row cannot be deleted)
- **CSV encoding**: UTF-8 with BOM (default), UTF-8, or Shift_JIS. With Shift_JIS, characters that cannot be encoded are replaced with `?` — and the page now tells you how many were replaced instead of doing it silently
- **Date output format**: `2026-12-02`, `2026/12/02`, with or without time. Date-only cells are output as `YYYY-MM-DD` by default

## Remembered settings

Your per-column choices are remembered automatically, keyed by the header layout and stored by column position (so duplicate or empty headers no longer clash). The Round digits, encoding, date format and space options are remembered together. If you open a file with the same headers again, everything is restored and you can download right away.

Settings are stored in `/data/settings.json` inside the container (written atomically, so a crash or concurrent access cannot wipe them). Uploaded Excel files are kept only temporarily in `/data/uploads/` and are deleted automatically after 1 hour. Uploads are capped at 200 MB.

## Notes

- **No external connections are executed.** ODBC links, formulas and external references are never evaluated — only the values stored in the file at its last save in Excel are read. To get fresh values, open and re-save the file in Excel first.
- String values are never converted to numbers: codes like `00123` keep their leading zeros even in Round columns.
- Numbers are never output in exponential notation (`1e-05` becomes `0.00001`).
- Empty rows in the sheet stay empty rows in the CSV.

## Deployment (Synology)

1. Create a folder, e.g. `/volume1/docker/excel-csv-converter/data`
2. In Container Manager, create a project from this repository's `docker-compose.yml` (image: `yuichi894/excel-csv-converter:latest`). Mounting the data folder to `/data` is optional but recommended — without it, remembered settings are lost when the container is recreated. The status banner at the top of the page tells you whether the mount is present and writable.
3. Start the project and open `http://<NAS-IP>:18090/`

To update, just pull the image again and recreate the project; the data folder (and your remembered settings) survives.

## Local run (development)

```bash
pip install openpyxl
DATA_DIR=./data PORT=8080 python3 app/app.py
```

## License

MIT — see the Japanese [README](README.md) for the full illustrated guide.
