# RandomToolsINeeded

Small, standalone tools I built because I needed them. Each tool lives in its own folder with its own README.

## Tools

| Folder | What it does |
|---|---|
| [`pptx-converter/`](pptx-converter) | Portable, offline, Windows-only batch converter: PPTX to PDF (slides, handouts, notes pages) and to JPEG/PNG image folders. Bundles LibreOffice (no PowerPoint needed), has a GUI and a CLI, handles Vietnamese text and fonts, and includes a verifier (fonts, diacritics, layout, visual diff vs a PowerPoint PDF) that writes an HTML report. |

The repo contains source only. Large binaries (the LibreOffice engine, build output, fonts) are not in git; see each tool's `README-dev.txt` for how to recreate them.

## License

GNU Affero General Public License v3.0 (see [`LICENSE`](LICENSE)). The pptx-converter uses PyMuPDF (AGPL-3.0) and
bundles LibreOffice (MPL 2.0) when built; third-party components keep their own licences.
