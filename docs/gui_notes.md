
## Update 15 Dec 2026
- New look (warm neutral palette, Nunito, rounded cards, toggles, score ring, skill chips).
- HiDPI: sizes go through `px()`, row heights and column widths come from the real font, every page
  scrolls when it does not fit. Test with `CVPILOT_TK_SCALING=2.0 python app.py`.
- Blind mode hides name, email, phone and file name, and rewrites AI comments to "the candidate".
- Results fall back to the name in the file name (shown with *), Excel and report get `batch_month`.

## Final polish (15 Dec 2026)
- Nunito is bundled in `fonts/` and loaded at start-up for this app only (macOS CoreText, Windows GDI,
  Linux fontconfig) – the layout looks the same on every laptop, nothing to install.
- Results: status legend + mix bar, sort arrows, columns that always fit (no horizontal scrolling),
  score explanation ("Weights … = 35.4 points"), right-click menu (open CV, copy name/email/phone),
  ⌘F search, Esc clears filters, empty states with a next step.
- Letters & Report: reads the reviewed Excel live – how many HR decisions are filled, how many letters
  will be written – and warns if the file was exported in blind mode.
- Every workflow page has "Next: … →"; Settings lists the keyboard shortcuts; app icon in `assets/`.
- GUI smoke test (opens a window): `CVPILOT_GUI_TEST=1 python -m pytest tests/test_gui_smoke.py`
