# AI-Driven k-space Sampling — ISMRM 2026

Invited talk by **Chaithya G R** (NeuroSpin, CEA Paris-Saclay · MIND, Inria) at the ISMRM & ISMRT 2026 Annual Meeting, Cape Town.

The slides are a faithful web version of the original PowerPoint (`downloads/`):
text is real text, pictures are the original images, videos play, and each click
reveals the next items in place, as in the talk. Speaker notes are not published.

- `talk.qmd`, `talk.css` — the slides (Quarto reveal.js, 1280×720).
- `assets/img/` — pictures from the deck; `assets/media/` — videos;
  `assets/layers/` — vector drawings (shapes, arrows, equations), one SVG per animation step;
  `assets/bg/` — slide backgrounds (CEA template); `assets/fonts/` — Carlito (metric-compatible with Calibri)
  and STIX Two Math (OFL). Equations are real MathML converted from the PowerPoint's own math (`tools/omml.py`).
- `tools/pptx2reveal.py` + `tools/gen_qmd.py` — regenerate everything from the PowerPoint
  (needs LibreOffice ≥ 26 — older versions misdraw rotated connectors — and poppler):
  `python3 tools/pptx2reveal.py downloads/*.pptx out && python3 tools/gen_qmd.py out` (add `--notes` to include speaker notes)
- `site/index.html` — landing page.

## Build locally

```bash
quarto preview talk.qmd                          # live preview (no password)
DECK_PASSWORD=test bash scripts/build_site.sh    # full password-protected site in _site/
```

## Publishing

GitHub Actions (`.github/workflows/publish.yml`) builds and deploys to GitHub Pages on every push to
`main`. The pages are encrypted with the repository secret `DECK_PASSWORD`.
First-time setup: `bash publish.sh`. To change the password: `bash scripts/change_password.sh`.

Site: https://chaithyagr.github.io/ismrm26-ai-kspace-sampling/
