# BenchVerse – Transfer Pricing Documentation (web)

Static website (no backend). All parsing, report generation and Word/PDF export run **in the visitor's browser** – client files are never uploaded anywhere. Master Data, engagements and the audit log are kept in the browser's local storage.

## Deploy on GitHub Pages
1. Create a GitHub repository and push this folder to the `main` branch.
2. Repo → **Settings → Pages → Build and deployment → Source: GitHub Actions**.
3. The workflow in `.github/workflows/deploy.yml` builds and publishes the site. The URL appears in the Actions run: `https://<user>.github.io/<repo>/`.

*Alternative (no Actions):* Settings → Pages → Deploy from a branch → `main` / `/docs` (the built site is already committed in `docs/`).

## Develop
```
npm install
npm run serve      # builds to docs/ and serves http://localhost:8080
```
Source: `src/lib` (report engine, parsers, Word export), `src/renderer` (UI), `src/web/bridge.js` (browser replacement of the desktop bridge), `src/data/defaults.json` (Master Data seed). Run `npm run build` after changes and commit `docs/`.

## Notes
- **Word (.docx):** downloads directly; press F9 in Word to refresh the contents page numbers.
- **PDF:** opens the browser print dialog – choose *Save as PDF* (allow pop-ups). Footer page numbers are included; the contents page in the web PDF lists sections without page numbers (use the Word export or the desktop app for numbered contents).
- Export fonts (default Book Antiqua) must be installed on the viewer's computer.
- Browser storage is per browser and device; use a current Chrome, Edge, Firefox or Safari.
