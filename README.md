# MM-AI — Excel Analysis Assistant

MM-AI is a browser-based Excel analysis tool. It reads Excel/CSV files locally in the browser. The current analysis engine uses deterministic data-processing code; it does not call an external AI API and does not upload workbook contents to a server.

## GitHub Pages — Deploy from a branch

This repository is configured to publish the built website to the `gh-pages` branch.

1. Upload the project source files to the `main` branch. Keep `package.json`, `package-lock.json`, `index.html`, `src/`, `assets/`, `vite.config.js`, and `.github/` at the repository root.
2. Open **Settings → Pages**.
3. Under **Build and deployment**, choose **Deploy from a branch**.
4. Choose branch **gh-pages** and folder **/(root)**, then click **Save**.
5. Open the **Actions** tab and wait for **Build and publish MM-AI to gh-pages** to finish successfully. It runs automatically after each push to `main`.
6. Refresh the Pages URL after the workflow completes.

The workflow builds the Vite project and copies only the generated static website to `gh-pages`. GitHub Pages serves that branch; it does not serve the React source files directly.

## Important

- Do not upload the contents of `dist/` to `main` manually. The workflow creates/updates `gh-pages`.
- Do not select `main` in the Pages branch setting. Select `gh-pages` / `/(root)`.
- `vite.config.js` uses `base: './'` so built asset paths are relative and work under a GitHub Pages project URL.
- No API key, external AI service, backend server, or model training is required for this version.
- This is a specialized Excel analysis engine, not a general-purpose language model. It handles supported question patterns and calculates directly from workbook data.

## Local development

```bash
npm ci
npm run dev
```
