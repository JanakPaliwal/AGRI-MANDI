# Deploying this dashboard on GitHub Pages

This `web/` folder is a fully static copy of the dashboard (no Flask/Python
needed to view it) — it fetches `forecast_data.json` with JavaScript instead
of Jinja server-side rendering.

1. Push this whole repo (or at least the `web/` folder) to GitHub.
2. Repo Settings -> Pages -> Source: deploy from branch, folder `/ (root)`
   (or `/web` if your Pages setting supports a subfolder — GitHub Pages
   only serves `/` or `/docs`, so simplest is to set the **root** of the
   `gh-pages` branch, or a separate repo, to the contents of this `web/`
   folder).
3. Your page will be at `https://<username>.github.io/<repo>/index.html`
   (matches the link already in the report: `.../ML-PROJECT2/web/index.html`
   if you keep this folder at `web/` inside the repo and serve from root).

To refresh the numbers after rerunning `ml_pipeline.py`, just re-copy the
updated `forecasting_results.json` over `web/forecast_data.json` and push —
no other change is needed, the page reads it at load time.
