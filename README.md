# Quartzsite Local

Community news, events, camping and directory site for Quartzsite, Arizona.

- Served with GitHub Pages: Settings > Pages > Deploy from a branch > main > /(root).
- `.github/workflows/update.yml` refreshes news, weather, alerts and places every 3 hours and builds a newsletter issue each morning.
- `data/manual-events.json` holds hand-added events. `data/curated-places.json` holds hand-added places. Edit those, not `events.json` or `places.json`, which are rebuilt.
- `config/sources.json` lists the news sources.
- Submissions arrive as GitHub issues. Add the label `approved` to publish one.
- `season-theme.js` changes the look with the seasons and holidays by itself.
- The weekly newsletter for all four town sites is `newsletter/newsletter.gs`, a Google Apps Script. `newsletter_url` in `site.json` holds its web app address. Signups stay closed while that is empty.
