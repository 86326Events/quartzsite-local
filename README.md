# Quartzsite Local

Community news, events, camping and directory site for Quartzsite, Arizona.

- Served with GitHub Pages: Settings > Pages > Deploy from a branch > main > /(root).
- `.github/workflows/update.yml` refreshes news, weather, alerts and places every 3 hours and builds a newsletter issue each morning.
- `data/manual-events.json` holds hand-added events. `data/curated-places.json` holds hand-added places. Edit those, not `events.json` or `places.json`, which are rebuilt.
- `config/sources.json` lists the news sources.
- Submissions arrive as GitHub issues. Add the label `approved` to publish one.
- `season-theme.js` changes the look with the seasons and holidays by itself.
- To send the newsletter, add a `BUTTONDOWN_API_KEY` secret, set the `AUTO_SEND` variable to `true`, and put the Buttondown username in `site.json`. Until then issues are only saved to the archive.
