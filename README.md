# Lillian's 9th Birthday Pool Party

A one-off invitation/info site for Lillian's 9th birthday pool party.

## How it's built

- `index.html` — the whole page
- Party details sync to a Google Sheet via a Google Apps Script web app (likely RSVP tracking)
- Hosted on GitHub Pages at `https://danspengeman-creator.github.io/lillian-birthday/`

## Making changes

Edit `index.html` and push to `main` for content changes. Changes to RSVP/data syncing require updating the Apps Script project and then updating the `SCRIPT_URL` constant in `index.html` to match the new deployment.
