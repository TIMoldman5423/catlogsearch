# Wine Auction Search — hosted version

A small server that puts the catalogue search page behind a login.

## What it does
- Invitation-only sign-in (you create each person; they set their own password from a one-time link).
- Shows a short terms page on first use (and again if you change TERMS_VERSION in server.js).
- Serves the page. Updating the app for everyone = replace `app/index.html` and push.
- Counts catalogue loads per person (auction code and lot count only).
- Admin page at `/admin`: invite, disable/enable, new link, recent activity.

## What it never does
It never receives, stores or serves a catalogue or any lot data. The PDF is read inside the user's browser and stays there. Keep it that way: it is what shows you are not redistributing the auction house's content.

## Deploy on Railway
1. Put this folder in a new GitHub repo.
2. Railway: New Project > Deploy from GitHub repo. Add a Postgres database to the same project.
3. On the app service, Variables:
   - `DATABASE_URL` = reference to the Postgres service's `DATABASE_URL`
   - `SESSION_SECRET` = a long random string
   - `ADMIN_EMAIL` and `ADMIN_PASSWORD` (10+ characters) — creates your admin account on first start
   - `NODE_ENV` = `production`
   - `PUBLIC_URL` = the app's https address (used in invitation links)
   - `APP_NAME` (optional) = a neutral name, no auction-house branding
4. Settings > Networking > Generate Domain. Open it, sign in, accept the terms, then use /admin.
5. After the first start you can remove `ADMIN_PASSWORD` from the variables.

## Updating the app
Replace `app/index.html` with the new file, commit, push. Railway redeploys.

## Tests
`npm install && npm test` (uses an in-memory database).

## Before charging anyone
The terms text in `server.js` is a plain-English draft, not legal advice. Get it checked by a lawyer, and get advice on whether a paid tool built around another company's catalogues needs their agreement.
