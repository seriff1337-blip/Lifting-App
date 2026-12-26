# The two server pieces

The app itself is a static page — it needs no server. These two small things
exist only because a browser cannot talk to Google Sheets directly.

| | `worker.js` | `sheet-writer.gs` |
|---|---|---|
| What it does | reads the sheet | writes to the sheet |
| Runs on | Cloudflare Workers | Google Apps Script |
| Needs access to the sheet? | no — link sharing is enough | **yes, Editor** |
| How many are needed | one, shared by everyone | one per coach (or per athlete) |

## worker.js — the read relay

Google's `.xlsx` export works for any sheet shared *Anyone with the link →
Viewer*, but it sends no CORS header, so page JavaScript is not allowed to read
the response. The worker fetches it server-side and passes the bytes through
with a header the browser accepts. It is a pipe: it holds no secrets, stores
nothing, and can only ever build one URL shape, so it cannot be used as an open
proxy for anything else.

One deployment serves everybody. The address is already built into the app.

## sheet-writer.gs — the write path

There is no anonymous way to write to a Google Sheet. A link share grants
reading only. So writing runs as an account that actually holds Editor rights,
which is what an Apps Script web app deployed **Execute as: me** gives you.

Two ways to run it, set by which block you fill in at the top of the file.

### One athlete

Fill in `SHEET_ID` and `TOKEN`, leave `CLIENTS` empty. The writer touches that
one spreadsheet and nothing else. You deploy it yourself, so you need Editor
access to your own sheet.

### A coach with several athletes

Leave `SHEET_ID` and `TOKEN` blank. Fill in `CLIENTS` instead — one line per
athlete:

```js
var CLIENTS = {
  '1AbCdEf...ZigaSheetId': 'sbs-a-long-random-string-for-ziga',
  '1XyZ123...AnnaSheetId': 'sbs-a-different-random-string-for-anna',
};
```

Deploy once. Every athlete gets the **same** `/exec` address but their **own**
token. A token only unlocks the sheet on its own line, so one athlete cannot
write into another's sheet even if they learn the id — and if a token leaks,
you change that one line and leave everyone else alone.

The deploying account needs Editor access to every sheet listed, which for a
coach is usually automatic since the coach made them.

Adding an athlete later: add a line, then **Deploy → Manage deployments →
edit (pencil) → Version: New version → Deploy**. The `/exec` address does not
change, so nobody else has to do anything.

## Deploying the writer

1. **script.google.com** → New project. Paste `sheet-writer.gs` in, replacing
   everything.
2. Fill in one of the two blocks above. A sheet id is the long string in the
   sheet's URL between `/d/` and `/edit`.
3. **Deploy → New deployment → Web app.**
   - Execute as: **Me**
   - Who has access: **Anyone** — *not* "Anyone with a Google account". Phones
     call this without signing in, so that option fails every time.
4. Approve the "Google hasn't verified this app" warning: **Advanced → Go to …
   (unsafe) → Allow**. Normal for a script you wrote yourself.
5. Copy the **`/exec`** URL, not `/dev`.

Paste that URL into a browser to check it: you should get
`{"ok":true,...,"ready":true}`. `mode` tells you which block it picked up and
`sheets` how many are configured. It never reveals ids or tokens.

**If you edit the script, saving is not enough.** The live `/exec` keeps serving
the old code until you deploy a new version.

## What the writer will not do

- It only opens a sheet named in its own configuration.
- It writes single cells named by row and column, nothing else — no inserting,
  no deleting, no formatting.
- It refuses to overwrite any cell that currently holds a formula, so the
  volume and percentage columns survive even a malformed request.
- It takes a script lock, so two pushes cannot interleave.

## What to be careful about

"Who has access: Anyone" means anyone holding the URL *and* a valid token can
write to the matching sheet. The app asks each athlete to type their token in on
the phone so it never has to live in the source — keep it out of the repo, out
of screenshots, out of group chats. If one leaks, change that line and redeploy.

If a coach is editing the sheet at the moment an athlete pushes, last write
wins. The lock serialises; it does not merge.
