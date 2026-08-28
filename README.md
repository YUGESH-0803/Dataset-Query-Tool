# Query Console

Upload a CSV/Excel file, ask questions in plain English, get back a query and its result.

## Local dev

```bash
npm install
npm run dev
```

The frontend calls `/api/query`, a serverless function that talks to the Anthropic API.
Locally that route only works if you also run it through `vercel dev` (see below) or a
similar local functions runner — plain `vite dev` won't serve `/api`.

## Deploy for free (Vercel)

1. Push this folder to a new GitHub repo (make sure `src/`, `api/` stay as real subfolders — see note below).
2. Get a free API key from https://aistudio.google.com/apikey (Google AI Studio — no credit card required for the free tier).
3. Go to https://vercel.com, sign up free, click **Add New → Project**, and import your repo.
4. Vercel auto-detects Vite. Before deploying, open **Environment Variables** and add:
   - `GOOGLE_API_KEY` = your key from step 2
   - (optional) `GOOGLE_MODEL` if you want a model other than the default `gemini-2.0-flash`
5. Click **Deploy**. Vercel builds the frontend and turns `api/query.js` into a serverless
   function automatically — no extra config needed.
6. Open the live URL it gives you.

Vercel's free (Hobby) tier covers this comfortably: static hosting + serverless functions
with generous monthly limits, no credit card required.

> **Uploading via GitHub's web UI?** Drag-and-drop "Add file" uploads don't always preserve
> folder structure. Confirm `src/App.jsx`, `src/main.jsx`, and `api/query.js` actually show
> up nested under `src/` and `api/` in the repo's file list — not flattened at the root —
> or the Vite build will fail to resolve `/src/main.jsx`.

## Deploy for free (Netlify — alternative)

1. Push to GitHub, then **Add new site → Import an existing project** on https://netlify.com.
2. Build command: `npm run build`, publish directory: `dist`.
3. Move `api/query.js` into `netlify/functions/query.js` and change the frontend fetch URL
   in `src/App.jsx` from `/api/query` to `/.netlify/functions/query` (Netlify's function
   signature is slightly different — see https://docs.netlify.com/functions/overview/ if you
   want to adapt the handler).
4. Add `GOOGLE_API_KEY` under Site settings → Environment variables.

## Why there's a backend function at all

The app's browser code can't call the Gemini API directly with a hardcoded key — that
would expose your key to anyone who opens dev tools. `api/query.js` keeps the key on the
server and the browser only ever talks to your own `/api/query` endpoint.

## Notes

- All CSV/Excel parsing happens client-side; only your question plus the dataset's column
  names/types/sample values are sent to the API — not your full data.
- Free static hosts like GitHub Pages won't work on their own since there's no way to run
  `api/query.js` — you need a host with serverless functions (Vercel, Netlify, Cloudflare
  Pages Functions all have free tiers).
