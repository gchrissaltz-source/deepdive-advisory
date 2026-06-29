# Deep Dive — Strategic Advisory (website)

Static marketing site for **Deep Dive Strategic Advisory**.
Tagline: *Unlocking Value. Delivering Results.*

Single self-contained `public/index.html` — no build step, no dependencies.
Deployed to **Cloudflare** (Workers static assets) on every push to `main`.

## Layout

```
.
├── wrangler.jsonc      # Cloudflare deploy config (serves ./public)
├── .gitignore
└── public/             # everything served to visitors
    ├── index.html      # the entire site (HTML + CSS + JS inline)
    ├── _headers        # security/cache headers
    └── robots.txt
```

## Brand

- **Palette:** Deep Navy `#0B1F33`, Midnight Blue `#162B44`,
  Antique Gold `#C8A46A`, Warm Sand `#F4F1EA`, Charcoal `#2E2E2E`
- **Type:** Playfair Display (headings) + Inter (body)
- **Mark:** interlocking **DD** monogram (navy + gold)

## Local preview

```bash
python3 -m http.server 8000 --directory public   # http://localhost:8000
```

## Deploy

Cloudflare is wired to this repo with:

- **Build command:** *(none)*
- **Deploy command:** `npx wrangler deploy`
- **Root directory:** `/`

`wrangler.jsonc` points Cloudflare at `./public`, so `wrangler deploy` uploads
the static site as an assets-only Worker. Every push to `main` redeploys.
Add the custom domain (e.g. `deepdive.advisory`) under the service's
**Domains** tab.

## Customizing copy

All copy lives in `public/index.html`. Contact email is `hello@deepdive.advisory`.
The contact form opens the visitor's mail client (`mailto:`); swap `sendInquiry()`
for a POST to a form backend to capture submissions server-side.
