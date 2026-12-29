# CCtrl Website

Static multi-page website built for Cloudflare Pages (zero build step).

## Folder Layout
- `public/` — **Deploy root** (set as Cloudflare Pages *Build output directory*). Only files inside `public/` are served on `cctrl.in`.
- `SITE_SPEC.md` — Internal build specification (not deployed).
- `source-assets/` — Raw Illustrator logo exports (not deployed).

## Cloudflare Pages Settings
- **Production branch:** `main`
- **Framework preset:** `None`
- **Build command:** *(leave empty)*
- **Build output directory:** `public`
