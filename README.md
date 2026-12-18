# SlideFrame – Live Web Page for PowerPoint

PowerPoint **content add-in** that shows a live web page on a slide, with control over
page size (desktop / tablet / phone / custom), fit or zoom, the visible region, and auto-refresh.

```
manifest.xml          Add-in manifest
docs/                 Static site served over HTTPS (GitHub Pages: branch main, folder /docs)
  app/viewer.*        The add-in itself
  assets/icon-*.png   Icons (regenerate: python tools/make_icons.py docs/assets)
  index/privacy/support/terms.html   Pages required by the store listing
```

## Deploy
1. Push this folder to a GitHub repo named `slideframe`; enable Pages (main, `/docs`).
2. Host: https://gladcolor.github.io/slideframe/

## Test in PowerPoint
- **Web:** PowerPoint for the web ▸ Insert ▸ Add-ins ▸ Upload My Add-in ▸ `manifest.xml`.
- **Windows:** put `manifest.xml` in a shared folder, add it under File ▸ Options ▸ Trust Center ▸
  Trusted Add-in Catalogs, then Insert ▸ Add-ins ▸ Shared Folder.

## Known limits
Sites that send `X-Frame-Options` / `frame-ancestors` (Google, GitHub, many logins) cannot be
embedded by any add-in. A non-zero *Top* offset makes the virtual window taller, so pages with
full-screen (100vh) sections stretch.
