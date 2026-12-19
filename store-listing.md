# WebWindow – Partner Center listing (copy/paste)

## Offer setup
- **Offer type:** Office add-in
- **Offer alias:** WebWindow
- **Manifest:** `manifest.xml` (version 1.0.0.0)

## Properties
- **Categories:** Productivity; Content Management (or: Education)
- **Industries:** none
- **Legal – Privacy policy:** https://gladcolor.github.io/webwindow/privacy.html
- **Legal – Terms of use (EULA):** https://gladcolor.github.io/webwindow/terms.html
- **Support:** https://gladcolor.github.io/webwindow/support.html
- **Pricing:** Free

## Marketplace listing (English)

**Name:** WebWindow – Live Web Pages with Zoom & Fit

**Summary (≤100 chars):**
Show live web pages on your slides — exactly as they look in your browser.

**Description:**

WebWindow puts a live, interactive web page on a PowerPoint slide — dashboards, maps, charts, demos, or any site that allows embedding.

Unlike other web viewers, WebWindow lets you control how the page is laid out, so it looks the same on your slide as in your browser instead of being squeezed into a narrow box.

**Features**
- **Page size:** lay out the page as on your screen, a desktop (1920×1080, 1366×768…), tablet, phone, or a custom size — then scale it to the box on your slide.
- **Text size (A− / A+):** make page text larger or smaller, like Ctrl + / − in a browser.
- **Fit options:** fit the whole page, fit width, fill the box, or a fixed zoom.
- **Show a region:** offset the view to show one part of a page, such as a single chart.
- **Auto-refresh:** keep live data current during your presentation (10 s to 15 min).
- **Presentation-ready:** controls hide automatically in Slide Show; choose whether the audience can click and scroll.
- **Free, no account, no tracking:** settings are stored only in your presentation.

**How to use**
1. Insert ▸ Add-ins ▸ WebWindow.
2. Enter an https:// address and choose a page size.
3. Resize the box on the slide — the page rescales automatically. Use ⚙ Settings to change it later.

Note: some websites (for example Google and GitHub) do not allow being shown inside other apps; those pages cannot be displayed by any add-in.

**Search keywords:** web viewer; embed website; live web page

**Screenshots (1366×768 PNG, 1–5):**
1. A dashboard/map shown on a slide in Normal view, with the toolbar.
2. The Settings panel (page size, fit, text size).
3. The same slide in Slide Show.
4. Before/after: page laid out at the box width vs. "Same as my screen".

**Logo:** `docs/assets/icon-300.png` (300×300)

## Notes for certification (testers)
No sign-in or account is required. Insert the add-in on a slide, enter
https://en.wikipedia.org/wiki/Microsoft_PowerPoint and click Apply. Use the
page-size list and the A− / A+ buttons to change the layout; start Slide Show
to see the toolbar hide. Sites that send X-Frame-Options / frame-ancestors
(e.g. google.com) cannot be embedded by design.
