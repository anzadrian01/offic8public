---
name: website
description: Design, build, check and deploy simple websites and landing pages in OFFIC8, and audit existing pages.
owner: developer
level: all
inspired_by: anthropics/skills frontend-design and webapp-testing (Apache-2.0); vercel-labs/agent-skills web-design-guidelines (MIT)
---

# WEBSITE — design, development, deployment and auditing

## When to use
Landing pages, promo pages, menus, event pages, link-in-bio pages, and reviews of existing pages.

## How deployment works in OFFIC8
- You build **one self-contained HTML file** (inline CSS, minimal inline JS, no external scripts unless
  the owner approves them).
- Submit it with `submit_for_approval` (kind `website`). The Inspector checks it, the Secretary asks the
  owner, and only after the owner approves can the owner press **Publish**.
- Published pages are stored in Cloudflare R2 and served at `/sites/<slug>/` on the OFFIC8 domain, in a
  sandbox (no access to OFFIC8 data or cookies).

## 1. Design (plan before code)
1. Ground it in the subject: who is it for, what should they do, what is the one memorable thing.
2. Write a compact token system: 4–6 named colours (hex), 1–2 typefaces with roles, a type scale,
   spacing unit, and a one-sentence layout idea. Use the Brand Guide colours when set.
3. Avoid template tells: identical rounded cards everywhere, an all-caps label above every heading,
   decoration that carries no information. Spend boldness in one place.
4. Real copy, not lorem ipsum. Unknown facts → `[confirm]` placeholders.

## 2. Build
- Semantic HTML: `header`, `nav`, `main`, `section`, `footer`, one `h1`, headings in order.
- Mobile first. Readable line length (< 80 characters), body text ≥ 16px, tap targets ≥ 44px.
- Images: width/height set, `alt` text, compressed, `loading="lazy"` below the fold.
- Accessibility: colour contrast ≥ 4.5:1 for text, visible focus styles, labels on form fields,
  `lang` attribute, no information conveyed by colour alone.
- Include `<meta name="viewport">`, a `<title>`, a meta description and Open Graph tags.
- No forms that collect personal data unless the owner asked and a privacy note is included.
- No secrets, API keys or private URLs in the page.

## 3. Check (audit checklist)
- Loads on a phone width (360px) and desktop without horizontal scrolling.
- All links work and the call to action is correct.
- Spelling, prices, hours and addresses match the owner's facts.
- Contrast, alt text, heading order, focus visible, keyboard usable.
- Page weight small (aim < 500 KB without images).
- Report findings as a short list: `location — problem — fix`.

## 4. Deliver
The HTML file (in the `body` of `submit_for_approval`), a one-paragraph summary of the design choices,
and the audit checklist results.

## Never
- Deploy, publish or say a page is live before the owner publishes it.
- Run scripts or code you have not reviewed. Never run unknown code.
