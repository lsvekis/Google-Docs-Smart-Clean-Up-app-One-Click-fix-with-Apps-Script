# Google Docs Smart Cleanup Toolkit (Apps Script)

A small, **copy/paste-ready Google Apps Script** that adds a **Doc Tools** menu to Google Docs and provides:

- **Smart Cleanup (Safe)**: common text-normalization and spacing fixes
- **Remove Extra Empty Lines**: collapses multiple blank lines into a single blank line
- **Seed Messy Test Content**: populates the doc with “messy” content so you can verify cleanup behavior

## What it cleans (Safe Defaults)
✅ Collapses multiple spaces  
✅ Removes spaces before punctuation (`"word ."` → `"word."`)  
✅ Ensures a space after punctuation (`"Hi,world"` → `"Hi, world"`)  
✅ Normalizes ellipses (`"...."` → `"..."`)  
✅ Collapses repeated punctuation (`"!!!"` → `"!"`, `",,"` → `","`)  
✅ Converts smart quotes to straight quotes  
✅ Replaces tabs with spaces  
✅ Replaces non‑breaking spaces (NBSP) with normal spaces  
✅ Removes zero-width characters (common copy/paste issue)  
✅ Removes extra empty lines safely (won’t trigger last-paragraph errors)

> Optional: `normalizeDashes_()` can convert em/en dashes to `-`. It is **commented out by default** because it changes typography.

---

## Install
1. Open a Google Doc.
2. Go to **Extensions → Apps Script**.
3. Create/replace `Code.gs` with the contents of this repo’s `Code.gs`.
4. Click **Save**.
5. Reload the Google Doc tab.

You should see a menu: **Doc Tools**.

---

## Use
- **Doc Tools → Seed Messy Test Content** (optional)
- **Doc Tools → Smart Cleanup (Safe)**
- Or run **Doc Tools → Remove Extra Empty Lines** only.

---

## Notes on safety (important)
Google Docs requires at least **one paragraph** in the document body.

This repo uses two safe patterns:
- Iterating **backwards** when removing paragraphs
- Never removing the last paragraph (it sets it to a single space instead)

These prevent common errors like:
- `Exception: Can't remove the last paragraph in a document section.`
- `Exception: Cannot insert an empty text element.`

---

## Customize
### Skip headings
In `forEachParagraph_`, add:
```js
if (p.getHeading() !== DocumentApp.ParagraphHeading.NORMAL) return;
```

### Keep em/en dashes
Leave `normalizeDashes_(doc);` commented out in `smartCleanup()`.

### Add your own rules
Add more transforms using this pattern:
```js
normalizeParagraphText_(doc, (t) => t.replace(/something/g, "replacement"));
```

---

## License
MIT — use it, remix it, ship it.
