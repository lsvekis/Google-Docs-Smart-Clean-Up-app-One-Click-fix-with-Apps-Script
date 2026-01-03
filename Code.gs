/***************************************
 * Google Docs Smart Cleanup Toolkit
 * - Safe text normalization + spacing cleanup
 * - Removes extra blank lines
 * - Adds a menu for one-click usage
 ***************************************/

function onOpen() {
  DocumentApp.getUi()
    .createMenu("Doc Tools")
    .addItem("Smart Cleanup (Safe)", "smartCleanup")
    .addSeparator()
    .addItem("Remove Extra Empty Lines", "removeExtraEmptyLines")
    .addSeparator()
    .addItem("Seed Messy Test Content", "seedMessyTestContent")
    .addToUi();
}

/**
 * Runs the full "safe cleanup" pipeline on the active doc.
 */
function smartCleanup() {
  const doc = DocumentApp.getActiveDocument();

  removeExtraEmptyLines_(doc);

  removeZeroWidthChars_(doc);
  normalizeNbsp_(doc);
  convertTabsToSpaces_(doc);

  trimParagraphEdges_(doc);
  collapseMultipleSpaces_(doc);
  removeSpacesBeforePunctuation_(doc);
  ensureSpaceAfterPunctuation_(doc);

  normalizeEllipses_(doc);
  collapseRepeatedPunctuation_(doc);

  normalizeSmartQuotes_(doc);
  // Optional typography change:
  // normalizeDashes_(doc);

  DocumentApp.getUi().alert("✅ Smart Cleanup complete!");
}

/**
 * Remove extra empty lines only (menu helper).
 */
function removeExtraEmptyLines() {
  const doc = DocumentApp.getActiveDocument();
  removeExtraEmptyLines_(doc);
  DocumentApp.getUi().alert("✅ Extra empty lines removed!");
}

/**
 * Adds intentionally messy content to the active doc so you can test cleanup quickly.
 * This avoids DocumentApp.create() permission issues by using the open doc.
 */
function seedMessyTestContent() {
  const doc = DocumentApp.getActiveDocument();
  const body = doc.getBody();

  safeClearBody_(body);

  body.appendParagraph("    This   is   a   test   paragraph   with  extra   spaces  .   ");
  body.appendParagraph("MissingSpaceAfterPunctuation.Hello,world;again:now");
  body.appendParagraph("Smart quotes: “Hello” and ‘World’ — plus an – en dash.");
  body.appendParagraph("Zero width:\u200Bhere\u200Dthere\uFEFFdone");
  body.appendParagraph("NBSP:\u00A0\u00A0Hello\u00A0World");
  body.appendParagraph("Tabs:\t\tOne\tTwo\t\tThree");
  body.appendParagraph("Ellipses.... and more......");
  body.appendParagraph("Repeated punctuation!!! ??? .... ,, ..");
  body.appendParagraph("");
  body.appendParagraph("   ");
  body.appendParagraph("");
  body.appendParagraph('Quotes spacing:"Hello" , "World" .');

  DocumentApp.getUi().alert("✅ Seeded messy test content. Now run Doc Tools → Smart Cleanup (Safe).");
}

/* =========================================================
 * Core iteration helpers
 * ========================================================= */

/**
 * Iterate paragraphs safely.
 * (We only modify paragraph text in this toolkit to keep it safe.)
 */
function forEachParagraph_(doc, cb) {
  const body = doc.getBody();
  const total = body.getNumChildren();

  for (let i = 0; i < total; i++) {
    const el = body.getChild(i);
    if (el.getType() !== DocumentApp.ElementType.PARAGRAPH) continue;
    cb(el.asParagraph(), i, body);
  }
}

/**
 * Apply a text transform to every paragraph.
 * IMPORTANT: never set empty string; use a single space if the transform empties it.
 */
function normalizeParagraphText_(doc, transformFn) {
  forEachParagraph_(doc, (p) => {
    const textObj = p.editAsText();
    const original = textObj.getText() || "";

    const updated = transformFn(original);

    if (updated !== original) {
      textObj.setText(updated === "" ? " " : updated);
    }
  });
}

/**
 * Google Docs requires at least 1 paragraph in the body.
 * This clears the doc safely by keeping an anchor paragraph at index 0.
 */
function safeClearBody_(body) {
  // Ensure there is at least one paragraph
  if (body.getNumChildren() === 0) {
    body.appendParagraph(" ");
  } else if (body.getChild(0).getType() !== DocumentApp.ElementType.PARAGRAPH) {
    body.insertParagraph(0, " ");
  }

  // Make sure anchor is non-empty
  body.getChild(0).asParagraph().setText(" ");

  // Remove everything after the anchor
  while (body.getNumChildren() > 1) {
    body.removeChild(body.getChild(1));
  }
}

/* =========================================================
 * Cleanup functions (safe)
 * ========================================================= */

/**
 * Removes extra empty lines by collapsing multiple consecutive empty paragraphs into one.
 * Works backwards to avoid index shifts.
 */
function removeExtraEmptyLines_(doc) {
  const body = doc.getBody();
  let previousWasEmpty = false;

  for (let i = body.getNumChildren() - 1; i >= 0; i--) {
    const el = body.getChild(i);

    if (el.getType() !== DocumentApp.ElementType.PARAGRAPH) {
      previousWasEmpty = false;
      continue;
    }

    const p = el.asParagraph();
    const isEmpty = (p.getText() || "").trim() === "";

    if (isEmpty) {
      if (previousWasEmpty) {
        safeRemoveParagraph_(body, p);
      }
      previousWasEmpty = true;
    } else {
      previousWasEmpty = false;
    }
  }
}

/**
 * Safely remove a paragraph without triggering:
 * "Can't remove the last paragraph in a document section."
 */
function safeRemoveParagraph_(body, paragraph) {
  if (body.getNumChildren() === 1) {
    paragraph.setText(" ");
    return;
  }
  body.removeChild(paragraph);
}

/**
 * Remove zero-width characters often introduced via copy/paste.
 */
function removeZeroWidthChars_(doc) {
  normalizeParagraphText_(doc, (t) => t.replace(/[\u200B-\u200D\uFEFF]/g, ""));
}

/**
 * Convert non-breaking spaces to regular spaces.
 */
function normalizeNbsp_(doc) {
  normalizeParagraphText_(doc, (t) => t.replace(/\u00A0/g, " "));
}

/**
 * Replace tabs with a single space.
 */
function convertTabsToSpaces_(doc) {
  normalizeParagraphText_(doc, (t) => t.replace(/\t+/g, " "));
}

/**
 * Trim leading and trailing spaces on each paragraph.
 */
function trimParagraphEdges_(doc) {
  normalizeParagraphText_(doc, (t) => t.replace(/^[ \t]+|[ \t]+$/g, ""));
}

/**
 * Collapse 2+ spaces into one.
 */
function collapseMultipleSpaces_(doc) {
  normalizeParagraphText_(doc, (t) => t.replace(/[ ]{2,}/g, " "));
}

/**
 * Remove spaces before punctuation:
 * "hello ." -> "hello."
 */
function removeSpacesBeforePunctuation_(doc) {
  normalizeParagraphText_(doc, (t) => t.replace(/\s+([.,!?;:])/g, "$1"));
}

/**
 * Ensure space after punctuation when a letter follows:
 * "Hi,world" -> "Hi, world"
 */
function ensureSpaceAfterPunctuation_(doc) {
  normalizeParagraphText_(doc, (t) => t.replace(/([.,!?;:])([A-Za-z])/g, "$1 $2"));
}

/**
 * Normalize long ellipses:
 * "...." or "......" -> "..."
 */
function normalizeEllipses_(doc) {
  normalizeParagraphText_(doc, (t) => t.replace(/\.{4,}/g, "..."));
}

/**
 * Collapse repeated punctuation:
 * "!!!" -> "!"
 * "???" -> "?"
 * ",," -> ","
 */
function collapseRepeatedPunctuation_(doc) {
  normalizeParagraphText_(doc, (t) => t.replace(/([!?.,])\1{1,}/g, "$1"));
}

/**
 * Convert smart quotes to straight quotes for consistency:
 * “ ” -> "
 * ‘ ’ -> '
 */
function normalizeSmartQuotes_(doc) {
  normalizeParagraphText_(doc, (t) =>
    t.replace(/[“”]/g, '"').replace(/[‘’]/g, "'")
  );
}

/**
 * Normalize dash types:
 * em dash — and en dash – -> hyphen -
 *
 * NOTE: This changes typography. If you prefer to keep em dashes,
 * leave it commented out in smartCleanup().
 */
function normalizeDashes_(doc) {
  normalizeParagraphText_(doc, (t) => t.replace(/[—–]/g, "-"));
}
