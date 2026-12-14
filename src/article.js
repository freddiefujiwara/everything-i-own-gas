import { flaggedRoomUrls_ } from './admin.js';
import { LIST_ARTICLE_SHEETS, buildItemLine, buildListArticleBlocks, extractSubscriptions, normalizeArticleUrl, splitTitle } from './articlePlan.js';
import { FLAG_VALUE, sheetValuesToObjects, spreadsheetId_ } from './common.js';

// ---------------------------------------------------------------------------
// Blog article draft generation (prototype).
//
// generateListArticleDraft() turns the item sheets into a Google Doc, so
// blog-gas can render it as an article: items from every tab are merged
// and grouped under one heading per genre, and for each item the URL
// comes first as its own standalone paragraph (the shape blog-gas turns
// into a link card), followed by the item's comment as plain text below
// the card. The output is one fixed dummy document (a staging
// dummy article) whose ID is kept in the script property
// LIST_ARTICLE_DUMMY_DOC_ID; every run replaces its body. The generator
// is manual-run: setupListArticleTrigger() installs the daily trigger, and is itself run manually, only after the dummy output has
// been verified.
//
// Privacy rules for this public-facing draft: per-item prices are fine,
// but no grand total or sum is ever written, and the subscriptions
// section lists service names and official-site URLs only (no amounts,
// no school names).
// ---------------------------------------------------------------------------

const LIST_ARTICLE_DRAFT_FOLDER_ID = '1tTl57xXMEYIqKmo8L0EbtRj7N1VfrNAC';
const LIST_ARTICLE_DUMMY_DOC_PROPERTY = 'LIST_ARTICLE_DUMMY_DOC_ID';
const LIST_ARTICLE_CONTENT_HASH_PROPERTY = 'LIST_ARTICLE_CONTENT_HASH';

// Read every source sheet up front, so the Doc body is only replaced
// once the full content exists (fetch-before-clear, same pattern as
// crawlRoom).
const readListArticleSource = () => {
  const ss = SpreadsheetApp.openById(spreadsheetId_());
  const itemsByTab = {};
  LIST_ARTICLE_SHEETS.forEach(sheet => {
    const values = ss.getSheetByName(sheet).getDataRange().getValues();
    itemsByTab[sheet] = sheetValuesToObjects(values.slice());
  });
  // Room flags live in the flags sheet (the room sheet itself is
  // rewritten by the ROOM sync); merge them in by URL so a flagged
  // room item grays out in the article like any other flagged item.
  const flaggedUrls = flaggedRoomUrls_();
  (itemsByTab.room || []).forEach(item => {
    item.flag = flaggedUrls.has(String(item.url ?? '').trim()) ? FLAG_VALUE : '';
  });
  const subscriptionValues = ss
    .getSheetByName('subscriptions')
    .getDataRange()
    .getValues();
  return {
    itemsByTab,
    subscriptions: extractSubscriptions(subscriptionValues),
  };
};

// The one fixed dummy document the generator writes into. Created in
// the blog drafts folder on first use; its ID is stored in a script
// property so every later run reuses (and replaces) the same Doc.
const getListArticleDoc = () => {
  const properties = PropertiesService.getScriptProperties();
  const docId = properties.getProperty(LIST_ARTICLE_DUMMY_DOC_PROPERTY);
  if (docId) {
    return DocumentApp.openById(docId);
  }
  const doc = DocumentApp.create('持ち物リスト（試作）');
  DriveApp.getFileById(doc.getId()).moveTo(
    DriveApp.getFolderById(LIST_ARTICLE_DRAFT_FOLDER_ID)
  );
  properties.setProperty(LIST_ARTICLE_DUMMY_DOC_PROPERTY, doc.getId());
  return doc;
};

function generateListArticleDraft() {
  // Build the entire content in memory before touching the Doc, so a
  // failed read can never leave a half-written document behind.
  const { itemsByTab, subscriptions } = readListArticleSource();
  const blocks = buildListArticleBlocks(itemsByTab, subscriptions);

  // Skip the rewrite when the content is unchanged: touching the Doc
  // makes blog-gas re-convert (and re-translate) this huge article,
  // which kept hitting the translation rate limit.
  const contentHash = Utilities.base64Encode(
    Utilities.computeDigest(
      Utilities.DigestAlgorithm.SHA_256,
      JSON.stringify(blocks),
      Utilities.Charset.UTF_8
    )
  );
  const properties = PropertiesService.getScriptProperties();
  const docId = properties.getProperty(LIST_ARTICLE_DUMMY_DOC_PROPERTY);
  if (
    docId &&
    properties.getProperty(LIST_ARTICLE_CONTENT_HASH_PROPERTY) === contentHash
  ) {
    Logger.log('List article draft unchanged; skipping rewrite.');
    return DocumentApp.openById(docId).getUrl();
  }

  const doc = getListArticleDoc();
  // The Doc's file name is the article's public title. A regeneration
  // rewrites only the body and must never change the name: the Doc
  // was created as 持ち物リスト（試作） and renamed for publication,
  // and a save once restored the creation name over the published
  // one (2026-11-07). Capture the current name and put it back if
  // the save changed it.
  const file = DriveApp.getFileById(doc.getId());
  const nameBefore = file.getName();
  const body = doc.getBody();
  body.clear();
  blocks.forEach(block => {
    const { type, text } = block;
    const paragraph = body.appendParagraph(type === 'toc' ? '[[目次]]' : text);
    if (type === 'heading1') {
      paragraph.setHeading(DocumentApp.ParagraphHeading.HEADING1);
    } else if (type === 'heading2') {
      paragraph.setHeading(DocumentApp.ParagraphHeading.HEADING2);
    }
    // Character formatting carries over to each newly appended
    // paragraph, so bold is set explicitly on every paragraph: item
    // titles bold (the converted markdown then holds them as
    // bold-only paragraphs — the title shape the [[アンカーリンク]]
    // marker binds to on the front-ends), everything else not.
    // Without this, the comment and the marker paragraph itself
    // would inherit the title's bold, and a bold marker no longer
    // matches as a marker.
    paragraph.editAsText().setBold(type === 'itemTitle');
  });
  doc.saveAndClose();
  properties.setProperty(LIST_ARTICLE_CONTENT_HASH_PROPERTY, contentHash);
  if (file.getName() !== nameBefore) {
    file.setName(nameBefore);
  }
  Logger.log(`Updated list article draft: ${doc.getUrl()}`);
  return doc.getUrl();
}

// Install the daily trigger (07:00, after the morning ROOM import) for generateListArticleDraft().
// Idempotent: all existing triggers for the handler are deleted first,
// so re-running this can never stack duplicates. Run manually, and only
// after the dummy document's output has been verified — nothing calls
// this automatically.
function setupListArticleTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(trigger => trigger.getHandlerFunction() === 'generateListArticleDraft')
    .forEach(trigger => ScriptApp.deleteTrigger(trigger));
  ScriptApp.newTrigger('generateListArticleDraft')
    .timeBased()
    .everyDays(1)
    .atHour(7)
    .create();
}

export { buildItemLine, buildListArticleBlocks, extractSubscriptions, generateListArticleDraft, normalizeArticleUrl, setupListArticleTrigger, splitTitle };
