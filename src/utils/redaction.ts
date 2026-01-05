/* global Word, Office */

type RedactResult = {
  trackingEnabled: boolean;
  headerInserted: boolean;
  redactionsApplied: number;
  controlsTagged: number;
};

const CONF_HEADER_TEXT = "CONFIDENTIAL DOCUMENT";
const REDACTION_MARK = "████";
const REDACT_TAG = "REDACT";


function extractSensitiveLiterals(fullText: string): string[] {
  // Email
  const emailRe = /\b[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}\b/gi;

  // Phone
  const phoneRe =
    /\b(?:\+?1[\s.-]?)?(?:\(\s*\d{3}\s*\)|\d{3})[\s.-]?\d{3}[\s.-]?\d{4}\b/g;

  // SSN: 123-45-6789 (also allow spaces as separators)
  const ssnRe = /\b\d{3}[-\s]?\d{2}[-\s]?\d{4}\b/g;

  // 4-digit sensitive codes like 8234
  // Exclude common years 1900–2099
  const fourDigitCodeRe = /\b(?!19\d{2}\b)(?!20\d{2}\b)\d{4}\b/g;

  const matches: string[] = [];
  const pushUnique = (value: string) => {
    const v = value.trim();
    if (!v) return;
    if (matches.indexOf(v) === -1) matches.push(v);
  };

  (fullText.match(emailRe) || []).forEach(pushUnique);
  (fullText.match(phoneRe) || []).forEach(pushUnique);
  (fullText.match(ssnRe) || []).forEach(pushUnique);
  (fullText.match(fourDigitCodeRe) || []).forEach(pushUnique);


  const cleaned = matches
    .map((s) => s.trim())
    .filter((s) => s.length >= 4);


  cleaned.sort((a, b) => b.length - a.length);

  return cleaned;
}


function supportsTrackingChanges(): boolean {
 
  try {
    return Office.context.requirements.isSetSupported("WordApiDesktop", "1.4");
  } catch {
    return false;
  }
}

async function enableTrackChangesIfSupported(context: Word.RequestContext): Promise<boolean> {
  if (!supportsTrackingChanges()) return false;


  (context.document as any).trackRevisions = true;
  return true;
}

async function ensureConfidentialHeader(context) {
  const sections = context.document.sections;
  sections.load("items");
  await context.sync();

  if (sections.items.length === 0) {
    context.document.body.insertParagraph(
      "CONFIDENTIAL DOCUMENT",
      Word.InsertLocation.start
    );
    return true;
  }

  const firstSection = sections.items[0];


  const headerBody = firstSection.getHeader(Word.HeaderFooterType.primary);

  headerBody.load("text");
  await context.sync();

  if ((headerBody.text || "").includes("CONFIDENTIAL DOCUMENT")) {
    return false;
  }

  const p = headerBody.insertParagraph(
    "CONFIDENTIAL DOCUMENT",
    Word.InsertLocation.start
  );
  p.font.bold = true;
  p.font.size = 12;

  return true;
}


function tagRedactionRange(range: Word.Range): void {
  
  const cc = range.insertContentControl();
  cc.tag = REDACT_TAG;
  cc.title = "Redaction";
  cc.appearance = "BoundingBox";
  cc.color = "#000000";
  cc.cannotDelete = false;
  cc.cannotEdit = true;
}

async function replaceAllOccurrencesWithTag(
  context: Word.RequestContext,
  literal: string
): Promise<{ applied: number; tagged: number }> {
  
  const results = context.document.body.search(literal, {
    matchCase: false,
    matchWholeWord: false,
    ignorePunct: false,
    ignoreSpace: false,
  });

  results.load("items");
  await context.sync();

  let applied = 0;
  let tagged = 0;


  const items = results.items;
  for (let i = items.length - 1; i >= 0; i--) {
    const r = items[i];

   
    const inserted = r.insertText(REDACTION_MARK, Word.InsertLocation.replace);
    applied++;

    tagRedactionRange(inserted);
    tagged++;
  }

  return { applied, tagged };
}

export async function redactDocumentEverywhere(): Promise<RedactResult> {
  return Word.run(async (context) => {
    
    const body = context.document.body;
    body.load("text");
    await context.sync();

    const fullText = body.text || "";
    const candidates = extractSensitiveLiterals(fullText);


    const trackingEnabled = await enableTrackChangesIfSupported(context);
    const headerInserted = await ensureConfidentialHeader(context);


    let redactionsApplied = 0;
    let controlsTagged = 0;

    for (const literal of candidates) {
      const { applied, tagged } = await replaceAllOccurrencesWithTag(context, literal);
      redactionsApplied += applied;
      controlsTagged += tagged;
    }



    await context.sync();

    return { trackingEnabled, headerInserted, redactionsApplied, controlsTagged };
  });
}
