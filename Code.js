/********************************************************************
 *                 UNIVERSAL CONFIGURATION
 ********************************************************************/

// Universal release-date regex for all GOV.UK announcement pages
const RELEASE_DATE_REGEX =
  /(?:Release date:\s*|will be released on\s*|is scheduled for\s*|will be published on\s*|to be released on\s*)([0-9]{1,2}\s+[A-Za-z]+\s+[0-9]{4})/i;

// Exclude Northern Ireland content
function isNI(title) {
  const t = title.toLowerCase();
  return t.includes("northern ireland") || t.match(/\bni\b/);
}

/********************************************************************
 *                 DEDUPE AND INSERT HELPERS
 ********************************************************************/

// Build a dedupe set from the sheet's current contents
function buildDedupeSet(sheet) {
  const existing = sheet.getRange(2, 1, sheet.getLastRow(), 2).getValues();
  let set = new Set();

  existing.forEach(row => {
    const title = row[1] ? row[1].toString().trim().toLowerCase() : "";
    const dateObj = row[0];
    const normDate =
      dateObj instanceof Date
        ? Utilities.formatDate(dateObj, Session.getScriptTimeZone(), "yyyy-MM-dd")
        : "";
    set.add(title + "|" + normDate);
  });

  return set;
}

// Insert new rows into the Events sheet
function insertRows(sheet, rows) {
  if (rows.length > 0) {
    sheet
      .getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length)
      .setValues(rows);
  }
}

/********************************************************************
 *        UNIVERSAL GOV.UK ATOM SCRAPER (used for all departments)
 ********************************************************************/

function scrapeGovUkAtomFeed({ feedUrl, category, source }) {
  const sheet = SpreadsheetApp.getActive().getSheetByName("Events");
  const xml = UrlFetchApp.fetch(feedUrl).getContentText();

  const doc = XmlService.parse(xml);
  const root = doc.getRootElement();
  const ns = XmlService.getNamespace("http://www.w3.org/2005/Atom");
  const entries = root.getChildren("entry", ns);

  const dedupeSet = buildDedupeSet(sheet);
  let newRows = [];

  let lastKnownDate = "";  // ⭐ NEW: carry-forward date inheritance

  entries.forEach(entry => {
    const title = entry.getChildText("title", ns)?.trim() || "";
    const lowerTitle = title.toLowerCase();

    // Exclude NI
    if (isNI(title)) return;

    const link = entry.getChild("link", ns).getAttribute("href").getValue();

    let releaseDate = "";
    let normDate = "";

    // Try extracting date from announcement page
    try {
      const html = UrlFetchApp.fetch(link).getContentText();
      const match = html.match(RELEASE_DATE_REGEX);
      if (match) {
        releaseDate = new Date(match[1]);
        normDate = Utilities.formatDate(
          releaseDate,
          Session.getScriptTimeZone(),
          "yyyy-MM-dd"
        );
      }
    } catch (e) {
      // If page fetch fails, continue
    }

    /**************************************************************
     * ⭐ NEW LOGIC: If no date found → inherit previous release date
     **************************************************************/
    if (!normDate && lastKnownDate) {
      normDate = lastKnownDate;
      releaseDate = new Date(lastKnownDate);
    }

    // Update the date tracker
    if (normDate) {
      lastKnownDate = normDate;
    }

    // Build dedupe key
    const dedupeKey = lowerTitle + "|" + normDate;
    if (dedupeSet.has(dedupeKey)) return;

    dedupeSet.add(dedupeKey);

    // Insert the row
    newRows.push([
      releaseDate,
      title,
      category,
      source,
      normDate ? "MEDIUM" : "LOW",
      normDate ? "certain" : "unknown",
      link,
      "",
      "",
      "Yes",
      "NOT STARTED",
      ""
    ]);
  });

  insertRows(sheet, newRows);
}

/********************************************************************
 *                ONS RSS SCRAPER (unique case)
 ********************************************************************/

function scrapeONSUpcomingRSS() {
  const sheet = SpreadsheetApp.getActive().getSheetByName("Events");

  const rssUrl =
    "https://www.ons.gov.uk/releasecalendar?rss&highlight=true&limit=100&page=1&release-type=type-upcoming&sort=date-newest";

  const xml = UrlFetchApp.fetch(rssUrl).getContentText();
  const doc = XmlService.parse(xml);
  const root = doc.getRootElement();
  const channel = root.getChild("channel");
  const items = channel.getChildren("item");

  const today = new Date();
  const tenDaysAhead = new Date();
  tenDaysAhead.setDate(today.getDate() + 10);

  const existing = sheet.getRange(2, 1, sheet.getLastRow(), 2).getValues();
  let existingSet = new Set(existing.map(r => String(r[0]) + "|" + r[1]));

  let newRows = [];

  items.forEach(item => {
    const title = item.getChildText("title") || "";
    const link = item.getChildText("link") || "";
    const pubDateStr = item.getChildText("pubDate");

    if (!pubDateStr) return;

    const releaseDate = new Date(pubDateStr);
    if (releaseDate < today) return;
    if (releaseDate > tenDaysAhead) return;

    const key = String(releaseDate) + "|" + title;
    if (existingSet.has(key)) return;

    newRows.push([
      releaseDate,
      title,
      "ons",
      "ONS",
      "MEDIUM",
      "certain",
      link,
      "",
      "",
      "Yes",
      "NOT STARTED",
      ""
    ]);
  });

  insertRows(sheet, newRows);
}

/********************************************************************
 *            INDIVIDUAL SCRAPER ENDPOINTS (atoms → core)
 ********************************************************************/

function scrapeWelfareFeed() {
  scrapeGovUkAtomFeed({
    feedUrl:
      "https://www.gov.uk/search/research-and-statistics.atom?content_store_document_type=upcoming_statistics&level_one_taxon=dded88e2-f92e-424f-b73e-6ad24a839c51&order=release-date-oldest",
    category: "welfare",
    source: "DWP"
  });
}

function scrapeHomeOfficeFeed() {
  scrapeGovUkAtomFeed({
    feedUrl:
      "https://www.gov.uk/search/research-and-statistics.atom?content_store_document_type=upcoming_statistics&level_one_taxon=ba3a9702-da22-487f-86c1-8334a730e559&order=updated-newest",
    category: "immigration",
    source: "Home Office"
  });
}

function scrapeCrimeFeed() {
  scrapeGovUkAtomFeed({
    feedUrl:
      "https://www.gov.uk/search/research-and-statistics.atom?content_store_document_type=upcoming_statistics&level_one_taxon=ba951b09-5146-43be-87af-44075eac3ae9&order=release-date-oldest",
    category: "crime",
    source: "MoJ"
  });
}

function scrapeHealthcareFeed() {
  scrapeGovUkAtomFeed({
    feedUrl:
      "https://www.gov.uk/search/research-and-statistics.atom?content_store_document_type=upcoming_statistics&level_one_taxon=8124ead8-8ebc-4faf-88ad-dd5cbcc92ba8&order=updated-newest",
    category: "health",
    source: "DHSC / NHS"
  });
}

function scrapeWorkFeed() {
  scrapeGovUkAtomFeed({
    feedUrl:
      "https://www.gov.uk/search/research-and-statistics.atom?content_store_document_type=upcoming_statistics&level_one_taxon=d0f1e5a3-c8f4-4780-8678-994f19104b21&order=release-date-oldest",
    category: "work",
    source: "DWP / DBT / BEIS"
  });
}

function sortEventsSheet() {
  const sheet = SpreadsheetApp.getActive().getSheetByName("Events");
  const lastRow = sheet.getLastRow();
  if (lastRow <= 2) return;

  sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn())
       .sort({ column: 1, ascending: true });
}


/********************************************************************
 *               MASTER SCRAPER 
 ********************************************************************/

function runAllScrapers() {
  scrapeONSUpcomingRSS();
  scrapeWelfareFeed();
  scrapeCrimeFeed();
  scrapeHealthcareFeed();
  scrapeWorkFeed();
  scrapeHomeOfficeFeed();
  sortEventsSheet();
}

/********************************************************************
 *  GEMINI API CALLER (hard-coded key for now)
 ********************************************************************/

const GEMINI_MODEL = "gemini-2.5-pro";   // model your API key supports
const GEMINI_API_KEY = "AIzaSyDEPJcEUrKuFkmNYxaKj3SEY3lV_FYlT40";
/********************************************************************
 * GEMINI CALLER
 ********************************************************************/
function callGemini(prompt, dataBatch) {
  const url = 
    "https://generativelanguage.googleapis.com/v1beta/models/" +
    GEMINI_MODEL + ":generateContent?key=" + GEMINI_API_KEY;

  const body = {
    contents: [
      {
        parts: [
          { text: prompt },
          { text: JSON.stringify(dataBatch) }
        ]
      }
    ]
  };

  const options = {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(body),
    muteHttpExceptions: true
  };

  const response = UrlFetchApp.fetch(url, options);
  const json = JSON.parse(response.getContentText());

  try {
    let output = json.candidates[0].content.parts[0].text;
    output = cleanLLMOutput(output);

    return JSON.parse(output);   // attempt to parse
  } catch (e) {
    Logger.log("Gemini parsing failure: " + e);
    Logger.log(JSON.stringify(json));
    return [];
  }
}


function cleanLLMOutput(text) {
  if (!text) return "";

  // Remove any enclosing triple-backtick blocks (```json ... ```)
  text = text.replace(/```[\s\S]*?```/g, block =>
    block.replace(/```json|```/gi, "")
  );

  return text.trim();
}

/********************************************************************
 *  POLITICAL FILTER PROMPT
 ********************************************************************/

/********************************************************************
 * PROMPT FOR FILTERING + PRIORITISATION
 ********************************************************************/
const POLITICAL_TRIAGE_PROMPT = `
You are an AI analyst working for a UK political Early Warning System.

Your job: evaluate a batch of upcoming government statistical releases.

For each event:
1. Decide if it is politically relevant to Reform UK's priorities:
   - Immigration, asylum, small boats
   - NHS performance, waiting times, emergency care
   - Crime, policing, sentencing, courts
   - Housing, homelessness, rents, temporary accommodation
   - Welfare, Universal Credit, pensions, cost of living
   - Work, wages, inactivity, employment
   - Inflation, national accounts, population statistics
   - Education: attendance, exclusions, EAL, attainment, teachers

2. Delete items that are irrelevant:
   - Industrial, manufacturing, production indexes
   - Niche medical statistics (radiotherapy, oncology submetrics)
   - Technical ONS methodology updates
   - Local-only or devolved nation statistics (NI, Scotland, Wales)
   - Surveys not tied to core political narratives
   - Environmental microdata, fisheries, agricultural outputs

3. For relevant items:
   - Assign priority: HIGH, MEDIUM, LOW
   - Provide a 1–2 sentence note explaining the political relevance

Finally, ensure that you respond only in one or two lines. Keep it maximally punchy.

FORMAT:
Return ONLY valid JSON (no backticks, no markdown), like:

[
  {"row": 12, "action": "delete"},
  {"row": 15, "action": "update", "priority": "HIGH", "notes": "Why it's relevant..."}
]
`;


/********************************************************************
 *  MAIN CLEAN-UP FUNCTION
 ********************************************************************/

/********************************************************************
 * CLEAN + PRIORITISE EVENTS USING GEMINI
 ********************************************************************/

function cleanAndPrioritiseEvents() {
  const sheet = SpreadsheetApp.getActive().getSheetByName("Events");

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  // Load rows (skip header)
  const allRows = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();

  const batchSize = 30; // keep small enough for context
  let instructions = [];

  for (let i = 0; i < allRows.length; i += batchSize) {
    const batch = allRows.slice(i, i + batchSize).map((row, idx) => ({
      row: i + idx + 2,
      date: row[0],
      title: row[1],
      category: row[2],
      source: row[3],
      priority: row[4],
      likelihood: row[5],
      link: row[6]
    }));

    const result = callGemini(POLITICAL_TRIAGE_PROMPT, batch);
    instructions = instructions.concat(result);
  }

  // Sort instructions descending by row number so row deletions don’t shift indexes
  instructions.sort((a, b) => b.row - a.row);

  instructions.forEach(instr => {
    if (instr.action === "delete") {
      sheet.deleteRow(instr.row);
    } else if (instr.action === "update") {
      if (instr.priority)
        sheet.getRange(instr.row, 5).setValue(instr.priority);

      if (instr.notes)
        sheet.getRange(instr.row, 12).setValue(instr.notes);
    }
  });

  // Finally sort the sheet by date
  sortEventsSheet();
}


/********************************************************************
 *  MAIN FUNCTION
 ********************************************************************/

function main() {
  runAllScrapers();           // your existing scraper function
  cleanAndPrioritiseEvents(); // NEW LLM cleaning layer
  sortEventsSheet();          // final tidy
}


