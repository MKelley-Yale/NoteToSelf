// ============================================================
// NOTE TO SELF CAPTURE SCRIPT v4.4 — Google Apps Script
// ============================================================
// NEW IN v4.4 (vs v4.3):
//   • SINGLE GROCERIES TAB: Replaced individual store tabs with a
//     single "Groceries" tab containing three columns:
//       Done (checkbox) | Store | Item
//
//   • ORGANIZED BY STORE: The Groceries tab is sorted alphabetically
//     by store, then by item, with distinct color coding per store.
//
//   • STORE RECOGNITION:
//     - In incoming messages, store can be indicated with square brackets
//       anywhere on an item (e.g. buy: [costco] granola bars).
//     - Words defined in the Stores tab of the Config sheet (and their
//       triggers) are recognized as stores without brackets anytime
//       buy: is used (e.g. buy: granola bars costco, buy: costco granola bars).
//     - Leading prepositions like "at" or "from" are cleanly stripped
//       (e.g. buy: granola bars from costco).
//     - Items with no specified store default to "General".
//
// NEW IN v4.3 (vs v4.2):
//   • Daily digest REINSTATED. runDaily() now sends two separate
//     emails at DIGEST_HOUR:
//       1. the gift reminder (unchanged — only fires when a
//          buy-by date falls inside GIFT_REMINDER_WINDOW_DAYS),
//       2. the full daily digest (TO DO, PROJECTS, GENERAL
//          NOTES, GIFT TRACKING, READ AND WATCH LIST).
//     Both go to DIGEST_EMAIL. No trigger changes needed —
//     setupTriggers() already schedules runDaily daily.
//     The digest sections already reflect the v4.1/v4.2 schema
//     (project subcategories, recipient/event gift split,
//     READ AND WATCH LIST with Category).
//
//   • WEEKDAYS ONLY. runDaily() now returns early on Saturday
//     and Sunday, so neither email sends on weekends. The
//     15-minute message-processing triggers are unaffected and
//     still run every day.
//
// NEW IN v4.2 (vs v4.1):
//   • SUBCATEGORIES via [brackets], for projects and groceries.
//
//     Groceries — a bracket names a STORE, per item:
//       buy: milk [costco], eggs, bread [trader joes]
//         → milk to Costco, eggs to the default store,
//           bread to Trader Joe's.
//       Bracket text is matched case-insensitively against the
//       Stores tab (store names AND their shorthand triggers),
//       so [tj] and [Trader Joes] both land on "Trader Joe's".
//       An unrecognized bracket becomes its own new store tab.
//
//     Projects — a bracket names a SUBCATEGORY:
//       App ideas: [note to self] add subcategories
//         → PROJECTS/App Ideas tab, subcategory "Note To Self".
//       Subcategory is its own column. Rows group by subcategory
//       (then by due date within a subcategory) and are color
//       coded by subcategory on dedicated project tabs.
//
//   • Project names are now matched case-insensitively and by
//     word ROOT (light stemming), so "app idea", "App Ideas",
//     and "APP IDEAS" all resolve to one project. The first
//     spelling already in the sheet wins as the display name.
//
//   • COLUMN CHANGES (manual migration required — insert the new
//     column by hand in existing sheets to preserve data):
//       PROJECTS tab:     Done | Project | Subcategory | Details
//                         | Due Date | Date Added   (was 5 cols)
//       Dedicated tabs:   Done | Subcategory | Details
//                         | Due Date | Date Added   (was 4 cols)
//
// NEW IN v4.1 (vs v4.0):
//   • Baby tracker removed entirely (feed/diaper/sleep routing,
//     the baby raw-data sheet, and the BABY SUMMARY tab).
//   • READING LIST tab renamed to READ AND WATCH LIST; "watch:"
//     added as a second routing keyword; new Category column
//     (book/article/show/movie/video, auto-detected); Due Date
//     column removed.
//   • Daily digest retired; replaced by a standalone gift-reminder
//     email (runs daily, fires when a gift's buy-by date is within
//     GIFT_REMINDER_WINDOW_DAYS).  [digest restored in v4.3]
//
// FROM v4 (vs v3.5):
//   • Personal config (sheet IDs, allowlist, stores, events)
//     now lives in a separate Google Sheet. The only thing you
//     edit in this file is CONFIG_SHEET_ID below.
//   • Phone-number allowlist REPLACES the "note to self" subject
//     trigger. Senders no longer need to type "note to self".
//     Messages from any allowlisted Google Voice number are
//     processed; everything else is ignored.
//   • Personal Config.js shim is removed.
//
// SETUP (do these once):
//   1. Make a copy of NoteToSelf_Config_Template.xlsx, import
//      to Google Sheets, fill in Settings/Stores/Events tabs.
//      Required: TODO_SHEET_ID, GROCERIES_SHEET_ID,
//      DIGEST_EMAIL (or blank), ALLOWLIST.
//   2. Set CONFIG_SHEET_ID below to your Config sheet ID.
//   3. Run initTodoSheet()  ONCE to create TO DO sheet tabs.
//   4. Run initGrocerySheet() ONCE to create the Groceries tab.
//   5. Run setupTriggers()   ONCE to install processing triggers.
//
// MESSAGE ROUTING:
//   to do: ...              → TO DO tab
//   buy: ...                → Grocery sheet (routed by store trigger)
//   to use: ...             → Foodstuff To Use tab
//   event: ...              → Google Calendar
//   gift: ...               → GIFT TRACKING tab
//   read: / watch: ...      → READ AND WATCH LIST tab
//   <word>: ...             → PROJECTS tab
//   (no colon)              → GENERAL NOTES tab
//   ...[bracket]...         → store (groceries) / subcategory (projects)
// ============================================================


// ============================================================
// REQUIRED CONFIGURATION
// Paste the ID of your Config Google Sheet below. This is the
// long string between /spreadsheets/d/ and /edit in the URL.
// Everything else is loaded from that sheet at runtime.
// ============================================================
const CONFIG_SHEET_ID = "PASTE_YOUR_CONFIG_SHEET_ID_HERE";


// ============================================================
// HARDCODED CONFIG — values that do NOT change per user.
// Keywords, tab names, the default store name, the processed
// label, and colors all live here. Personal values (sheet IDs,
// allowlist, store list, preset events) come from the Config
// Sheet at runtime and are merged into CONFIG by loadConfig_().
// ============================================================
const CONFIG = {

  // ---- Loaded from Config Sheet at runtime (Settings tab) ----
  TODO_SHEET_ID:               "",
  GROCERIES_SHEET_ID:          "",
  CALENDAR_ID:                 "primary",
  DIGEST_EMAIL:                "",
  DIGEST_HOUR:                 8,
  PROJECT_PROMOTION_THRESHOLD: 10,
  GIFT_PURCHASE_LEAD_DAYS:     21,
  GIFT_REMINDER_WINDOW_DAYS:   7,    // gift email fires when buy-by is within this many days
  ALLOWLIST:                   [],   // array of normalized 10-digit phone numbers

  // ---- Loaded from Config Sheet at runtime (Stores tab) ------
  STORES:                      [],

  // ---- Hardcoded routing keywords ----------------------------
  TODO_KEYWORD:        "to do:",
  GROCERIES_KEYWORD:   "buy:",
  TO_USE_KEYWORD:      "to use:",
  EVENT_KEYWORD:       "event:",
  READ_KEYWORD:        "read:",
  WATCH_KEYWORD:       "watch:",
  GIFT_KEYWORD:        "gift:",
  GIFT_KEYWORD_ALIASES: ["gifts:"],

  // ---- Hardcoded tab names -----------------------------------
  TODO_TAB:     "TO DO",
  PROJECTS_TAB: "PROJECTS",
  GENERAL_TAB:  "GENERAL NOTES",
  READ_TAB:     "READ AND WATCH LIST",
  GIFT_TAB:      "GIFT TRACKING",
  GROCERIES_TAB: "Groceries",

  // Default store name (must match a Store row in the Stores tab)
  GROCERIES_DEFAULT_STORE: "General",

  // Gmail label applied to processed message threads
  PROCESSED_LABEL: "note-to-self-processed",

  // ---- Hardcoded tab title colors ----------------------------
  TODO_COLOR:     "#e3f2fd",
  PROJECTS_COLOR: "#fce4ec",
  GENERAL_COLOR:   "#e8f5e9",
  GROCERIES_COLOR: "#c8e6c9",
  READ_COLOR:     "#e0f7fa",
  GIFT_COLOR:     "#e8eaf6",

  PROJECT_COLORS: [
    "#fff9c4","#f8bbd0","#c8e6c9","#bbdefb","#e1bee7",
    "#ffe0b2","#b2ebf2","#dcedc8","#f0f4c3","#d7ccc8",
  ],

  STORE_HEADER_COLORS: [
    "#fce4ec","#e8f5e9","#fff8e1","#e3f2fd","#f3e5f5",
    "#e0f2f1","#fff3e0","#e8eaf6",
  ],

  // Row colors for project SUBCATEGORIES (assigned in the order
  // subcategories first appear on a tab). Items with no
  // subcategory fall back to the plain alternating row colors.
  SUBCATEGORY_COLORS: [
    "#e1f5fe","#f1f8e9","#fff3e0","#fce4ec","#ede7f6",
    "#e0f2f1","#fbe9e7","#f9fbe7","#e8eaf6","#efebe9",
  ],

  GIFT_EVENT_COLORS: [
    "#ffe0b2","#b2ebf2","#c8e6c9","#f8bbd0","#e1bee7",
    "#fff9c4","#bbdefb","#dcedc8","#ffccbc","#b3e5fc",
  ],

  ROW_COLOR_ODD:    "#ffffff",
  ROW_COLOR_EVEN:   "#f5f5f5",
  HEADER_ROW_COLOR: "#b0bec5",
};


// Loaded from Config Sheet at runtime (Events tab).
// Falls back to empty if not configured.
let PRESET_EVENTS = [];


// ============================================================
// CONFIG SHEET LOADER
// Reads Settings / Stores / Events tabs and overlays values
// onto CONFIG. Call at the top of every entry point. Cached
// per script invocation via CONFIG_LOADED_.
// ============================================================
let CONFIG_LOADED_ = false;

function loadConfig_() {
  if (CONFIG_LOADED_) return;
  if (!CONFIG_SHEET_ID || CONFIG_SHEET_ID === "PASTE_YOUR_CONFIG_SHEET_ID_HERE") {
    throw new Error("CONFIG_SHEET_ID is not set. Open NoteToSelf.js and paste your config sheet ID at the top.");
  }

  const ss = SpreadsheetApp.openById(CONFIG_SHEET_ID);

  // ---- Settings tab: key/value pairs ----
  const settingsSheet = ss.getSheetByName("Settings");
  if (!settingsSheet) {
    throw new Error('Config sheet missing the "Settings" tab.');
  }
  const settingsData = settingsSheet.getDataRange().getValues();
  // Row 1 is the header (Key | Value | Notes); start at row 2.
  for (let i = 1; i < settingsData.length; i++) {
    const key = String(settingsData[i][0] || "").trim();
    let val = settingsData[i][1];
    if (!key) continue;
    if (key === "ALLOWLIST") {
      // Parse comma-separated phone numbers, normalize to last-10-digits.
      const raw = String(val || "").split(/[,;\n]/).map(s => s.trim()).filter(s => s);
      CONFIG.ALLOWLIST = raw.map(normalizePhoneNumber_).filter(s => s.length === 10);
    } else if (key === "DIGEST_HOUR" || key === "PROJECT_PROMOTION_THRESHOLD" || key === "GIFT_PURCHASE_LEAD_DAYS" || key === "GIFT_REMINDER_WINDOW_DAYS") {
      const n = parseInt(val);
      if (!isNaN(n)) CONFIG[key] = n;
    } else if (key in CONFIG) {
      // Treat blank as "keep default"
      if (val !== "" && val !== null && val !== undefined) CONFIG[key] = String(val).trim();
    }
  }

  // ---- Stores tab ----
  const storesSheet = ss.getSheetByName("Stores");
  if (storesSheet) {
    const storesData = storesSheet.getDataRange().getValues();
    const stores = [];
    for (let i = 1; i < storesData.length; i++) {
      const name = String(storesData[i][0] || "").trim();
      if (!name) continue;
      const triggers = String(storesData[i][1] || "")
        .split(",").map(s => s.trim()).filter(s => s);
      stores.push({ name: name, triggers: triggers });
    }
    if (stores.length) CONFIG.STORES = stores;
  }

  // ---- Events tab ----
  const eventsSheet = ss.getSheetByName("Events");
  if (eventsSheet) {
    const evData = eventsSheet.getDataRange().getValues();
    const events = [];
    for (let i = 1; i < evData.length; i++) {
      const name = String(evData[i][0] || "").trim();
      if (!name) continue;
      const entry = { name: name };
      const m = parseInt(evData[i][1]);
      const d = parseInt(evData[i][2]);
      const lead = parseInt(evData[i][3]);
      const approx = String(evData[i][4] || "").trim().toLowerCase();
      if (!isNaN(m) && m >= 1 && m <= 12) entry.month = m;
      if (!isNaN(d) && d >= 1 && d <= 31) entry.day = d;
      if (!isNaN(lead) && lead > 0) entry.purchaseLeadDays = lead;
      if (approx === "yes" || approx === "true") entry.approximate = true;
      events.push(entry);
    }
    PRESET_EVENTS = events;
  }

  CONFIG_LOADED_ = true;
  Logger.log(`Config loaded: ${CONFIG.ALLOWLIST.length} allowlist numbers, ${CONFIG.STORES.length} stores, ${PRESET_EVENTS.length} preset events.`);
}


// ============================================================
// PHONE NUMBER HELPERS
// ============================================================

// Normalize a phone number string to its last 10 digits (US format).
function normalizePhoneNumber_(s) {
  if (s == null) return "";
  return String(s).replace(/\D/g, "").slice(-10);
}

// Extract the sender's phone number from a Google Voice email subject.
// Subject format: "New text message from Note to self (xxx) xxx-xxxx"
// Returns the normalized 10-digit string, or null if not present.
function extractSenderFromSubject_(subject) {
  if (!subject) return null;
  const m = subject.match(/\((\d{3})\)\s*(\d{3})\s*[-.]?\s*(\d{4})/);
  if (m) return m[1] + m[2] + m[3];
  // Fallback: any 10-digit run
  const flat = subject.replace(/\D/g, "");
  if (flat.length >= 10) return flat.slice(-10);
  return null;
}

// Format a normalized 10-digit number as "(xxx) xxx-xxxx" (used to build
// the Gmail search query — must match the format Google Voice emits).
function formatPhoneForSubject_(num) {
  if (!num || num.length !== 10) return null;
  return `(${num.slice(0, 3)}) ${num.slice(3, 6)}-${num.slice(6)}`;
}

// Build the Gmail search query that catches every allowlisted sender.
// Returns null if the allowlist is empty.
function buildGmailQueryForAllowlist_() {
  if (!CONFIG.ALLOWLIST || !CONFIG.ALLOWLIST.length) return null;
  const subjectClauses = CONFIG.ALLOWLIST
    .map(formatPhoneForSubject_)
    .filter(s => s)
    .map(s => `subject:"${s}"`);
  if (!subjectClauses.length) return null;
  return `(${subjectClauses.join(" OR ")}) -label:${CONFIG.PROCESSED_LABEL}`;
}

// True if the given normalized number is on the allowlist.
function isAllowlisted_(normalizedNumber) {
  return !!normalizedNumber && CONFIG.ALLOWLIST.indexOf(normalizedNumber) !== -1;
}


// ============================================================
// MAIN DAILY FUNCTION: send the daily emails, weekdays only,
// at DIGEST_HOUR. Two separate emails, both to DIGEST_EMAIL:
//   1. gift reminder — only when a buy-by date falls inside
//      GIFT_REMINDER_WINDOW_DAYS (silent otherwise),
//   2. daily digest — full snapshot of the to-do sheet
//      (skipped when every tab is empty).
// Saturday and Sunday are skipped for both. The trigger still
// fires daily; the weekend check lives here.
// ============================================================
function runDaily() {
  loadConfig_();
  const day = new Date().getDay();   // 0 = Sunday, 6 = Saturday
  if (day === 0 || day === 6) {
    Logger.log("Weekend — skipping gift reminder and digest.");
    return;
  }
  sendGiftReminders();
  sendDailyDigest();
}


// ============================================================
// EVERY 15 MINS: clean checked items + process new messages
// 7am-10pm.
// ============================================================
function processHourly() {
  loadConfig_();
  cleanCheckedItems();

  const hour = new Date().getHours();
  if (hour < 7 || hour >= 22) return;
  processNewMessages();
}


// ============================================================
// EVERY 15 MINS: events-only path (runs 24/7).
// ============================================================
function processEventsOnly() {
  loadConfig_();
  const query = buildGmailQueryForAllowlist_();
  if (!query) {
    Logger.log("Allowlist empty — processEventsOnly skipping.");
    return;
  }
  const threads = GmailApp.search(query);
  if (threads.length === 0) return;

  const label = getOrCreateLabel(CONFIG.PROCESSED_LABEL);

  threads.forEach(thread => {
    let hasEvent = false;

    thread.getMessages().forEach(message => {
      if (!message.isUnread()) return;

      const sender = extractSenderFromSubject_(message.getSubject());
      if (!isAllowlisted_(sender)) return;

      const rawBody = message.getPlainBody() || "";
      const messageText = extractSmsContent(rawBody);
      if (!messageText) return;

      if (messageText.toLowerCase().includes(CONFIG.EVENT_KEYWORD.toLowerCase())) {
        const eventText = stripKeyword(messageText, CONFIG.EVENT_KEYWORD);
        createCalendarEventFromText(eventText, new Date(message.getDate()));
        Logger.log(`[Event] Created from: ${eventText}`);
        message.markRead();
        hasEvent = true;
      }
    });

    if (hasEvent) {
      const freshLabel = getOrCreateLabel(CONFIG.PROCESSED_LABEL);
      thread.addLabel(freshLabel);
      thread.moveToArchive();
    }
  });
}


// ============================================================
// Clean checked items from all tabs in the TO DO and grocery sheets.
// ============================================================
function cleanCheckedItems() {
  loadConfig_();

  // Grocery
  if (CONFIG.GROCERIES_SHEET_ID) {
    const grocerySS = SpreadsheetApp.openById(CONFIG.GROCERIES_SHEET_ID);
    // Every tab in the grocery sheet, not just configured stores —
    // brackets can create ad-hoc store tabs (v4.2).
    grocerySS.getSheets().forEach(s => cleanCheckedRowsFromSheet(grocerySS, s.getName(), 3));
    const groceriesSheet = grocerySS.getSheetByName(CONFIG.GROCERIES_TAB);
    if (groceriesSheet) {
      sortAndColorGroceriesSheet(groceriesSheet);
    }
  }

  // TO DO sheet
  if (CONFIG.TODO_SHEET_ID) {
    const todoSS = SpreadsheetApp.openById(CONFIG.TODO_SHEET_ID);
    [CONFIG.TODO_TAB, CONFIG.GENERAL_TAB, CONFIG.READ_TAB].forEach(tab => {
      cleanCheckedRowsFromSheet(todoSS, tab, 3);
    });

    // PROJECTS tab: clean + promote large projects + re-sort
    const projectSheet = todoSS.getSheetByName(CONFIG.PROJECTS_TAB);
    if (projectSheet) {
      const lastRow = projectSheet.getLastRow();
      if (lastRow >= 3) {
        let removed = 0;
        for (let r = lastRow; r >= 3; r--) {
          if (projectSheet.getRange(r, 1).getValue() === true) {
            projectSheet.deleteRow(r);
            removed++;
          }
        }
        if (removed > 0) {
          sortAndColorProjectSheet(projectSheet);
          Logger.log(`Removed ${removed} checked item(s) from PROJECTS.`);
        }
      }
      promoteProjectTabs(todoSS);
    }

    // Dedicated project tabs: clean, then delete tab if empty
    const systemTabNames = [
      CONFIG.TODO_TAB, CONFIG.PROJECTS_TAB, CONFIG.GENERAL_TAB,
      CONFIG.GIFT_TAB, CONFIG.READ_TAB
    ];
    todoSS.getSheets().forEach(sheet => {
      if (systemTabNames.indexOf(sheet.getName()) !== -1) return;
      const lr = sheet.getLastRow();
      if (lr >= 3) {
        let rem = 0;
        for (let r = lr; r >= 3; r--) {
          if (sheet.getRange(r, 1).getValue() === true) {
            sheet.deleteRow(r);
            rem++;
          }
        }
        if (rem > 0) {
          // Re-group + recolor by subcategory (v4.2)
          sortDedicatedProjectSheet(sheet);
          Logger.log(`Removed ${rem} checked item(s) from dedicated tab "${sheet.getName()}".`);
        }
      }
      if (sheet.getLastRow() < 3) {
        todoSS.deleteSheet(sheet);
        Logger.log(`Deleted empty project tab: "${sheet.getName()}".`);
      }
    });

    // Gift tab: clean + always re-sort (urgency may have changed)
    const giftSheet = todoSS.getSheetByName(CONFIG.GIFT_TAB);
    if (giftSheet) {
      const gLastRow = giftSheet.getLastRow();
      if (gLastRow >= 3) {
        let gRemoved = 0;
        for (let r = gLastRow; r >= 3; r--) {
          if (giftSheet.getRange(r, 1).getValue() === true) {
            giftSheet.deleteRow(r);
            gRemoved++;
          }
        }
        if (gRemoved > 0) Logger.log(`Removed ${gRemoved} checked item(s) from GIFT TRACKING.`);
      }
      sortAndColorGiftSheet(giftSheet);
    }
  }

  Logger.log("cleanCheckedItems complete.");
}


// ============================================================
// Remove checked rows from a single sheet tab (non-project tabs).
// ============================================================
function cleanCheckedRowsFromSheet(ss, sheetName, dataStartRow) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return;

  const lastRow = sheet.getLastRow();
  if (lastRow < dataStartRow) return;

  let removed = 0;
  for (let r = lastRow; r >= dataStartRow; r--) {
    if (sheet.getRange(r, 1).getValue() === true) {
      sheet.deleteRow(r);
      removed++;
    }
  }

  if (removed > 0) {
    recolorSheetRows(sheet, dataStartRow, sheet.getLastColumn());
    Logger.log(`Removed ${removed} checked item(s) from ${sheetName}.`);
  }
}


// ============================================================
// MAIN: Scan Gmail and route every type of message.
// Gmail filter is built from the allowlist; messages from any
// non-allowlisted number are ignored entirely.
// ============================================================
function processNewMessages() {
  loadConfig_();

  const query = buildGmailQueryForAllowlist_();
  if (!query) {
    Logger.log("Allowlist empty — processNewMessages skipping.");
    return;
  }

  const threads = GmailApp.search(query);
  if (threads.length === 0) {
    Logger.log("No new messages to process.");
    return;
  }

  const todoSS    = CONFIG.TODO_SHEET_ID    ? SpreadsheetApp.openById(CONFIG.TODO_SHEET_ID)    : null;
  const grocerySS = CONFIG.GROCERIES_SHEET_ID ? SpreadsheetApp.openById(CONFIG.GROCERIES_SHEET_ID) : null;
  const label     = getOrCreateLabel(CONFIG.PROCESSED_LABEL);

  threads.forEach(thread => {
    thread.getMessages().forEach(message => {
      if (!message.isUnread()) return;

      const sender = extractSenderFromSubject_(message.getSubject());
      if (!isAllowlisted_(sender)) return;

      const rawBody = message.getPlainBody() || "";
      const messageText = extractSmsContent(rawBody);
      if (!messageText) return;

      const messageDate = new Date(message.getDate());
      const lower = messageText.toLowerCase();

      // ─────────────── Foodstuff To Use ("to use:") ───────────────
      // Checked BEFORE groceries so "to use:" wins over any buy: in same message.
      if (lower.includes(CONFIG.TO_USE_KEYWORD.toLowerCase())) {
        const itemText = stripKeyword(messageText, CONFIG.TO_USE_KEYWORD);
        const useItems = itemText.split(",").map(p => p.trim()).filter(p => p);
        useItems.forEach(item => {
          const { itemText: cleanItem, dueDate } = extractDate(item);
          addFoodstuffItem(grocerySS, cleanItem, dueDate, messageDate);
          Logger.log(`Added foodstuff to use: ${cleanItem}` + (dueDate ? ` (use by ${dueDate})` : ""));
        });
        message.markRead();
        return;
      }

      // ─────────────── Groceries ───────────────
      if (lower.includes(CONFIG.GROCERIES_KEYWORD.toLowerCase())) {
        const itemText = stripKeyword(messageText, CONFIG.GROCERIES_KEYWORD);
        const groceryItems = parseGroceryItems(itemText);
        groceryItems.forEach(({ storeName, cleanItem }) => {
          addGroceryItemToSheet(grocerySS, storeName, cleanItem);
          Logger.log(`Added grocery [${storeName}]: ${cleanItem}`);
        });
        message.markRead();
        return;
      }

      // ─────────────── Calendar Event ───────────────
      if (lower.includes(CONFIG.EVENT_KEYWORD.toLowerCase())) {
        const eventText = stripKeyword(messageText, CONFIG.EVENT_KEYWORD);
        createCalendarEventFromText(eventText, messageDate);
        Logger.log(`Calendar event created from: ${eventText}`);
        message.markRead();
        return;
      }

      // ─────────────── To Do ───────────────
      if (lower.includes(CONFIG.TODO_KEYWORD.toLowerCase())) {
        const cleanText = stripKeyword(messageText, CONFIG.TODO_KEYWORD);
        const { itemText, dueDate } = extractDate(cleanText);
        addTodoItem(todoSS, itemText, dueDate);
        Logger.log(`Added to TO DO: ${itemText}`);
        message.markRead();
        return;
      }

      // ─────────────── Gift Tracking ───────────────
      const giftKw = matchKeywordWithAliases(lower, CONFIG.GIFT_KEYWORD, CONFIG.GIFT_KEYWORD_ALIASES);
      if (giftKw) {
        const giftText = stripKeyword(messageText, giftKw);
        processGiftMessage(todoSS, giftText, messageDate);
        Logger.log(`Gift item added from: ${giftText}`);
        message.markRead();
        return;
      }

      // ─────────────── Read & Watch List ───────────────
      if (lower.includes(CONFIG.READ_KEYWORD.toLowerCase()) || lower.includes(CONFIG.WATCH_KEYWORD.toLowerCase())) {
        const matchedReadKw = lower.includes(CONFIG.READ_KEYWORD.toLowerCase()) ? CONFIG.READ_KEYWORD : CONFIG.WATCH_KEYWORD;
        const readText = stripKeyword(messageText, matchedReadKw);
        processReadMessage(todoSS, readText, messageDate);
        Logger.log(`Read/Watch item added from: ${readText}`);
        message.markRead();
        return;
      }

      // ─────────────── Project (colon, not time/URL) ───────────────
      const colonMatch = messageText.match(/^(.*?):(?![\d\/])/);
      const colonIdx = colonMatch ? colonMatch[1].length : -1;
      if (colonIdx > 0) {
        const rawName = messageText.substring(0, colonIdx).trim();
        const rawDetails = messageText.substring(colonIdx + 1).trim();

        // [bracket] = subcategory. Look in the details first, then
        // fall back to a bracket on the project-name side.
        const fromDetails = extractBracketTag_(rawDetails);
        const fromName    = extractBracketTag_(rawName);
        const subcategory = fromDetails.tag || fromName.tag;

        // Case-insensitive + root matching folds "app idea",
        // "App Ideas" and "APP IDEAS" into one project.
        const projectName = resolveProjectName_(todoSS, fromName.cleanText);

        const { itemText: cleanDetails, dueDate } = extractDate(fromDetails.cleanText);
        const addedDate = Utilities.formatDate(messageDate, Session.getScriptTimeZone(), "MM/dd/yy");
        addProjectItem(todoSS, projectName, subcategory, cleanDetails, dueDate, addedDate);
        Logger.log(`Added to PROJECTS [${projectName}]` +
          (subcategory ? ` <${subcategory}>` : "") + `: ${cleanDetails}`);
        message.markRead();
        return;
      }

      // ─────────────── General (no colon) ───────────────
      const { itemText: cleanGeneral, dueDate: generalDue } = extractDate(messageText);
      addGeneralItem(todoSS, cleanGeneral, generalDue);
      Logger.log(`Added to GENERAL NOTES: ${cleanGeneral}`);
      message.markRead();
    });

    thread.addLabel(label);
    thread.moveToArchive();
  });

  Logger.log("processNewMessages complete.");
}


// ============================================================
// ────────────────────────────────────────────────────────────
// EVERYTHING BELOW IS LARGELY PORTED FROM v3.5 — calendar event
// parsing, TO DO / GENERAL / PROJECTS / GIFT / READING-LIST
// handling, grocery routing, digest, sheet utilities.
// ────────────────────────────────────────────────────────────
// ============================================================


// ============================================================
// CALENDAR: Create a Google Calendar event from text.
// ============================================================
function createCalendarEventFromText(text, messageDate) {
  const reminderMatch = text.match(/\s*reminders?:\s*(.*)$/i);
  const reminderPart = reminderMatch ? reminderMatch[1].trim() : "";
  let workingText = reminderMatch ? text.substring(0, reminderMatch.index).trim() : text.trim();

  let durationMins = 60;
  const durationMatch = workingText.match(/\s*duration:\s*([\d.]+\s*(?:min(?:ute)?s?|hr?s?|hour?s?))/i);
  if (durationMatch) {
    durationMins = parseDuration(durationMatch[1]);
    workingText = workingText.replace(durationMatch[0], '').trim();
  }

  let eventNote = "";
  const noteMatch = workingText.match(/\s*note:\s*(.+)$/i);
  if (noteMatch) {
    eventNote = noteMatch[1].trim();
    workingText = workingText.substring(0, noteMatch.index).trim();
  }

  const recurrence = parseRecurrencePattern(workingText);
  if (recurrence) workingText = recurrence.cleanText;

  let eventDate, description;
  if (recurrence && recurrence.startDate && !isNaN(recurrence.startDate.getTime())) {
    const result = parseTimeAndDescription(workingText, recurrence.startDate);
    eventDate = result.eventDate;
    description = result.description;
  } else {
    const result = parseEventDateTime(workingText, messageDate);
    eventDate = result.eventDate;
    description = result.description;
  }

  if (!eventDate || isNaN(eventDate.getTime())) {
    Logger.log(`Could not parse datetime from: ${text}`);
    return;
  }

  const endDate = new Date(eventDate.getTime() + durationMins * 60 * 1000);
  const calendar = CalendarApp.getCalendarById(CONFIG.CALENDAR_ID)
    || CalendarApp.getDefaultCalendar();
  let event;

  if (recurrence) {
    const rec = CalendarApp.newRecurrence();
    let rule;
    switch (recurrence.type) {
      case 'daily':    rule = rec.addDailyRule(); break;
      case 'weekly':   rule = rec.addWeeklyRule(); break;
      case 'biweekly': rule = rec.addWeeklyRule().interval(2); break;
      case 'monthly':  rule = rec.addMonthlyRule(); break;
    }
    if (recurrence.endDate && rule) {
      const inclusiveEnd = new Date(recurrence.endDate);
      inclusiveEnd.setDate(inclusiveEnd.getDate() + 1);
      rule.until(inclusiveEnd);
    }
    const seriesOptions = eventNote ? { description: eventNote } : {};
    event = calendar.createEventSeries(description || "Event", eventDate, endDate, rec, seriesOptions);
  } else {
    const eventOptions = eventNote ? { description: eventNote } : {};
    event = calendar.createEvent(description || "Event", eventDate, endDate, eventOptions);
  }

  logEventToGeneralTab(description || "Event", eventDate);

  const noReminder = /no\s*reminder/i.test(reminderPart);
  if (!noReminder) {
    try { event.addPopupReminder(0); } catch (e) { }
    if (reminderPart) {
      parseReminderSpec(reminderPart, eventDate, messageDate).forEach(mins => {
        const capped = Math.min(mins, 40320);
        if (capped > 0) { try { event.addPopupReminder(capped); } catch (e) { } }
      });
    }
  }
}


// ============================================================
// CALENDAR helpers (unchanged from v3.5)
// ============================================================
function parseTimeAndDescription(text, baseDate) {
  let workingText = text;
  let hour = 9, minute = 0;

  if (/\bnoon\b/i.test(workingText)) {
    hour = 12; minute = 0;
    workingText = workingText.replace(/\bnoon\b/i, ' ').trim();
  } else if (/\bmidnight\b/i.test(workingText)) {
    hour = 0; minute = 0;
    workingText = workingText.replace(/\bmidnight\b/i, ' ').trim();
  } else {
    const tMatch = workingText.match(/\b(\d{1,2})(?::(\d{2}))?\s*(am|pm)\b/i);
    if (tMatch) {
      hour = parseInt(tMatch[1]);
      minute = tMatch[2] ? parseInt(tMatch[2]) : 0;
      if (tMatch[3].toLowerCase() === 'pm' && hour !== 12) hour += 12;
      if (tMatch[3].toLowerCase() === 'am' && hour === 12) hour = 0;
      workingText = workingText.replace(tMatch[0], ' ').trim();
    } else {
      const t24 = workingText.match(/\b(\d{1,2}):(\d{2})\b/);
      if (t24) {
        hour = parseInt(t24[1]);
        minute = parseInt(t24[2]);
        workingText = workingText.replace(t24[0], ' ').trim();
      }
    }
  }

  const description = workingText.replace(/\bat\b/gi, '').replace(/\s{2,}/g, ' ').trim() || "Event";
  const eventDate = new Date(
    baseDate.getFullYear(), baseDate.getMonth(), baseDate.getDate(),
    hour, minute, 0
  );
  return { eventDate, description };
}

function parseEventDateTime(text, fallbackDate) {
  let workingText = text;
  const now = fallbackDate || new Date();
  let year, month, day;

  const slashDate = workingText.match(/\b(\d{1,2})\/(\d{1,2})(?:\/(\d{2,4}))?\b/);
  if (slashDate) {
    month = parseInt(slashDate[1]) - 1;
    day = parseInt(slashDate[2]);
    year = slashDate[3]
      ? (slashDate[3].length === 2 ? 2000 + parseInt(slashDate[3]) : parseInt(slashDate[3]))
      : now.getFullYear();
    workingText = workingText.replace(slashDate[0], ' ').trim();
  }

  if (month === undefined) {
    const monthPattern = /\b(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:tember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s+(\d{1,2})(?:st|nd|rd|th)?(?:\s+(\d{4}))?\b/i;
    const mMatch = workingText.match(monthPattern);
    if (mMatch) {
      const monthMap = { jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5, jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11 };
      month = monthMap[mMatch[1].toLowerCase().substring(0, 3)];
      day = parseInt(mMatch[2]);
      year = mMatch[3] ? parseInt(mMatch[3]) : now.getFullYear();
      workingText = workingText.replace(mMatch[0], ' ').trim();
    }
  }

  let defaultHour = 9;
  if (month === undefined) {
    if (/\btonight\b/i.test(workingText)) {
      month = now.getMonth(); day = now.getDate(); year = now.getFullYear();
      defaultHour = 20;
      workingText = workingText.replace(/\btonight\b/i, ' ').trim();
    } else if (/\btoday\b/i.test(workingText)) {
      month = now.getMonth(); day = now.getDate(); year = now.getFullYear();
      workingText = workingText.replace(/\btoday\b/i, ' ').trim();
    } else if (/\btomorrow\b/i.test(workingText)) {
      const t = new Date(now); t.setDate(t.getDate() + 1);
      month = t.getMonth(); day = t.getDate(); year = t.getFullYear();
      workingText = workingText.replace(/\btomorrow\b/i, ' ').trim();
    }
  }

  if (month === undefined) {
    const weekdays = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'];
    const wMatch = workingText.match(/\b(next\s+)?(sunday|monday|tuesday|wednesday|thursday|friday|saturday)\b/i);
    if (wMatch) {
      const targetDay = weekdays.indexOf(wMatch[2].toLowerCase());
      const isNext = /next/i.test(wMatch[1] || '');
      const d = new Date(now);
      let ahead = targetDay - d.getDay();
      if (ahead <= 0 || isNext) ahead += 7;
      d.setDate(d.getDate() + ahead);
      month = d.getMonth(); day = d.getDate(); year = d.getFullYear();
      workingText = workingText.replace(wMatch[0], ' ').trim();
    }
  }

  if (month === undefined) {
    const t = new Date(now); t.setDate(t.getDate() + 1);
    month = t.getMonth(); day = t.getDate(); year = t.getFullYear();
  }

  let hour = defaultHour || 9, minute = 0;
  if (/\bnoon\b/i.test(workingText)) {
    hour = 12; minute = 0;
    workingText = workingText.replace(/\bnoon\b/i, ' ').trim();
  } else if (/\bmidnight\b/i.test(workingText)) {
    hour = 0; minute = 0;
    workingText = workingText.replace(/\bmidnight\b/i, ' ').trim();
  } else {
    const tMatch = workingText.match(/\b(\d{1,2})(?::(\d{2}))?\s*(am|pm)\b/i);
    if (tMatch) {
      hour = parseInt(tMatch[1]);
      minute = tMatch[2] ? parseInt(tMatch[2]) : 0;
      if (tMatch[3].toLowerCase() === 'pm' && hour !== 12) hour += 12;
      if (tMatch[3].toLowerCase() === 'am' && hour === 12) hour = 0;
      workingText = workingText.replace(tMatch[0], ' ').trim();
    } else {
      const t24 = workingText.match(/\b(\d{1,2}):(\d{2})\b/);
      if (t24) {
        hour = parseInt(t24[1]);
        minute = parseInt(t24[2]);
        workingText = workingText.replace(t24[0], ' ').trim();
      }
    }
  }

  const description = workingText.replace(/\bat\b/gi, '').replace(/\s{2,}/g, ' ').trim() || "Event";
  const eventDate = new Date(year, month, day, hour, minute, 0);
  return { eventDate, description };
}

function parseRecurrencePattern(text) {
  const lower = text.toLowerCase();
  let type = null;

  if (/\bbiweekly\b|\bevery\s+2\s+weeks?\b|\bevery\s+other\s+week\b/.test(lower)) type = 'biweekly';
  else if (/\bweekly\b|\bevery\s+week\b/.test(lower)) type = 'weekly';
  else if (/\bdaily\b|\bevery\s+day\b/.test(lower)) type = 'daily';
  else if (/\bmonthly\b|\bevery\s+month\b/.test(lower)) type = 'monthly';

  if (!type) return null;

  let startDate = null, endDate = null, cleanText = text;
  const fromToMatch = text.match(/\bfrom\s+(\d{1,2}\/\d{1,2}(?:\/\d{2,4})?)\s+to\s+(\d{1,2}\/\d{1,2}(?:\/\d{2,4})?)\b/i);
  if (fromToMatch) {
    startDate = parseSlashDate(fromToMatch[1]);
    endDate   = parseSlashDate(fromToMatch[2]);
    cleanText = cleanText.replace(fromToMatch[0], '').trim();
  } else {
    const toMatch = text.match(/\bto\s+(\d{1,2}\/\d{1,2}(?:\/\d{2,4})?)\b/i);
    if (toMatch) {
      endDate = parseSlashDate(toMatch[1]);
      cleanText = cleanText.replace(toMatch[0], '').trim();
    }
  }

  cleanText = cleanText
    .replace(/\bbiweekly\b|\bevery\s+2\s+weeks?\b|\bevery\s+other\s+week\b/i, '')
    .replace(/\bweekly\b|\bevery\s+week\b/i, '')
    .replace(/\bdaily\b|\bevery\s+day\b/i, '')
    .replace(/\bmonthly\b|\bevery\s+month\b/i, '')
    .replace(/\s{2,}/g, ' ').trim();

  return { type, startDate, endDate, cleanText };
}

function parseSlashDate(str) {
  const parts = str.split('/');
  const m = parseInt(parts[0]) - 1;
  const d = parseInt(parts[1]);
  const y = parts[2]
    ? (parts[2].length === 2 ? 2000 + parseInt(parts[2]) : parseInt(parts[2]))
    : new Date().getFullYear();
  return new Date(y, m, d, 0, 0, 0);
}

function parseDuration(text) {
  const match = text.match(/([\d.]+)\s*(min(?:ute)?s?|hr?s?|hour?s?)/i);
  if (!match) return 60;
  const val = parseFloat(match[1]);
  const unit = match[2].toLowerCase();
  if (/^min/.test(unit)) return Math.round(val);
  if (/^h/.test(unit)) return Math.round(val * 60);
  return 60;
}

function parseReminderSpec(reminderText, eventDate, now) {
  const minutesList = [];
  const minsUntilEvent = (eventDate.getTime() - (now || new Date()).getTime()) / 60000;
  const parts = reminderText.split(/,|\band\b/i).map(p => p.trim()).filter(p => p);

  parts.forEach(part => {
    const lower = part.toLowerCase().trim();
    if (/\bweekly\b/.test(lower)) {
      const interval = 7 * 24 * 60;
      for (let m = interval; m < minsUntilEvent; m += interval) minutesList.push(Math.round(m));
      return;
    }
    if (/\bdaily\b/.test(lower)) {
      const interval = 24 * 60;
      for (let m = interval; m < minsUntilEvent; m += interval) minutesList.push(Math.round(m));
      return;
    }
    const match = part.match(/(\d+(?:\.\d+)?)\s*(min(?:ute)?s?|hr?s?|hour?s?|day?s?|week?s?)/i);
    if (match) {
      const val = parseFloat(match[1]);
      const unit = match[2].toLowerCase();
      let mins = 0;
      if (/^min/.test(unit)) mins = val;
      else if (/^h/.test(unit)) mins = val * 60;
      else if (/^d/.test(unit)) mins = val * 24 * 60;
      else if (/^w/.test(unit)) mins = val * 7 * 24 * 60;
      if (mins > 0) minutesList.push(Math.round(mins));
    }
  });

  return minutesList;
}


// ============================================================
// TO DO / GENERAL / PROJECTS — unchanged from v3.5
// ============================================================
function addTodoItem(ss, itemText, dueDate) {
  const sheet = getOrCreateSimpleTab(ss, CONFIG.TODO_TAB, CONFIG.TODO_COLOR, ["Done", "Item", "Due Date"], 3);
  sheet.appendRow([false, itemText, dueDate || ""]);
  sortTodoSheet(sheet);
  recolorSheetRows(sheet, 3, 3);
}

function sortTodoSheet(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return;
  const dataRange = sheet.getRange(3, 1, lastRow - 2, 3);
  const data = dataRange.getValues();
  data.sort((a, b) => {
    const aDate = a[2] ? new Date(a[2]) : null;
    const bDate = b[2] ? new Date(b[2]) : null;
    if (!aDate && !bDate) return 0;
    if (!aDate) return 1;
    if (!bDate) return -1;
    return aDate - bDate;
  });
  dataRange.setValues(data);
}

function addGeneralItem(ss, itemText, dueDate) {
  const sheet = getOrCreateSimpleTab(ss, CONFIG.GENERAL_TAB, CONFIG.GENERAL_COLOR, ["Done", "Item", "Due Date"], 3);
  sheet.appendRow([false, itemText, dueDate || ""]);
  recolorSheetRows(sheet, 3, 3);
}

// ============================================================
// SUBCATEGORY / ROOT-MATCHING UTILITIES (new in v4.2)
// ============================================================

// Pull the first [bracketed] tag out of a string.
// Returns { tag, cleanText } — tag is "" when there is no bracket.
// "milk [costco]"            → { tag:"costco",       cleanText:"milk" }
// "[note to self] add subs"  → { tag:"note to self", cleanText:"add subs" }
function extractBracketTag_(text) {
  const s = String(text || "");
  const m = s.match(/\[([^\]]*)\]/);
  if (!m) return { tag: "", cleanText: s.trim() };
  const tag = m[1].trim();
  const cleanText = (s.slice(0, m.index) + s.slice(m.index + m[0].length))
    .replace(/\s{2,}/g, " ")
    .replace(/\s+([,.;:!?])/g, "$1")
    .trim();
  return { tag: tag, cleanText: cleanText };
}

function titleCase_(s) {
  return String(s || "").trim().toLowerCase().replace(/\b\w/g, c => c.toUpperCase());
}

// Light stemmer: enough to fold plurals and common verb endings
// so "idea"/"ideas", "write"/"writing", "plan"/"planning" match.
// Deliberately conservative — output is only ever used as a
// grouping KEY, never shown to the user.
function stemWord_(w) {
  let x = String(w || "").toLowerCase().replace(/[^a-z0-9]/g, "");
  if (x.length <= 3) return x;

  if (/ies$/.test(x))                          x = x.slice(0, -3) + "y";
  else if (/(ss|us|is)$/.test(x))              { /* keep: class, status, analysis */ }
  else if (/(ches|shes|sses|xes|zes)$/.test(x)) x = x.slice(0, -2);
  else if (/ing$/.test(x) && x.length > 5)     x = x.slice(0, -3);
  else if (/ed$/.test(x)  && x.length > 4)     x = x.slice(0, -2);
  else if (/s$/.test(x))                       x = x.slice(0, -1);

  // running → runn → run
  if (x.length > 3 && /([bdfglmnprt])\1$/.test(x)) x = x.slice(0, -1);
  // write → writ, so it matches writing → writ
  if (x.length > 3 && /e$/.test(x)) x = x.slice(0, -1);
  return x;
}

// Normalized grouping key for a project name.
// "App Ideas", "app idea", "APP  IDEAS" → "app idea"
function projectKey_(name) {
  return String(name || "")
    .toLowerCase()
    .split(/[\s\-_/]+/)
    .filter(w => w)
    .map(stemWord_)
    .filter(w => w)
    .join(" ");
}

// Same idea, for subcategory tags: "Note To Self" ≡ "note to self".
function subcategoryKey_(tag) {
  return projectKey_(tag);
}

// Find the canonical display name for a project. If any dedicated
// tab or any existing PROJECTS row already uses a name with the
// same root key, reuse THAT spelling so everything clusters
// together. Otherwise title-case the incoming name.
function resolveProjectName_(ss, rawName) {
  const key = projectKey_(rawName);
  if (!key) return titleCase_(rawName);

  const tabNames = ss.getSheets().map(s => s.getName());
  for (const n of tabNames) {
    if (isSystemTab(n)) continue;
    if (projectKey_(n) === key) return n;
  }

  const projectSheet = ss.getSheetByName(CONFIG.PROJECTS_TAB);
  if (projectSheet && projectSheet.getLastRow() >= 3) {
    const names = projectSheet.getRange(3, 2, projectSheet.getLastRow() - 2, 1).getValues();
    for (const row of names) {
      const n = String(row[0] || "").trim();
      if (n && projectKey_(n) === key) return n;
    }
  }

  return titleCase_(rawName);
}

// Reuse an existing spelling of a subcategory already present in
// column `subcatCol` of `sheet`, so "[note to self]" and
// "[Note to Self]" don't produce two separate color groups.
function resolveSubcategoryName_(sheet, subcatCol, rawTag) {
  const tag = String(rawTag || "").trim();
  if (!tag) return "";
  const key = subcategoryKey_(tag);
  const lastRow = sheet.getLastRow();
  if (lastRow >= 3) {
    const existing = sheet.getRange(3, subcatCol, lastRow - 2, 1).getValues();
    for (const row of existing) {
      const n = String(row[0] || "").trim();
      if (n && subcategoryKey_(n) === key) return n;
    }
  }
  return titleCase_(tag);
}

// Map subcategory → color, assigned in first-appearance order.
// Blank subcategory returns "" (caller falls back to zebra rows).
function buildSubcategoryColorMap_(values) {
  const map = {};
  const order = [];
  values.forEach(v => {
    const key = subcategoryKey_(v);
    if (!key) return;
    if (!map.hasOwnProperty(key)) {
      map[key] = CONFIG.SUBCATEGORY_COLORS[order.length % CONFIG.SUBCATEGORY_COLORS.length];
      order.push(key);
    }
  });
  return map;
}


// ============================================================
// PROJECTS
// ============================================================
function addProjectItem(ss, projectName, subcategory, details, dueDate, addedDate) {
  const dedicated = ss.getSheetByName(projectName);
  if (dedicated && !isSystemTab(projectName)) {
    const subcat = resolveSubcategoryName_(dedicated, 2, subcategory);
    dedicated.appendRow([false, subcat, details, dueDate || "", addedDate || ""]);
    sortDedicatedProjectSheet(dedicated);
  } else {
    const sheet = getOrCreateProjectsTab(ss);
    const subcat = resolveSubcategoryName_(sheet, 3, subcategory);
    sheet.appendRow([false, projectName, subcat, details, dueDate || "", addedDate || ""]);
    sortAndColorProjectSheet(sheet);
  }
}

// Shared PROJECTS tab (6 cols: Done | Project | Subcategory |
// Details | Due Date | Date Added).
// Sort: project → subcategory → due date.
// Color: the ROW carries the project color (so projects stay
// visually separable), while the Subcategory CELL carries the
// subcategory color.
function sortAndColorProjectSheet(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return;

  const dataRange = sheet.getRange(3, 1, lastRow - 2, 6);
  const data = dataRange.getValues();

  data.sort((a, b) => {
    const pa = projectKey_(a[1]), pb = projectKey_(b[1]);
    if (pa !== pb) return pa < pb ? -1 : 1;
    const sa = subcategoryKey_(a[2]), sb = subcategoryKey_(b[2]);
    if (sa !== sb) {
      if (!sa) return 1;          // un-subcategorized items last
      if (!sb) return -1;
      return sa < sb ? -1 : 1;
    }
    const da = a[4] ? new Date(a[4]) : null;
    const db = b[4] ? new Date(b[4]) : null;
    if (!da && !db) return 0;
    if (!da) return 1;
    if (!db) return -1;
    return da - db;
  });
  dataRange.setValues(data);

  // Project colors (row background)
  const projectColorMap = {};
  const projectOrder = [];
  data.forEach(row => {
    const key = projectKey_(row[1]);
    if (!key) return;
    if (!projectColorMap.hasOwnProperty(key)) {
      projectColorMap[key] = CONFIG.PROJECT_COLORS[projectOrder.length % CONFIG.PROJECT_COLORS.length];
      projectOrder.push(key);
    }
  });

  // Subcategory colors (Subcategory cell background)
  const subColorMap = buildSubcategoryColorMap_(data.map(r => r[2]));

  const rowBgs = [];
  const subBgs = [];
  data.forEach(row => {
    const pColor = projectColorMap[projectKey_(row[1])] || CONFIG.ROW_COLOR_ODD;
    rowBgs.push([pColor, pColor, pColor, pColor, pColor, pColor]);
    const sKey = subcategoryKey_(row[2]);
    subBgs.push([sKey && subColorMap[sKey] ? subColorMap[sKey] : pColor]);
  });
  dataRange.setBackgrounds(rowBgs);
  sheet.getRange(3, 3, data.length, 1).setBackgrounds(subBgs);

  sheet.getRange(3, 1, lastRow - 2, 1)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
}

function isSystemTab(name) {
  return [
    CONFIG.TODO_TAB, CONFIG.PROJECTS_TAB, CONFIG.GENERAL_TAB,
    CONFIG.GIFT_TAB, CONFIG.READ_TAB
  ].indexOf(name) !== -1;
}

function promoteProjectTabs(ss) {
  const projectSheet = ss.getSheetByName(CONFIG.PROJECTS_TAB);
  if (!projectSheet || projectSheet.getLastRow() < 3) return;
  const data = projectSheet.getRange(3, 1, projectSheet.getLastRow() - 2, 6).getValues();

  // Count by ROOT key so "app idea" and "App Ideas" count together.
  const counts = {};
  const displayName = {};
  data.forEach(row => {
    if (row[0] !== true && row[1]) {
      const name = String(row[1]).trim();
      const key = projectKey_(name);
      if (!key) return;
      counts[key] = (counts[key] || 0) + 1;
      if (!displayName[key]) displayName[key] = name;   // first spelling wins
    }
  });

  let anyMoved = false;
  Object.keys(counts).forEach(key => {
    if (counts[key] <= CONFIG.PROJECT_PROMOTION_THRESHOLD) return;
    const projectName = displayName[key];
    if (!ss.getSheetByName(projectName)) createProjectTab(ss, projectName);
    const moved = moveProjectRowsToTab(projectSheet, key, ss.getSheetByName(projectName));
    if (moved > 0) anyMoved = true;
  });
  if (anyMoved) sortAndColorProjectSheet(projectSheet);
}

function createProjectTab(ss, projectName) {
  const existing = ss.getSheets().filter(s => !isSystemTab(s.getName())).length;
  const tabColor = CONFIG.PROJECT_COLORS[existing % CONFIG.PROJECT_COLORS.length];
  const sheet = ss.insertSheet(projectName);

  const titleRange = sheet.getRange(1, 1, 1, 5);
  titleRange.merge();
  titleRange.setValue(projectName);
  titleRange.setBackground(tabColor);
  titleRange.setFontWeight("bold");
  titleRange.setFontSize(14);
  titleRange.setHorizontalAlignment("center");
  titleRange.setVerticalAlignment("middle");
  sheet.setRowHeight(1, 40);

  const headerRange = sheet.getRange(2, 1, 1, 5);
  headerRange.setValues([["Done", "Subcategory", "Details", "Due Date", "Date Added"]]);
  headerRange.setBackground(CONFIG.HEADER_ROW_COLOR);
  headerRange.setFontWeight("bold");

  sheet.setColumnWidth(1, 60);
  sheet.setColumnWidth(2, 160);
  sheet.setColumnWidth(3, 420);
  sheet.setColumnWidth(4, 120);
  sheet.setColumnWidth(5, 110);
  sheet.setFrozenRows(2);
  sheet.setTabColor(tabColor);
  return sheet;
}

// `projectKey` is a ROOT key (from projectKey_), so every spelling
// variant of the project gets swept into the dedicated tab.
function moveProjectRowsToTab(projectSheet, projectKey, dedicatedSheet) {
  const lastRow = projectSheet.getLastRow();
  if (lastRow < 3) return 0;
  const data = projectSheet.getRange(3, 1, lastRow - 2, 6).getValues();
  const toMove = [];
  const toDelete = [];
  data.forEach((row, idx) => {
    if (projectKey_(row[1]) === projectKey) {
      // Done | Subcategory | Details | Due Date | Date Added
      toMove.push([row[0], row[2], row[3], row[4], row[5]]);
      toDelete.push(idx + 3);
    }
  });
  if (toMove.length === 0) return 0;
  toMove.forEach(row => dedicatedSheet.appendRow(row));
  for (let i = toDelete.length - 1; i >= 0; i--) projectSheet.deleteRow(toDelete[i]);
  sortDedicatedProjectSheet(dedicatedSheet);
  return toMove.length;
}

// Dedicated project tab (5 cols: Done | Subcategory | Details |
// Due Date | Date Added).
// Sort: subcategory → due date. Color: one band per subcategory.
function sortDedicatedProjectSheet(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return;
  const numDataRows = lastRow - 2;
  const dataRange = sheet.getRange(3, 1, numDataRows, 5);
  const data = dataRange.getValues();

  data.sort((a, b) => {
    const sa = subcategoryKey_(a[1]), sb = subcategoryKey_(b[1]);
    if (sa !== sb) {
      if (!sa) return 1;          // un-subcategorized items last
      if (!sb) return -1;
      return sa < sb ? -1 : 1;
    }
    const aDate = a[3] ? new Date(a[3]) : null;
    const bDate = b[3] ? new Date(b[3]) : null;
    if (!aDate && !bDate) return 0;
    if (!aDate) return 1;
    if (!bDate) return -1;
    return aDate - bDate;
  });
  dataRange.setValues(data);

  const subColorMap = buildSubcategoryColorMap_(data.map(r => r[1]));
  const bgs = data.map((row, i) => {
    const key = subcategoryKey_(row[1]);
    const color = (key && subColorMap[key])
      ? subColorMap[key]
      : ((i % 2 === 0) ? CONFIG.ROW_COLOR_ODD : CONFIG.ROW_COLOR_EVEN);
    return [color, color, color, color, color];
  });
  dataRange.setBackgrounds(bgs);

  sheet.getRange(3, 1, numDataRows, 1)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
}


// ============================================================
// SHEET UTILITIES (mostly unchanged from v3.5)
// ============================================================
function getOrCreateSimpleTab(ss, tabName, tabColor, headers, numCols) {
  let sheet = ss.getSheetByName(tabName);
  if (!sheet) {
    sheet = ss.insertSheet(tabName);
    const titleRange = sheet.getRange(1, 1, 1, numCols);
    titleRange.merge();
    titleRange.setValue(tabName);
    titleRange.setBackground(tabColor);
    titleRange.setFontWeight("bold");
    titleRange.setFontSize(14);
    titleRange.setHorizontalAlignment("center");
    titleRange.setVerticalAlignment("middle");
    sheet.setRowHeight(1, 40);

    const headerRange = sheet.getRange(2, 1, 1, numCols);
    headerRange.setValues([headers]);
    headerRange.setBackground(CONFIG.HEADER_ROW_COLOR);
    headerRange.setFontWeight("bold");

    sheet.setColumnWidth(1, 60);
    sheet.setColumnWidth(2, 380);
    sheet.setColumnWidth(3, 120);
    sheet.setFrozenRows(2);
    sheet.setTabColor(tabColor);
  }
  return sheet;
}

function getOrCreateProjectsTab(ss) {
  let sheet = ss.getSheetByName(CONFIG.PROJECTS_TAB);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.PROJECTS_TAB);
    const titleRange = sheet.getRange(1, 1, 1, 6);
    titleRange.merge();
    titleRange.setValue(CONFIG.PROJECTS_TAB);
    titleRange.setBackground(CONFIG.PROJECTS_COLOR);
    titleRange.setFontWeight("bold");
    titleRange.setFontSize(14);
    titleRange.setHorizontalAlignment("center");
    titleRange.setVerticalAlignment("middle");
    sheet.setRowHeight(1, 40);
    const headerRange = sheet.getRange(2, 1, 1, 6);
    headerRange.setValues([["Done", "Project", "Subcategory", "Details", "Due Date", "Date Added"]]);
    headerRange.setBackground(CONFIG.HEADER_ROW_COLOR);
    headerRange.setFontWeight("bold");
    sheet.setColumnWidth(1, 60);
    sheet.setColumnWidth(2, 160);
    sheet.setColumnWidth(3, 150);
    sheet.setColumnWidth(4, 340);
    sheet.setColumnWidth(5, 120);
    sheet.setColumnWidth(6, 110);
    sheet.setFrozenRows(2);
    sheet.setTabColor(CONFIG.PROJECTS_COLOR);
  }
  return sheet;
}

function initTodoSheet() {
  loadConfig_();
  const ss = SpreadsheetApp.openById(CONFIG.TODO_SHEET_ID);
  getOrCreateSimpleTab(ss, CONFIG.TODO_TAB, CONFIG.TODO_COLOR, ["Done", "Item", "Due Date"], 3);
  getOrCreateProjectsTab(ss);
  getOrCreateSimpleTab(ss, CONFIG.GENERAL_TAB, CONFIG.GENERAL_COLOR, ["Done", "Item", "Due Date"], 3);
  getOrCreateGiftTab(ss);
  getOrCreateReadTab(ss);

  const defaultSheet = ss.getSheetByName("Sheet1");
  if (defaultSheet && defaultSheet.getLastRow() === 0) ss.deleteSheet(defaultSheet);
  Logger.log("TO DO sheet initialized.");
}

function applyTabTitleFormat(sheet, title, color, numCols) {
  const titleRange = sheet.getRange(1, 1, 1, numCols);
  titleRange.merge();
  titleRange.setValue(title);
  titleRange.setBackground(color);
  titleRange.setFontWeight("bold");
  titleRange.setFontSize(14);
  titleRange.setHorizontalAlignment("center");
  titleRange.setVerticalAlignment("middle");
  sheet.setRowHeight(1, 40);
  sheet.setTabColor(color);
  sheet.setFrozenRows(2);
}

function applyHeaderRowFormat(sheet, numCols) {
  sheet.getRange(2, 1, 1, numCols)
    .setBackground(CONFIG.HEADER_ROW_COLOR)
    .setFontWeight("bold")
    .setFontColor("#000000");
}

function recolorSheetRows(sheet, dataStartRow, numCols) {
  const lastRow = sheet.getLastRow();
  if (lastRow < dataStartRow) return;
  for (let r = dataStartRow; r <= lastRow; r++) {
    const bgColor = (r % 2 === 0) ? CONFIG.ROW_COLOR_ODD : CONFIG.ROW_COLOR_EVEN;
    sheet.getRange(r, 1, 1, numCols).setBackground(bgColor);
  }
  const dataRows = lastRow - dataStartRow + 1;
  const rule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
  sheet.getRange(dataStartRow, 1, dataRows, 1).setDataValidation(rule);
}


// ============================================================
// GROCERY (v4.4 — Single Groceries Tab, Store Organization)
// ============================================================
function addGroceryItemToSheet(ss, storeName, itemText) {
  const sheet = getOrCreateGroceriesTab(ss);
  sheet.appendRow([false, storeName, itemText]);
  sortAndColorGroceriesSheet(sheet);
}

function getOrCreateGroceriesTab(ss) {
  let sheet = ss.getSheetByName(CONFIG.GROCERIES_TAB);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.GROCERIES_TAB);
    const titleRange = sheet.getRange(1, 1, 1, 3);
    titleRange.merge();
    titleRange.setValue(CONFIG.GROCERIES_TAB);
    titleRange.setBackground(CONFIG.GROCERIES_COLOR);
    titleRange.setFontWeight("bold");
    titleRange.setFontSize(14);
    titleRange.setHorizontalAlignment("center");
    titleRange.setVerticalAlignment("middle");
    sheet.setRowHeight(1, 40);

    const headerRange = sheet.getRange(2, 1, 1, 3);
    headerRange.setValues([["Done", "Store", "Item"]]);
    headerRange.setBackground(CONFIG.HEADER_ROW_COLOR);
    headerRange.setFontWeight("bold");

    sheet.setColumnWidth(1, 60);
    sheet.setColumnWidth(2, 150);
    sheet.setColumnWidth(3, 400);
    sheet.setFrozenRows(2);
    sheet.setTabColor(CONFIG.GROCERIES_COLOR);
  }
  return sheet;
}

function getOrCreateFoodstuffTab(ss) {
  const tabName = "Foodstuff To Use";
  let sheet = ss.getSheetByName(tabName);
  if (!sheet) {
    sheet = ss.insertSheet(tabName);
    const titleRange = sheet.getRange(1, 1, 1, 4);
    titleRange.merge();
    titleRange.setValue(tabName);
    titleRange.setBackground("#dcedc8");
    titleRange.setFontWeight("bold");
    titleRange.setFontSize(14);
    titleRange.setHorizontalAlignment("center");
    titleRange.setVerticalAlignment("middle");
    sheet.setRowHeight(1, 40);

    const headerRange = sheet.getRange(2, 1, 1, 4);
    headerRange.setValues([["Done", "Item", "Use By Date", "Date Added"]]);
    headerRange.setBackground(CONFIG.HEADER_ROW_COLOR);
    headerRange.setFontWeight("bold");

    sheet.setColumnWidth(1, 60);
    sheet.setColumnWidth(2, 320);
    sheet.setColumnWidth(3, 120);
    sheet.setColumnWidth(4, 110);
    sheet.setFrozenRows(2);
    sheet.setTabColor("#dcedc8");
  }
  return sheet;
}

// Single Groceries tab: 3 columns (Done | Store | Item).
// Organized by store: sorted alphabetically by store (case-insensitive),
// then by item (case-insensitive).
// Each store receives a distinct background color band.
function sortAndColorGroceriesSheet(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return;

  const numRows = lastRow - 2;
  const dataRange = sheet.getRange(3, 1, numRows, 3);
  const data = dataRange.getValues();

  data.sort((a, b) => {
    const storeA = String(a[1] || "").toLowerCase();
    const storeB = String(b[1] || "").toLowerCase();
    if (storeA !== storeB) {
      return storeA.localeCompare(storeB);
    }
    const itemA = String(a[2] || "").toLowerCase();
    const itemB = String(b[2] || "").toLowerCase();
    return itemA.localeCompare(itemB);
  });
  dataRange.setValues(data);

  const storeColorMap = {};
  const storeOrder = [];
  data.forEach(row => {
    const key = String(row[1] || "").toLowerCase().trim();
    if (!key) return;
    if (!storeColorMap.hasOwnProperty(key)) {
      storeColorMap[key] = CONFIG.STORE_HEADER_COLORS[storeOrder.length % CONFIG.STORE_HEADER_COLORS.length];
      storeOrder.push(key);
    }
  });

  const rowBgs = data.map(row => {
    const key = String(row[1] || "").toLowerCase().trim();
    const color = (key && storeColorMap[key]) ? storeColorMap[key] : CONFIG.ROW_COLOR_ODD;
    return [color, color, color];
  });
  dataRange.setBackgrounds(rowBgs);

  sheet.getRange(3, 1, numRows, 1)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
}

function initGrocerySheet() {
  loadConfig_();
  const ss = SpreadsheetApp.openById(CONFIG.GROCERIES_SHEET_ID);
  getOrCreateGroceriesTab(ss);
  getOrCreateFoodstuffTab(ss);
  const defaultSheet = ss.getSheetByName("Sheet1");
  if (defaultSheet && defaultSheet.getLastRow() === 0) ss.deleteSheet(defaultSheet);
  Logger.log("Grocery sheet initialized.");
}

function addFoodstuffItem(ss, itemText, useByDate, messageDate) {
  const sheet = getOrCreateFoodstuffTab(ss);
  const addedDate = Utilities.formatDate(messageDate, Session.getScriptTimeZone(), "MM/dd/yy");
  sheet.appendRow([false, itemText, useByDate || "", addedDate]);
  sortFoodstuffSheet(sheet);
  recolorSheetRows(sheet, 3, 4);
}

function sortFoodstuffSheet(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return;
  const dataRange = sheet.getRange(3, 1, lastRow - 2, 4);
  const data = dataRange.getValues();
  data.sort((a, b) => {
    const aDate = a[2] ? new Date(a[2]) : null;
    const bDate = b[2] ? new Date(b[2]) : null;
    if (!aDate && !bDate) return 0;
    if (!aDate) return 1;
    if (!bDate) return -1;
    return aDate - bDate;
  });
  dataRange.setValues(data);
}

// Resolve a [bracketed] store tag to a configured store name.
// Matches the store's own name AND any of its shorthand triggers,
// case-insensitively. An unrecognized tag is returned title-cased
// and is stored in the Store column.
function resolveStoreName_(rawTag) {
  const tag = String(rawTag || "").trim();
  if (!tag) return CONFIG.GROCERIES_DEFAULT_STORE;
  const key = tag.toLowerCase().replace(/[^a-z0-9]/g, "");
  if (!key) return CONFIG.GROCERIES_DEFAULT_STORE;

  for (const store of (CONFIG.STORES || [])) {
    if (String(store.name).toLowerCase().replace(/[^a-z0-9]/g, "") === key) return store.name;
    for (const trigger of (store.triggers || [])) {
      if (String(trigger).toLowerCase().replace(/[^a-z0-9]/g, "") === key) return store.name;
    }
  }
  return titleCase_(tag);
}

// Split a "buy:" message into { storeName, cleanItem } pairs.
// Store precedence, per item:
//   1. a [bracket] anywhere in that item
//   2. a store name or trigger recognized in that item (from Config Stores tab)
//   3. a trailing shorthand trigger as the last comma token,
//      which applies to every item in the message
//   4. the default store
function parseGroceryItems(text) {
  const parts = text.split(',').map(p => p.trim()).filter(p => p);
  if (parts.length === 0) return [];

  const lastToken = parts[parts.length - 1].toLowerCase();
  let storeFromSuffix = null;
  for (const store of (CONFIG.STORES || [])) {
    for (const trigger of (store.triggers || [])) {
      if (lastToken === String(trigger).toLowerCase()) { storeFromSuffix = store.name; break; }
    }
    if (storeFromSuffix) break;
  }

  const items = (storeFromSuffix && parts.length > 1) ? parts.slice(0, -1) : parts;

  return items.map(item => {
    // Brackets are per-item and win over everything else.
    const { tag, cleanText } = extractBracketTag_(item);
    if (tag) {
      return { storeName: resolveStoreName_(tag), cleanItem: cleanText };
    }
    if (storeFromSuffix) {
      return { storeName: storeFromSuffix, cleanItem: item };
    }
    return detectStore(item);
  }).filter(x => x.cleanItem);
}

function detectStore(text) {
  const raw = String(text || "").trim();
  if (!raw) return { storeName: CONFIG.GROCERIES_DEFAULT_STORE, cleanItem: "" };

  const defaultStore = CONFIG.GROCERIES_DEFAULT_STORE || "General";
  const candidates = [];

  for (const store of (CONFIG.STORES || [])) {
    if (String(store.name).toLowerCase() === "foodstuff to use") continue;
    const tokens = (store.triggers || []).slice();
    if (!tokens.some(t => String(t).toLowerCase() === String(store.name).toLowerCase())) {
      tokens.push(store.name);
    }
    for (const tok of tokens) {
      const t = String(tok || "").trim();
      if (t) {
        candidates.push({
          token: t,
          storeName: store.name,
          isDefault: String(store.name).toLowerCase() === defaultStore.toLowerCase()
        });
      }
    }
  }

  candidates.sort((a, b) => b.token.length - a.token.length);

  // 1. Check end of string: e.g. "granola bars costco", "granola bars at costco", "granola bars - costco"
  for (const c of candidates) {
    const pattern = new RegExp('(?:[\\s\\-]+|^)(?:at\\s+|from\\s+)?' + escapeRegex(c.token) + '\\s*$', 'i');
    const match = raw.match(pattern);
    if (match && match.index !== undefined) {
      const clean = raw.slice(0, match.index).replace(/^[\s:,;-]+|[\s:,;-]+$/g, '').trim();
      if (clean) return { storeName: c.storeName, cleanItem: clean };
    }
  }

  // 2. Check start of string: e.g. "costco granola bars", "costco: granola bars", "at costco granola bars"
  for (const c of candidates) {
    const sep = c.isDefault ? '(?:\\s*[:\\-]\\s*)' : '(?:\\s*[:\\-]\\s*|\\s+)';
    const pattern = new RegExp('^\\s*(?:at\\s+|from\\s+)?' + escapeRegex(c.token) + sep, 'i');
    const match = raw.match(pattern);
    if (match) {
      const clean = raw.slice(match[0].length).replace(/^[\s:,;-]+|[\s:,;-]+$/g, '').trim();
      if (clean) return { storeName: c.storeName, cleanItem: clean };
    }
  }

  // 3. Check "at <store>" or "from <store>" in middle: e.g. "granola bars from costco for kids"
  for (const c of candidates) {
    const pattern = new RegExp('(?:[\\s\\-]+)(?:at|from)\\s+' + escapeRegex(c.token) + '(?:\\s+|$)', 'i');
    const match = raw.match(pattern);
    if (match && match.index !== undefined) {
      const clean = (raw.slice(0, match.index) + ' ' + raw.slice(match.index + match[0].length))
        .replace(/\\s{2,}/g, ' ')
        .replace(/^[\s:,;-]+|[\s:,;-]+$/g, '')
        .trim();
      if (clean) return { storeName: c.storeName, cleanItem: clean };
    }
  }

  // 4. Standalone word match anywhere for non-default stores
  for (const c of candidates) {
    if (c.isDefault) continue;
    const pattern = new RegExp('(?:^|\\s+)' + escapeRegex(c.token) + '(?:\\s+|$|[.,;!])', 'i');
    const match = raw.match(pattern);
    if (match && match.index !== undefined) {
      const clean = (raw.slice(0, match.index) + ' ' + raw.slice(match.index + match[0].length))
        .replace(/\\s{2,}/g, ' ')
        .replace(/^[\s:,;-]+|[\s:,;-]+$/g, '')
        .trim();
      if (clean) return { storeName: c.storeName, cleanItem: clean };
    }
  }

  return { storeName: defaultStore, cleanItem: raw };
}

function escapeRegex(str) { return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }

// ============================================================
// GIFT TRACKING (unchanged from v3.5)
// ============================================================
function processGiftMessage(ss, text, messageDate) {
  const parsed = parseGiftMessage(text);
  const eventTitle = parsed.eventTitle || "";
  // For date lookup, prefer the full matched preset (e.g. "Brian Birthday")
  // over the displayed event title (which may have been shortened to "Birthday"
  // by the splitting logic in parseGiftMessage).
  const lookupTitle = parsed.presetMatched || eventTitle;
  const { date: eventDate, approximate, purchaseLeadDays } = resolveGiftEventDate(lookupTitle, parsed.dateStr, messageDate);
  const leadDays = purchaseLeadDays !== null ? purchaseLeadDays : CONFIG.GIFT_PURCHASE_LEAD_DAYS;
  const purchaseByDate = eventDate ? new Date(eventDate.getTime() - leadDays * 24 * 60 * 60 * 1000) : null;
  const addedDate = Utilities.formatDate(messageDate, Session.getScriptTimeZone(), "MM/dd/yy");
  addGiftItem(ss, parsed.recipient || null, eventTitle || null, parsed.present || null, eventDate, approximate, purchaseByDate, addedDate);
}

function parseGiftMessage(text) {
  const forOnMatch = text.match(/^(.+?)\s+for\s+(.+?)\s+on\s+(.+)$/i);
  if (forOnMatch) {
    return { recipient: null, present: forOnMatch[1].trim(), eventTitle: forOnMatch[2].trim(), dateStr: forOnMatch[3].trim() };
  }
  const parts = text.split(',').map(p => p.trim()).filter(p => p);
  if (parts.length >= 3) return { recipient: null, eventTitle: parts[0], dateStr: parts[1], present: parts[2] };
  if (parts.length === 2) {
    const trialDate = parseGiftDateString(parts[1]);
    return trialDate
      ? { recipient: null, eventTitle: parts[0], dateStr: parts[1], present: null }
      : { recipient: null, eventTitle: parts[0], dateStr: null,     present: parts[1] };
  }

  let working = text;
  let recipient = null;
  const bracketMatch = working.match(/\[([^\]]+)\]/);
  if (bracketMatch) {
    recipient = bracketMatch[1].trim();
    working = working.replace(bracketMatch[0], ' ').replace(/\s+/g, ' ').trim();
  }

  let detectedEvent = null, beforeEvent = '', afterEvent = '';
  const sortedPresets = PRESET_EVENTS.slice().sort((a, b) => b.name.length - a.name.length);
  for (const preset of sortedPresets) {
    const re = new RegExp('(^|\\s)(' + escapeRegex(preset.name) + ')(\\s|$)', 'i');
    const match = working.match(re);
    if (match) {
      detectedEvent = match[2];
      const idx = match.index + match[1].length;
      beforeEvent = working.substring(0, idx).trim();
      afterEvent  = working.substring(idx + match[2].length).trim();
      break;
    }
  }

  // If the matched preset (e.g. "Brian Birthday") has another shorter preset
  // as its trailing words (e.g. "Birthday"), split it. presetPrefix captures
  // the leading words for the recipient column; detectedEvent becomes just
  // the shorter event keyword for display. presetMatched stays as the full
  // preset name so date lookup still resolves to the right month/day.
  let presetMatched = detectedEvent || null;
  let presetPrefix = '';
  if (detectedEvent) {
    let bestSuffix = null;
    for (const p of PRESET_EVENTS) {
      if (p.name.toLowerCase() === detectedEvent.toLowerCase()) continue;
      const suffixRe = new RegExp('\\s' + escapeRegex(p.name) + '$', 'i');
      if (suffixRe.test(detectedEvent)) {
        if (!bestSuffix || p.name.length > bestSuffix.length) bestSuffix = p.name;
      }
    }
    if (bestSuffix) {
      const idx = detectedEvent.length - bestSuffix.length;
      presetPrefix = detectedEvent.substring(0, idx).trim();
      detectedEvent = detectedEvent.substring(idx).trim();
    }
  }

  // Did the user type the standalone word "idea" anywhere in the message?
  // Captured before the fallback below so it works in both the preset and no-preset cases.
  const ideaRe = /(^|\s)idea(?=\s|$)/i;
  const ideaTyped = detectedEvent
    ? (ideaRe.test(beforeEvent) || ideaRe.test(afterEvent))
    : ideaRe.test(working);

  if (!detectedEvent) { detectedEvent = "Idea"; beforeEvent = ''; afterEvent = working; }

  // Strip the standalone word "idea" from before/after so it can't leak into
  // the recipient or present columns.
  const stripIdea_ = s => s.replace(/(^|\s)idea(?=\s|$)/gi, ' ').replace(/\s+/g, ' ').trim();
  beforeEvent = stripIdea_(beforeEvent);
  afterEvent  = stripIdea_(afterEvent);

  let eventTitle, presentCandidate;
  if (presetPrefix) {
    // Splittable preset matched (e.g. "Brian Birthday" → presetPrefix="Brian",
    // event="Birthday"). The preset's prefix becomes the recipient, OVERRIDING
    // any bracketed recipient. Reasoning: the preset name is a stronger signal
    // of who the gift is for than the bracketed text.
    recipient = presetPrefix;
    eventTitle = detectedEvent;
    if (ideaTyped) eventTitle += " Idea";
    presentCandidate = afterEvent;
  } else if (recipient) {
    // Bracketed recipient, no splittable preset (either non-split preset like
    // "Christmas" or the Idea fallback): the bracket wins for Recipient.
    eventTitle = detectedEvent;
    if (ideaTyped && detectedEvent !== "Idea") eventTitle += " Idea";
    presentCandidate = (beforeEvent + ' ' + afterEvent).replace(/\s+/g, ' ').trim();
  } else if (detectedEvent !== "Idea") {
    // No brackets, non-splittable preset matched: beforeEvent (raw words
    // before the preset) becomes the recipient.
    recipient = beforeEvent || null;
    eventTitle = detectedEvent;
    if (ideaTyped) eventTitle += " Idea";
    presentCandidate = afterEvent;
  } else {
    // No brackets, no preset — Event = "Idea" with no recipient (legacy behavior).
    eventTitle = detectedEvent;
    presentCandidate = afterEvent;
  }

  let dateStr = null;
  const slashRe = /\b(\d{1,2}\/\d{1,2}(?:\/\d{2,4})?)\b/;
  const monthRe = /\b(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:tember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s+\d{1,2}(?:st|nd|rd|th)?(?:\s+\d{4})?\b/i;
  const slashMatch = presentCandidate.match(slashRe);
  if (slashMatch) {
    dateStr = slashMatch[1];
    presentCandidate = presentCandidate.replace(slashRe, ' ').replace(/\s+/g, ' ').trim();
  } else {
    const monthMatch = presentCandidate.match(monthRe);
    if (monthMatch) {
      dateStr = monthMatch[0].trim();
      presentCandidate = presentCandidate.replace(monthMatch[0], ' ').replace(/\s+/g, ' ').trim();
    }
  }

  return { recipient, eventTitle, dateStr, present: presentCandidate || null, presetMatched };
}

function resolveGiftEventDate(eventTitle, dateStr, messageDate) {
  if (dateStr) {
    const parsed = parseGiftDateString(dateStr, messageDate);
    if (parsed && !isNaN(parsed.getTime())) {
      return { date: parsed, approximate: false, purchaseLeadDays: null };
    }
  }
  if (eventTitle) {
    const lower = eventTitle.toLowerCase();
    const sortedPresets = PRESET_EVENTS.slice().sort((a, b) => b.name.length - a.name.length);
    for (const preset of sortedPresets) {
      if (lower.includes(preset.name.toLowerCase())) {
        if (!preset.month) return { date: null, approximate: false, purchaseLeadDays: null };
        return {
          date: getNextAnnualDate(preset.month, preset.day),
          approximate: !!preset.approximate,
          purchaseLeadDays: preset.purchaseLeadDays || null
        };
      }
    }
  }
  return { date: null, approximate: false, purchaseLeadDays: null };
}

function parseGiftDateString(dateStr, referenceDate) {
  if (!dateStr) return null;
  const ref = referenceDate || new Date();
  const str = dateStr.trim();
  if (/^\d{1,2}\/\d{1,2}(\/\d{2,4})?$/.test(str)) return parseSlashDate(str);
  const mMatch = str.match(/^(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:tember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s+(\d{1,2})(?:st|nd|rd|th)?(?:\s+(\d{4}))?$/i);
  if (mMatch) {
    const monthMap = { jan:0,feb:1,mar:2,apr:3,may:4,jun:5,jul:6,aug:7,sep:8,oct:9,nov:10,dec:11 };
    const m = monthMap[mMatch[1].toLowerCase().substring(0, 3)];
    const d = parseInt(mMatch[2]);
    const y = mMatch[3] ? parseInt(mMatch[3]) : ref.getFullYear();
    return new Date(y, m, d);
  }
  if (/^today$/i.test(str)) return new Date(ref.getFullYear(), ref.getMonth(), ref.getDate());
  if (/^tomorrow$/i.test(str)) {
    const t = new Date(ref); t.setDate(t.getDate() + 1);
    return new Date(t.getFullYear(), t.getMonth(), t.getDate());
  }
  return null;
}

function getNextAnnualDate(month, day) {
  const now = new Date();
  let year = now.getFullYear();
  let candidate = new Date(year, month - 1, day);
  if (candidate <= now) { year++; candidate = new Date(year, month - 1, day); }
  return candidate;
}

function addGiftItem(ss, recipient, eventTitle, present, eventDate, approximate, purchaseByDate, addedDate) {
  const sheet = getOrCreateGiftTab(ss);
  const tz = Session.getScriptTimeZone();
  let eventDateStr;
  if (!eventDate) {
    eventDateStr = (eventTitle && eventTitle.toLowerCase() === "idea") ? "" : "missing";
  } else {
    eventDateStr = Utilities.formatDate(eventDate, tz, "MM/dd/yy");
    if (approximate) eventDateStr += " (approximate)";
  }
  const purchaseByStr = purchaseByDate ? Utilities.formatDate(purchaseByDate, tz, "MM/dd/yy") : "";
  sheet.appendRow([false, recipient || "", eventTitle || "", present || "To be determined", eventDateStr, purchaseByStr, addedDate]);
  sortAndColorGiftSheet(sheet);
}

function sortAndColorGiftSheet(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return;
  const numCols = 7;
  const numDataRows = lastRow - 2;
  const dataRange = sheet.getRange(3, 1, numDataRows, numCols);
  const data = dataRange.getValues();
  function cleanDateStr(s) { return String(s || "").replace(/\s*\(approximate\)/i, '').trim(); }

  data.sort((a, b) => {
    const aClean = cleanDateStr(a[4]); const bClean = cleanDateStr(b[4]);
    const aOk = aClean && aClean !== "missing" && !isNaN(new Date(aClean).getTime());
    const bOk = bClean && bClean !== "missing" && !isNaN(new Date(bClean).getTime());
    if (!aOk && !bOk) {
      const eventCmp = String(a[2]).localeCompare(String(b[2]));
      return eventCmp !== 0 ? eventCmp : String(a[1]).localeCompare(String(b[1]));
    }
    if (!aOk) return 1;
    if (!bOk) return -1;
    const diff = new Date(aClean) - new Date(bClean);
    if (diff !== 0) return diff;
    const eventCmp = String(a[2]).localeCompare(String(b[2]));
    return eventCmp !== 0 ? eventCmp : String(a[1]).localeCompare(String(b[1]));
  });
  dataRange.setValues(data);

  const eventNames = [];
  const eventColorMap = {};
  data.forEach(row => {
    const name = String(row[2]);
    if (name && !eventColorMap.hasOwnProperty(name)) {
      eventColorMap[name] = CONFIG.GIFT_EVENT_COLORS[eventNames.length % CONFIG.GIFT_EVENT_COLORS.length];
      eventNames.push(name);
    }
  });

  const now = new Date();
  const urgencyMs = 21 * 24 * 60 * 60 * 1000;
  const bgColors = [], fontColors = [];
  data.forEach(row => {
    const baseColor = eventColorMap[String(row[2])] || CONFIG.ROW_COLOR_ODD;
    const rowBg = Array(numCols).fill(baseColor);
    const rowFont = Array(numCols).fill("#000000");
    if (String(row[2]).toLowerCase() !== "idea" && (!row[4] || String(row[4]).startsWith("missing"))) rowBg[4] = "#fff9c4";
    if (row[3] === "To be determined") rowBg[3] = "#fff9c4";
    let urgent = false;
    const eventClean = cleanDateStr(row[4]);
    if (eventClean && eventClean !== "missing") {
      const d = new Date(eventClean);
      if (!isNaN(d.getTime()) && d >= now && (d - now) <= urgencyMs) urgent = true;
    }
    if (row[5]) {
      const d = new Date(String(row[5]));
      if (!isNaN(d.getTime()) && d >= now && (d - now) <= urgencyMs) urgent = true;
    }
    if (urgent) rowFont.fill("#cc0000");
    bgColors.push(rowBg); fontColors.push(rowFont);
  });
  dataRange.setBackgrounds(bgColors);
  dataRange.setFontColors(fontColors);
  sheet.getRange(3, 1, numDataRows, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
}

function getOrCreateGiftTab(ss) {
  let sheet = ss.getSheetByName(CONFIG.GIFT_TAB);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.GIFT_TAB);
    const titleRange = sheet.getRange(1, 1, 1, 7);
    titleRange.merge();
    titleRange.setValue(CONFIG.GIFT_TAB);
    titleRange.setBackground(CONFIG.GIFT_COLOR);
    titleRange.setFontWeight("bold");
    titleRange.setFontSize(14);
    titleRange.setHorizontalAlignment("center");
    titleRange.setVerticalAlignment("middle");
    sheet.setRowHeight(1, 40);
    const headerRange = sheet.getRange(2, 1, 1, 7);
    headerRange.setValues([["Done", "Recipient", "Event", "Present Idea", "Event Date", "Purchase By", "Date Added"]]);
    headerRange.setBackground(CONFIG.HEADER_ROW_COLOR);
    headerRange.setFontWeight("bold");
    sheet.setColumnWidth(1, 60);
    sheet.setColumnWidth(2, 120);
    sheet.setColumnWidth(3, 140);
    sheet.setColumnWidth(4, 280);
    sheet.setColumnWidth(5, 145);
    sheet.setColumnWidth(6, 110);
    sheet.setColumnWidth(7, 110);
    sheet.setFrozenRows(2);
    sheet.setTabColor(CONFIG.GIFT_COLOR);
  }
  return sheet;
}


// ============================================================
// READ AND WATCH LIST
// ============================================================
function processReadMessage(ss, text, messageDate) {
  // Detect + strip the category word (book/article/show/movie/video).
  const { category, text: itemText } = extractReadCategory_(text.trim());
  const addedDate = Utilities.formatDate(messageDate, Session.getScriptTimeZone(), "MM/dd/yy");
  addReadItem(ss, itemText, category, addedDate);
}

// Detect a category by exact whole-word match (case-insensitive). The
// category that appears EARLIEST in the text wins. The matched word is
// stripped (all whole-word occurrences) from the returned text. Returns
// { category: "" } when no category word is present.
function extractReadCategory_(text) {
  const cats = ["book", "article", "show", "movie", "video"];
  let best = null;  // { cat, index }
  for (const c of cats) {
    const m = text.match(new RegExp('(?:^|\\s)' + c + '(?=\\s|$)', 'i'));
    if (m) {
      const idx = m.index + m[0].toLowerCase().indexOf(c);
      if (best === null || idx < best.index) best = { cat: c, index: idx };
    }
  }
  if (!best) return { category: "", text: text.trim() };
  const category = best.cat.charAt(0).toUpperCase() + best.cat.slice(1);
  const stripped = text
    .replace(new RegExp('(^|\\s)' + best.cat + '(?=\\s|$)', 'gi'), ' ')
    .replace(/\s+/g, ' ')
    .trim();
  return { category: category, text: stripped };
}

function addReadItem(ss, itemText, category, addedDate) {
  const sheet = getOrCreateReadTab(ss);
  sheet.appendRow([false, itemText, category || "", addedDate]);
  if (isUrl(itemText.trim())) {
    const newRow = sheet.getLastRow();
    const url = itemText.trim();
    const richText = SpreadsheetApp.newRichTextValue().setText(url).setLinkUrl(url).build();
    sheet.getRange(newRow, 2).setRichTextValue(richText);
  }
  recolorSheetRows(sheet, 3, 4);
}

function getOrCreateReadTab(ss) {
  let sheet = ss.getSheetByName(CONFIG.READ_TAB);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.READ_TAB);
    const titleRange = sheet.getRange(1, 1, 1, 4);
    titleRange.merge();
    titleRange.setValue(CONFIG.READ_TAB);
    titleRange.setBackground(CONFIG.READ_COLOR);
    titleRange.setFontWeight("bold");
    titleRange.setFontSize(14);
    titleRange.setHorizontalAlignment("center");
    titleRange.setVerticalAlignment("middle");
    sheet.setRowHeight(1, 40);
    const headerRange = sheet.getRange(2, 1, 1, 4);
    headerRange.setValues([["Done", "Item to Read/Watch", "Category", "Date Added"]]);
    headerRange.setBackground(CONFIG.HEADER_ROW_COLOR);
    headerRange.setFontWeight("bold");
    sheet.setColumnWidth(1, 60);
    sheet.setColumnWidth(2, 420);
    sheet.setColumnWidth(3, 90);
    sheet.setColumnWidth(4, 110);
    sheet.setFrozenRows(2);
    sheet.setTabColor(CONFIG.READ_COLOR);
  }
  return sheet;
}


// ============================================================
// GIFT REMINDER EMAIL  (runs every day via runDaily)
// Sends a standalone email listing gifts whose buy-by date is
// within the next GIFT_REMINDER_WINDOW_DAYS days (default 7) and
// whose event has not yet passed. Overdue-but-not-yet-bought
// gifts stay in the email until their event date passes.
// ============================================================
function sendGiftReminders() {
  const email = (CONFIG.DIGEST_EMAIL || "").trim();
  if (!email || email === "your.email@example.com") {
    Logger.log("DIGEST_EMAIL not configured — skipping gift reminders.");
    return;
  }
  if (!CONFIG.TODO_SHEET_ID) {
    Logger.log("No TODO_SHEET_ID — skipping gift reminders.");
    return;
  }

  const ss = SpreadsheetApp.openById(CONFIG.TODO_SHEET_ID);
  const giftSheet = ss.getSheetByName(CONFIG.GIFT_TAB);
  if (!giftSheet || giftSheet.getLastRow() < 3) {
    Logger.log("No gifts on the sheet — skipping gift reminders.");
    return;
  }

  const tz = Session.getScriptTimeZone();
  const today = new Date(); today.setHours(0, 0, 0, 0);
  const windowDays = CONFIG.GIFT_REMINDER_WINDOW_DAYS || 7;
  const windowEnd = new Date(today.getTime() + windowDays * 24 * 60 * 60 * 1000);

  // Row layout: [done, recipient, event, present, eventDate, purchaseBy, addedDate]
  const data = giftSheet.getRange(3, 1, giftSheet.getLastRow() - 2, 7).getValues();
  const due = [];
  data.forEach(r => {
    if (r[0] === true) return;                       // checked off
    const purchaseByRaw = String(r[5] || "").trim();
    if (!purchaseByRaw) return;                      // no buy-by date — can't time it
    const buyBy = new Date(purchaseByRaw);
    if (isNaN(buyBy.getTime())) return;
    buyBy.setHours(0, 0, 0, 0);

    // Drop gifts whose event has already passed (when we can read the date).
    const eventRaw = String(r[4] || "").replace(/\(approximate\)/i, '').trim();
    if (eventRaw && eventRaw.toLowerCase() !== "missing") {
      const ed = new Date(eventRaw);
      if (!isNaN(ed.getTime())) {
        ed.setHours(0, 0, 0, 0);
        if (ed < today) return;
      }
    }

    // "Coming up" = buy-by is within the window (includes overdue buy-by dates).
    if (buyBy <= windowEnd) {
      due.push({
        recipient: String(r[1] || ""),
        event: String(r[2] || "(no event)"),
        present: String(r[3] || ""),
        eventDateStr: String(r[4] || ""),
        buyByStr: purchaseByRaw,
        buyBy: buyBy
      });
    }
  });

  if (due.length === 0) {
    Logger.log("No gifts within the reminder window — skipping email.");
    return;
  }

  due.sort((a, b) => a.buyBy - b.buyBy);

  const dayMs = 24 * 60 * 60 * 1000;
  let rows = "";
  due.forEach(g => {
    const daysLeft = Math.round((g.buyBy - today) / dayMs);
    const urgent = daysLeft <= 2;
    const textColor = urgent ? "#cc0000" : "#444";
    const when = daysLeft < 0 ? `${Math.abs(daysLeft)}d overdue`
               : daysLeft === 0 ? "buy today"
               : `${daysLeft}d left`;
    const recipientHtml = g.recipient ? `<span style="color:#666;font-size:12px;">${g.recipient} — </span>` : "";
    const eventHtml = g.eventDateStr ? `<span style="color:#888;font-size:12px;"> — event: ${g.eventDateStr}</span>` : "";
    rows += `<tr><td style="padding:6px 10px;font-weight:bold;font-size:13px;white-space:nowrap;color:${textColor};">${g.event}</td>`
          + `<td style="padding:6px 10px;font-size:13px;color:${textColor};">${recipientHtml}${linkifyText(g.present)}${eventHtml}</td>`
          + `<td style="padding:6px 10px;font-size:12px;white-space:nowrap;color:${textColor};">buy by ${g.buyByStr} (${when})</td></tr>`;
  });

  const todayStr = Utilities.formatDate(new Date(), tz, "MMMM dd, yyyy");
  const todoUrl = `https://docs.google.com/spreadsheets/d/${CONFIG.TODO_SHEET_ID}/edit`;
  const htmlBody = `
    <div style="font-family:Arial,sans-serif; max-width:680px; margin:0 auto; padding:20px;">
      <h2 style="color:#333; border-bottom:2px solid #4285f4; padding-bottom:10px; margin-bottom:8px;">Gift Reminders</h2>
      <p style="color:#888; font-size:13px; margin:0 0 20px 0;">${todayStr} — ${due.length} gift${due.length > 1 ? 's' : ''} coming up</p>
      <table style="width:100%;border-collapse:collapse;background:${CONFIG.GIFT_COLOR};border-radius:8px;overflow:hidden;">
        <tr style="background:${CONFIG.HEADER_ROW_COLOR};">
          <th style="padding:6px 10px;text-align:left;font-size:13px;width:24%;">Event</th>
          <th style="padding:6px 10px;text-align:left;font-size:13px;">Present</th>
          <th style="padding:6px 10px;text-align:left;font-size:13px;width:26%;">Buy by</th>
        </tr>
        ${rows}
      </table>
      <p style="font-size:13px; color:#555; margin-top:20px;"><a href="${todoUrl}" style="color:#4285f4; text-decoration:none;">Open Gift Tracking sheet</a></p>
    </div>`;

  GmailApp.sendEmail(
    email,
    `Gift reminder — ${due.length} coming up (${todayStr})`,
    `You have ${due.length} gift(s) coming up. Open your sheet: ${todoUrl}`,
    { htmlBody: htmlBody, name: "Note to Self — Gift Reminders" }
  );
  Logger.log(`Gift reminder sent: ${due.length} item(s).`);
}


// ============================================================
// DIGEST (active as of v4.3 — called from runDaily)
// ============================================================
function sendDailyDigest() {
  const email = (CONFIG.DIGEST_EMAIL || "").trim();
  if (!email || email === "your.email@example.com") {
    Logger.log("DIGEST_EMAIL not configured — skipping digest.");
    return;
  }
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MMMM dd, yyyy");
  const todoUrl = `https://docs.google.com/spreadsheets/d/${CONFIG.TODO_SHEET_ID}/edit`;
  const sectionsHtml = buildTodoDigestHtml();
  if (!sectionsHtml) {
    Logger.log("Nothing in to-do sheet -- skipping digest.");
    return;
  }
  GmailApp.sendEmail(
    email,
    `Your Daily Notes -- ${today}`,
    `View your to-do list: ${todoUrl}`,
    {
      htmlBody: `
        <div style="font-family:Arial,sans-serif; max-width:680px; margin:0 auto; padding:20px;">
          <h2 style="color:#333; border-bottom:2px solid #4285f4; padding-bottom:10px; margin-bottom:20px;">Your Daily Notes</h2>
          <p style="color:#888; font-size:13px; margin-bottom:24px;">${today}</p>
          ${sectionsHtml}
          <hr style="border:none; border-top:1px solid #eee; margin-top:30px;">
          <p style="font-size:13px; color:#555; margin-top:16px;"><a href="${todoUrl}" style="color:#4285f4; text-decoration:none;">Open To-Do Sheet</a></p>
        </div>`,
      name: "Note to Self Digest"
    }
  );
}

function buildTodoDigestHtml() {
  const ss = SpreadsheetApp.openById(CONFIG.TODO_SHEET_ID);
  let html = "";
  const todoSheet = ss.getSheetByName(CONFIG.TODO_TAB);
  if (todoSheet && todoSheet.getLastRow() >= 3) {
    const data = todoSheet.getRange(3, 1, todoSheet.getLastRow() - 2, 3).getValues();
    const items = data.filter(r => r[0] !== true && r[1]);
    if (items.length > 0) {
      const rows = items.map(r => {
        const due = r[2] ? `<span style="color:#888;font-size:12px;"> — due ${r[2]}</span>` : "";
        return `<li style="margin-bottom:6px;">${linkifyText(r[1])}${due}</li>`;
      }).join('');
      html += `<div style="margin-bottom:24px;background:${CONFIG.TODO_COLOR};border-radius:8px;padding:16px;"><h3 style="margin:0 0 12px 0;color:#333;font-size:16px;">TO DO</h3><ul style="margin:0;padding-left:20px;color:#444;font-size:14px;line-height:1.8;">${rows}</ul></div>`;
    }
  }
  const projectSheet = ss.getSheetByName(CONFIG.PROJECTS_TAB);
  if (projectSheet && projectSheet.getLastRow() >= 3) {
    const data = projectSheet.getRange(3, 1, projectSheet.getLastRow() - 2, 6).getValues();
    const items = data.filter(r => r[0] !== true && r[1]);
    if (items.length > 0) {
      const grouped = {}; const order = [];
      items.forEach(r => {
        const proj = r[1];
        if (!grouped[proj]) { grouped[proj] = []; order.push(proj); }
        grouped[proj].push(r);
      });
      let projectRows = "";
      order.forEach((proj, idx) => {
        const color = CONFIG.PROJECT_COLORS[idx % CONFIG.PROJECT_COLORS.length];
        grouped[proj].forEach(r => {
          const sub = r[2] ? `<span style="color:#666;font-size:11px;">[${r[2]}] </span>` : "";
          const due = r[4] ? `<span style="color:#888;font-size:12px;"> — due ${r[4]}</span>` : "";
          const added = r[5] ? `<span style="color:#aaa;font-size:11px;"> (added ${r[5]})</span>` : "";
          projectRows += `<tr style="background:${color};"><td style="padding:6px 10px;font-weight:bold;font-size:13px;white-space:nowrap;">${proj}</td><td style="padding:6px 10px;font-size:13px;">${sub}${linkifyText(r[3])}${due}${added}</td></tr>`;
        });
      });
      html += `<div style="margin-bottom:24px;background:${CONFIG.PROJECTS_COLOR};border-radius:8px;padding:16px;"><h3 style="margin:0 0 12px 0;color:#333;font-size:16px;">PROJECTS</h3><table style="width:100%;border-collapse:collapse;"><tr style="background:${CONFIG.HEADER_ROW_COLOR};"><th style="padding:6px 10px;text-align:left;font-size:13px;width:28%;">Project</th><th style="padding:6px 10px;text-align:left;font-size:13px;">Details</th></tr>${projectRows}</table></div>`;
    }
  }
  const generalSheet = ss.getSheetByName(CONFIG.GENERAL_TAB);
  if (generalSheet && generalSheet.getLastRow() >= 3) {
    const data = generalSheet.getRange(3, 1, generalSheet.getLastRow() - 2, 3).getValues();
    const items = data.filter(r => r[0] !== true && r[1]);
    if (items.length > 0) {
      const rows = items.map(r => {
        const due = r[2] ? `<span style="color:#888;font-size:12px;"> — due ${r[2]}</span>` : "";
        return `<li style="margin-bottom:6px;">${linkifyText(r[1])}${due}</li>`;
      }).join('');
      html += `<div style="margin-bottom:24px;background:${CONFIG.GENERAL_COLOR};border-radius:8px;padding:16px;"><h3 style="margin:0 0 12px 0;color:#333;font-size:16px;">GENERAL NOTES</h3><ul style="margin:0;padding-left:20px;color:#444;font-size:14px;line-height:1.8;">${rows}</ul></div>`;
    }
  }
  const giftSheet = ss.getSheetByName(CONFIG.GIFT_TAB);
  if (giftSheet && giftSheet.getLastRow() >= 3) {
    const data = giftSheet.getRange(3, 1, giftSheet.getLastRow() - 2, 7).getValues();
    const today = new Date(); today.setHours(0, 0, 0, 0);
    const items = data.filter(r => {
      if (r[0] === true) return false;
      if (!r[5]) return false;
      const d = new Date(String(r[5]));
      return !isNaN(d.getTime()) && d >= today;
    });
    if (items.length > 0) {
      const now = new Date();
      const urgencyMs = 21 * 24 * 60 * 60 * 1000;
      const grouped = {}; const order = [];
      items.forEach(r => {
        const evt = String(r[2]) || "(no event)";
        if (!grouped[evt]) { grouped[evt] = []; order.push(evt); }
        grouped[evt].push(r);
      });
      let giftRows = "";
      order.forEach((evt, idx) => {
        const color = CONFIG.GIFT_EVENT_COLORS[idx % CONFIG.GIFT_EVENT_COLORS.length];
        grouped[evt].forEach(r => {
          const recipientRaw  = String(r[1] || "");
          const eventDateRaw  = String(r[4] || "");
          const purchaseByRaw = String(r[5] || "");
          let urgent = false;
          const cleanEventDate = eventDateRaw.replace(/\(approximate\)/i, '').trim();
          if (cleanEventDate && cleanEventDate !== "missing") {
            const d = new Date(cleanEventDate);
            if (!isNaN(d.getTime()) && d >= now && (d - now) <= urgencyMs) urgent = true;
          }
          if (purchaseByRaw) {
            const d = new Date(purchaseByRaw);
            if (!isNaN(d.getTime()) && d >= now && (d - now) <= urgencyMs) urgent = true;
          }
          const textColor = urgent ? "#cc0000" : "#444";
          const recipientHtml = recipientRaw ? `<span style="color:#666;font-size:12px;">${recipientRaw} — </span>` : "";
          const eventDateHtml = eventDateRaw ? `<span style="color:${eventDateRaw === "missing" ? "#e65100" : "#888"};font-size:12px;"> — event: ${eventDateRaw}</span>` : "";
          const purchaseHtml = purchaseByRaw ? `<span style="color:#888;font-size:12px;"> | buy by: ${purchaseByRaw}</span>` : "";
          giftRows += `<tr style="background:${color};"><td style="padding:6px 10px;font-weight:bold;font-size:13px;white-space:nowrap;color:${textColor};">${evt}</td><td style="padding:6px 10px;font-size:13px;color:${textColor};">${recipientHtml}${linkifyText(r[3])}${eventDateHtml}${purchaseHtml}</td></tr>`;
        });
      });
      html += `<div style="margin-bottom:24px;background:${CONFIG.GIFT_COLOR};border-radius:8px;padding:16px;"><h3 style="margin:0 0 12px 0;color:#333;font-size:16px;">GIFT TRACKING</h3><table style="width:100%;border-collapse:collapse;"><tr style="background:${CONFIG.HEADER_ROW_COLOR};"><th style="padding:6px 10px;text-align:left;font-size:13px;width:28%;">Event</th><th style="padding:6px 10px;text-align:left;font-size:13px;">Present</th></tr>${giftRows}</table></div>`;
    }
  }
  const readSheet = ss.getSheetByName(CONFIG.READ_TAB);
  if (readSheet && readSheet.getLastRow() >= 3) {
    const data = readSheet.getRange(3, 1, readSheet.getLastRow() - 2, 4).getValues();
    const items = data.filter(r => r[0] !== true && r[1]);
    if (items.length > 0) {
      const rows = items.map(r => {
        const itemText = String(r[1]);
        const cat = r[2] ? `<span style="color:#888;font-size:12px;"> [${r[2]}]</span>` : "";
        return `<li style="margin-bottom:6px;">${linkifyText(itemText, "#00796b")}${cat}</li>`;
      }).join('');
      html += `<div style="margin-bottom:24px;background:${CONFIG.READ_COLOR};border-radius:8px;padding:16px;"><h3 style="margin:0 0 12px 0;color:#333;font-size:16px;">READ AND WATCH LIST</h3><ul style="margin:0;padding-left:20px;color:#444;font-size:14px;line-height:1.8;">${rows}</ul></div>`;
    }
  }
  return html;
}


// ============================================================
// SHARED HELPERS (unchanged from v3.5)
// ============================================================
function extractDate(text) {
  const datePatterns = [
    /\b(?:by|due)?\s*(\d{1,2}\/\d{1,2}(?:\/\d{2,4})?)\b/i,
    /\b(?:by|due)?\s*((?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:tember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s+\d{1,2}(?:st|nd|rd|th)?(?:\s+\d{4})?)\b/i,
  ];
  for (const pattern of datePatterns) {
    const match = text.match(pattern);
    if (match) return { itemText: text.replace(match[0], '').replace(/\s{2,}/g, ' ').trim(), dueDate: match[1].trim() };
  }
  return { itemText: text, dueDate: null };
}

function stripKeyword(text, keyword) {
  if (!keyword) return text;
  const idx = text.toLowerCase().indexOf(keyword.toLowerCase());
  if (idx === -1) return text;
  return text.substring(idx + keyword.length).trim();
}

function matchKeywordWithAliases(lowerText, primary, aliases) {
  if (primary && lowerText.includes(primary.toLowerCase())) return primary;
  if (aliases && aliases.length) {
    for (let i = 0; i < aliases.length; i++) {
      if (lowerText.includes(aliases[i].toLowerCase())) return aliases[i];
    }
  }
  return null;
}

function extractSmsContent(rawBody) {
  const footerPatterns = [
    /\n--\n/, /To respond to this/i, /You received a text/i,
    /YOUR GOOGLE VOICE/i, /YOUR ACCOUNT/i, /HELP CENTER/i,
    /This email was sent/i, /Google LLC/i,
  ];
  let text = rawBody.trim();
  text = text.replace(/^[ \t]*<?https?:\/\/voice\.google\.com[^>\n]*>?\s*(\r?\n|$)/im, '').trim();
  for (const pattern of footerPatterns) {
    const idx = text.search(pattern);
    if (idx > -1) text = text.substring(0, idx).trim();
  }
  text = text.replace(/<(https?:\/\/[^>]+)>/gi, '$1').trim();
  return text.replace(/\s*\n\s*/g, " ").trim() || null;
}

function logEventToGeneralTab(description, eventDate) {
  const todoSS = SpreadsheetApp.openById(CONFIG.TODO_SHEET_ID);
  const eventFormatted = Utilities.formatDate(eventDate, Session.getScriptTimeZone(), "MMM d 'at' h:mm a");
  const createdDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MM/dd/yy");
  addGeneralItem(todoSS, `Event added: "${description}" — ${eventFormatted}`, createdDate);
}

function getOrCreateLabel(labelName) {
  return GmailApp.getUserLabelByName(labelName) || GmailApp.createLabel(labelName);
}

function isUrl(text) { return /^https?:\/\//i.test((text || "").trim()); }

function linkifyText(text, color) {
  if (!text) return text;
  const c = color || "#4285f4";
  return String(text).replace(/https?:\/\/[^\s<>"']+/gi, url => `<a href="${url}" style="color:${c};text-decoration:none;">${url}</a>`);
}


// ============================================================
// SETUP: Run setupTriggers() ONCE to install all triggers.
// ============================================================
function setupTriggers() {
  loadConfig_();
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("runDaily").timeBased().everyDays(1).atHour(CONFIG.DIGEST_HOUR).create();
  ScriptApp.newTrigger("processHourly").timeBased().everyMinutes(15).create();
  ScriptApp.newTrigger("processEventsOnly").timeBased().everyMinutes(15).create();
  Logger.log("Triggers set: runDaily daily, processHourly every 15 mins, processEventsOnly every 15 mins.");
}
