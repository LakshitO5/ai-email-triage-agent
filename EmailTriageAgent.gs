// ============================================================
//  AI EMAIL TRIAGE AGENT — Google Apps Script
//  Built for: Bijon Trading (Genotek) AI Agent Developer Internship
//  Author: [Your Name]
//  Description: Reads unread Gmail, sends each email to Claude AI,
//               categorizes + drafts replies, logs to Google Sheet,
//               and labels emails automatically.
// ============================================================

// ─── CONFIG ──────────────────────────────────────────────────
const CONFIG = {
  MODEL: "claude-haiku-4-5-20251001",      // Fast + cheap for triage
  MAX_TOKENS: 400,
  MAX_EMAILS: 15,                           // Emails to process per run
  SHEET_NAME: "Email Triage",
  LOG_SHEET_NAME: "Run Logs",
  LABEL_PREFIX: "AI-Triage/",
  BODY_CHAR_LIMIT: 1500,                    // Truncate long email bodies
};

// ─── CATEGORIES ──────────────────────────────────────────────
const CATEGORIES = {
  urgent: "🔴 Urgent",
  reply_needed: "🟡 Reply Needed",
  newsletter: "🔵 Newsletter",
  ignore: "⚪ Ignore",
};

// ─── MAIN ENTRY POINT ────────────────────────────────────────
/**
 * Main function. Set this as your time-based trigger (every 15-30 mins).
 * Goes through unread emails, triages each one using Claude AI,
 * logs results to Google Sheet, and labels the Gmail thread.
 */
function runEmailTriage() {
  const startTime = new Date();
  Logger.log("▶ Email Triage started at " + startTime.toISOString());

  const apiKey = getApiKey();
  if (!apiKey) {
    Logger.log("❌ No API key found. Set ANTHROPIC_KEY in Script Properties.");
    return;
  }

  const sheet = getOrCreateTriageSheet();
  const logSheet = getOrCreateLogSheet();
  const threads = GmailApp.search("is:unread -label:AI-Triage", 0, CONFIG.MAX_EMAILS);

  Logger.log(`📬 Found ${threads.length} unread thread(s) to process.`);

  let processed = 0;
  let errors = 0;

  threads.forEach((thread, index) => {
    try {
      const msg = thread.getMessages()[0];
      const subject = msg.getSubject() || "(no subject)";
      const from = msg.getFrom();
      const body = msg.getPlainBody().slice(0, CONFIG.BODY_CHAR_LIMIT);
      const date = msg.getDate();

      Logger.log(`\n[${index + 1}/${threads.length}] Processing: "${subject}" from ${from}`);

      // Call Claude API
      const result = callClaudeAPI(apiKey, subject, from, body);

      if (!result) {
        Logger.log("  ⚠ Skipping — no valid API response.");
        errors++;
        return;
      }

      // Log to Google Sheet
      sheet.appendRow([
        date,
        from,
        subject,
        CATEGORIES[result.category] || result.category,
        result.summary,
        result.draft_reply,
        result.priority_score,
        new Date(), // processed_at
        thread.getId(),
      ]);

      // Apply Gmail label
      applyGmailLabel(thread, result.category);

      // Mark as read if it's a newsletter or ignore
      if (result.category === "newsletter" || result.category === "ignore") {
        thread.markRead();
      }

      processed++;
      Logger.log(`  ✅ Done — Category: ${result.category}, Priority: ${result.priority_score}/10`);

    } catch (e) {
      Logger.log(`  ❌ Error processing thread: ${e.message}`);
      errors++;
    }

    // Pause between calls to avoid rate limiting
    Utilities.sleep(500);
  });

  // Log run summary
  const duration = ((new Date() - startTime) / 1000).toFixed(1);
  logSheet.appendRow([
    new Date(),
    threads.length,
    processed,
    errors,
    duration + "s",
  ]);

  Logger.log(`\n✅ Triage complete. Processed: ${processed}, Errors: ${errors}, Duration: ${duration}s`);
}

// ─── CLAUDE API CALL ─────────────────────────────────────────
/**
 * Sends email data to Claude and parses the structured JSON response.
 * Returns: { category, summary, draft_reply, priority_score }
 */
function callClaudeAPI(apiKey, subject, from, body) {
  const prompt = buildPrompt(subject, from, body);

  const payload = {
    model: CONFIG.MODEL,
    max_tokens: CONFIG.MAX_TOKENS,
    messages: [
      {
        role: "user",
        content: prompt,
      },
    ],
  };

  const options = {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      "x-api-key": apiKey,
      "anthropic-version": "2023-06-01",
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true, // Don't throw on 4xx/5xx — handle manually
  };

  let response;
  try {
    response = UrlFetchApp.fetch("https://api.anthropic.com/v1/messages", options);
  } catch (e) {
    Logger.log("  ❌ Network error calling Claude API: " + e.message);
    return null;
  }

  const statusCode = response.getResponseCode();
  const responseText = response.getContentText();

  if (statusCode !== 200) {
    Logger.log(`  ❌ API returned ${statusCode}: ${responseText}`);
    return null;
  }

  // Parse the API response
  let apiJson;
  try {
    apiJson = JSON.parse(responseText);
  } catch (e) {
    Logger.log("  ❌ Failed to parse API response JSON: " + e.message);
    return null;
  }

  // Extract the text content from Claude's response
  const rawText = apiJson.content && apiJson.content[0] && apiJson.content[0].text;
  if (!rawText) {
    Logger.log("  ❌ No text content in API response.");
    return null;
  }

  // Parse the structured JSON Claude returns
  return parseClaudeResponse(rawText);
}

// ─── PROMPT BUILDER ──────────────────────────────────────────
/**
 * Builds the prompt sent to Claude.
 * Instructs it to return clean JSON only — no preamble, no markdown fences.
 */
function buildPrompt(subject, from, body) {
  return `You are an intelligent email triage assistant. Analyze the email below and respond ONLY with a valid JSON object — no markdown, no explanation, no code fences.

JSON format:
{
  "category": "urgent | reply_needed | newsletter | ignore",
  "summary": "One sentence describing what this email is about.",
  "draft_reply": "A short, professional reply if category is urgent or reply_needed. Empty string otherwise.",
  "priority_score": <integer from 1 to 10, where 10 is highest priority>
}

Category definitions:
- urgent: needs immediate attention or action today
- reply_needed: requires a response but not immediately
- newsletter: marketing, digest, or subscription email
- ignore: automated notification, spam, or no action needed

---
From: ${from}
Subject: ${subject}
Body:
${body}
---

Respond with ONLY the JSON object.`;
}

// ─── RESPONSE PARSER ─────────────────────────────────────────
/**
 * Safely parses Claude's JSON response.
 * Handles edge cases where Claude wraps JSON in markdown fences.
 */
function parseClaudeResponse(rawText) {
  let cleaned = rawText.trim();

  // Strip markdown code fences if Claude included them despite instructions
  cleaned = cleaned.replace(/^```json\s*/i, "").replace(/^```\s*/i, "").replace(/\s*```$/i, "");

  try {
    const parsed = JSON.parse(cleaned);

    // Validate required fields
    if (!parsed.category || !parsed.summary) {
      Logger.log("  ⚠ Parsed JSON missing required fields.");
      return null;
    }

    // Normalize category to known values
    const validCategories = ["urgent", "reply_needed", "newsletter", "ignore"];
    if (!validCategories.includes(parsed.category)) {
      parsed.category = "ignore"; // Safe fallback
    }

    // Ensure priority_score is a number
    parsed.priority_score = parseInt(parsed.priority_score) || 5;

    return parsed;
  } catch (e) {
    Logger.log("  ❌ Failed to parse Claude's response as JSON: " + e.message);
    Logger.log("  Raw text was: " + rawText);
    return null;
  }
}

// ─── GMAIL LABEL HELPER ──────────────────────────────────────
/**
 * Applies a Gmail label to a thread.
 * Creates the label if it doesn't exist.
 */
function applyGmailLabel(thread, category) {
  const labelName = CONFIG.LABEL_PREFIX + category;

  let label = GmailApp.getUserLabelByName(labelName);
  if (!label) {
    try {
      label = GmailApp.createLabel(labelName);
      Logger.log(`  📌 Created new label: ${labelName}`);
    } catch (e) {
      Logger.log(`  ⚠ Could not create label "${labelName}": ${e.message}`);
      return;
    }
  }

  thread.addLabel(label);
}

// ─── SHEET HELPERS ───────────────────────────────────────────
/**
 * Gets or creates the main triage output sheet with headers.
 */
function getOrCreateTriageSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_NAME);
    const headers = [
      "Email Date",
      "From",
      "Subject",
      "Category",
      "Summary",
      "Draft Reply",
      "Priority (1-10)",
      "Processed At",
      "Thread ID",
    ];
    sheet.appendRow(headers);

    // Style header row
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setFontWeight("bold");
    headerRange.setBackground("#1a1a2e");
    headerRange.setFontColor("#ffffff");

    // Freeze header row
    sheet.setFrozenRows(1);

    // Set column widths
    sheet.setColumnWidth(1, 120); // Date
    sheet.setColumnWidth(2, 200); // From
    sheet.setColumnWidth(3, 280); // Subject
    sheet.setColumnWidth(4, 130); // Category
    sheet.setColumnWidth(5, 300); // Summary
    sheet.setColumnWidth(6, 350); // Draft Reply
    sheet.setColumnWidth(7, 100); // Priority

    Logger.log(`📋 Created sheet: "${CONFIG.SHEET_NAME}"`);
  }

  return sheet;
}

/**
 * Gets or creates the run log sheet.
 */
function getOrCreateLogSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.LOG_SHEET_NAME);
    const headers = ["Run Time", "Emails Found", "Processed", "Errors", "Duration"];
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }

  return sheet;
}

// ─── API KEY HELPER ──────────────────────────────────────────
/**
 * Retrieves the Anthropic API key from Script Properties.
 * NEVER hardcode API keys in source code.
 */
function getApiKey() {
  return PropertiesService.getScriptProperties().getProperty("ANTHROPIC_KEY");
}

// ─── SETUP FUNCTION ──────────────────────────────────────────
/**
 * Run this ONCE to set your API key in Script Properties.
 * Replace "your-api-key-here" with your actual Anthropic API key.
 * After running, delete the key from this function for security.
 */
function setupApiKey() {
  const key = "your-api-key-here"; // ← Replace this, then delete after running
  PropertiesService.getScriptProperties().setProperty("ANTHROPIC_KEY", key);
  Logger.log("✅ API key saved to Script Properties.");
}

// ─── TRIGGER SETUP ───────────────────────────────────────────
/**
 * Run this ONCE to create a time-based trigger.
 * This makes runEmailTriage() run automatically every 15 minutes.
 */
function createTrigger() {
  // Delete existing triggers first to avoid duplicates
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === "runEmailTriage") {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  // Create new trigger — every 15 minutes
  ScriptApp.newTrigger("runEmailTriage")
    .timeBased()
    .everyMinutes(15)
    .create();

  Logger.log("⏰ Trigger created: runEmailTriage() will run every 15 minutes.");
}

/**
 * Deletes all triggers for runEmailTriage.
 */
function deleteTrigger() {
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === "runEmailTriage") {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  Logger.log("🗑 Trigger deleted.");
}

// ─── TEST FUNCTION ───────────────────────────────────────────
/**
 * Quick test — calls Claude API with a fake email to verify setup.
 * Run this first before setting up the full trigger.
 */
function testApiConnection() {
  const apiKey = getApiKey();
  if (!apiKey) {
    Logger.log("❌ No API key found. Run setupApiKey() first.");
    return;
  }

  Logger.log("🧪 Testing Claude API connection...");

  const result = callClaudeAPI(
    apiKey,
    "Urgent: Server down in production",
    "ops@company.com",
    "Hi, our production server has been down for 20 minutes. Users cannot access the app. Please respond ASAP."
  );

  if (result) {
    Logger.log("✅ API connection successful!");
    Logger.log("Category: " + result.category);
    Logger.log("Summary: " + result.summary);
    Logger.log("Draft reply: " + result.draft_reply);
    Logger.log("Priority: " + result.priority_score + "/10");
  } else {
    Logger.log("❌ API test failed. Check your API key and try again.");
  }
}
