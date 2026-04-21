# AI Email Triage Agent

A Google Apps Script automation that reads your unread Gmail, sends each email to the **Anthropic Claude API**, and automatically categorizes, summarizes, drafts replies, and labels every email — all without a server.

Runs every 15 minutes on a time-based trigger. Results are logged to a Google Sheet.

---

## What It Does

- Fetches up to 15 unread Gmail threads per run
- Sends each email's subject + body to Claude (Haiku model) via the Anthropic REST API
- Gets back a structured JSON response with:
  - **Category** — `urgent`, `reply_needed`, `newsletter`, or `ignore`
  - **Summary** — one sentence describing the email
  - **Draft reply** — a short professional reply (for urgent/reply_needed)
  - **Priority score** — 1 to 10
- Logs all results to a Google Sheet (`Email Triage` tab)
- Applies Gmail labels automatically (`AI-Triage/urgent`, `AI-Triage/newsletter`, etc.)
- Auto-marks newsletters and junk as read
- Logs every run's stats to a `Run Logs` tab (emails found, processed, errors, duration)

---

## Tech Stack

| Component | Tool |
|---|---|
| Runtime | Google Apps Script (V8) |
| AI Model | Anthropic Claude Haiku (`claude-haiku-4-5-20251001`) |
| HTTP Client | `UrlFetchApp` (built-in GAS) |
| Email Access | `GmailApp` (built-in GAS) |
| Output | `SpreadsheetApp` (built-in GAS) |
| Secret Management | `PropertiesService` (Script Properties) |
| Scheduling | `ScriptApp.newTrigger()` — time-based, every 15 min |

---

## How the API Call Works

The script makes a direct POST request to the Anthropic `/v1/messages` endpoint using `UrlFetchApp.fetch()` — no SDK, raw HTTP:

```javascript
const response = UrlFetchApp.fetch("https://api.anthropic.com/v1/messages", {
  method: "POST",
  headers: {
    "Content-Type": "application/json",
    "x-api-key": apiKey,               // stored in Script Properties, never hardcoded
    "anthropic-version": "2023-06-01"
  },
  payload: JSON.stringify({
    model: "claude-haiku-4-5-20251001",
    max_tokens: 400,
    messages: [{ role: "user", content: prompt }]
  })
});
```

Claude is prompted to return **only a JSON object** — no markdown, no preamble. The response is parsed with `JSON.parse()` and written directly to the sheet.

---

## Project Structure

```
ai-email-triage-agent/
├── EmailTriageAgent.gs   ← full script (single file)
└── README.md
```

### Key functions

| Function | Purpose |
|---|---|
| `runEmailTriage()` | Main entry point — orchestrates the full pipeline |
| `callClaudeAPI()` | Makes the HTTP request to Anthropic and returns parsed result |
| `buildPrompt()` | Constructs the structured prompt sent to Claude |
| `parseClaudeResponse()` | Safely parses JSON from Claude's response |
| `applyGmailLabel()` | Creates + applies Gmail label for the category |
| `getOrCreateTriageSheet()` | Sets up the output Google Sheet with headers |
| `testApiConnection()` | Quick test to verify API key works |
| `createTrigger()` | Sets up the 15-minute automatic trigger |
| `setupApiKey()` | One-time helper to save API key to Script Properties |

---

## Setup

### Prerequisites
- A Google account (Gmail + Google Sheets)
- An Anthropic API key — get one free at [console.anthropic.com](https://console.anthropic.com)

### Steps

**1. Create a Google Sheet**

Go to [sheets.google.com](https://sheets.google.com) → create a new spreadsheet → name it `Email Triage Agent`.

**2. Open Apps Script**

In the Sheet: `Extensions → Apps Script` → delete the default code → paste the full contents of `EmailTriageAgent.gs` → save (Ctrl+S).

**3. Add your API key**

In the Apps Script editor: `Project Settings (⚙) → Script Properties → Add property`

```
Key:   ANTHROPIC_KEY
Value: sk-ant-api03-xxxxxxxxxxxx
```

**4. Test the connection**

Select `testApiConnection` from the function dropdown → click ▶ Run → grant permissions when prompted → check the Execution Log for:

```
✅ API connection successful!
Category: urgent
Priority: 9/10
```

**5. Run manually**

Select `runEmailTriage` → click ▶ Run → check your Google Sheet for results and Gmail for new labels.

**6. Set the automatic trigger**

Select `createTrigger` → click ▶ Run → confirm in the Triggers panel (⏰) that `runEmailTriage` is set to run every 15 minutes.

---

## Google Sheet Output

| Email Date | From | Subject | Category | Summary | Draft Reply | Priority | Processed At |
|---|---|---|---|---|---|---|---|
| Apr 22 | ops@company.com | Server down | 🔴 Urgent | Production server has been down for 20 mins | Hi, I'm looking into this now... | 9 | Apr 22 |
| Apr 22 | news@medium.com | Weekly Digest | 🔵 Newsletter | Weekly tech digest from Medium | | 2 | Apr 22 |

---

## Security

- API key is stored in **Script Properties**, never in source code
- `muteHttpExceptions: true` is used on all API calls with manual status code handling — the script never crashes silently
- Email body is truncated to 1500 characters before being sent to the API

---

## License

MIT
