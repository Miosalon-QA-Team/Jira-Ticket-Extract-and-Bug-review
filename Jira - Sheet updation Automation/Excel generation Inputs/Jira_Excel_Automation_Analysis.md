# Jira Open API – Excel Ticket Update Automation
## Complete Technical Analysis Document

---

## 1. Executive Summary

This document provides a complete technical analysis of automating the Excel sheet update process for Jira MIOS project tickets using the **Jira Cloud REST API v3**. The goal is to eliminate manual Excel entry by fetching live ticket data (creation date, ticket number, summary, last comment, status, and type) and syncing it to the existing Excel sheet.

The **Jira Free plan fully supports** this automation through the standard Jira REST API, with no hard blockers — only sensible rate-limit guardrails to be respected during implementation.

---

## 2. Jira Free Plan – API Capability Verification

> [!IMPORTANT]
> The Jira Free plan **does provide** full access to the core Jira REST API v3. All endpoints required for this automation are available without upgrading.

### What the Free Plan Provides

| Capability | Available on Free? | Notes |
|---|---|---|
| REST API v3 access | ✅ Yes | Full access to core endpoints |
| Search issues via JQL | ✅ Yes | `GET /rest/api/3/search` |
| Retrieve issue fields | ✅ Yes | `summary`, `status`, `issuetype`, `created` |
| Retrieve issue comments | ✅ Yes | `GET /rest/api/3/issue/{key}/comment` |
| API Token authentication | ✅ Yes | Via Atlassian account settings |
| Basic Auth (email + token) | ✅ Yes | Standard across all plans |
| Rate-limited access | ⚠️ Yes | Points-based model; more restrictive than paid plans |
| Webhooks (real-time push) | ❌ No | Not available on Free plan |
| Automation Rules | ❌ No | Not available on Free plan |

### Free Plan Rate Limit Summary

Atlassian uses a **points-based rate limiting model** as of 2026:

- Each API request consumes a number of "points" based on operation complexity.
- Two pools apply: **Global hourly pool** (shared across all tenants) and **Per-tenant hourly pool**.
- Free plan tenants have more restrictive per-tenant quotas than Standard/Premium.
- A `HTTP 429 Too Many Requests` response is returned when limits are exceeded, with a `Retry-After` header indicating when to retry.

**Practical Impact for This Use Case:**
Since this automation is for a support ticket tracking sheet (not real-time high-volume data ingestion), and is expected to run periodically (not continuously), the Free plan rate limits will **not be a blocking constraint** under normal usage.

---

## 3. Jira API Endpoints Required

All six Excel columns can be populated using the following two API endpoints:

### Primary Endpoint: Search Issues (JQL)

> [!IMPORTANT]
> Atlassian has sunset the legacy `/rest/api/3/search` endpoint. All JQL searches must use the new `/rest/api/3/search/jql` endpoint, which uses token-based pagination (`nextPageToken`) rather than offset-based pagination (`startAt`).

```
GET https://{your-domain}.atlassian.net/rest/api/3/search/jql
```

**Query Parameters:**

| Parameter | Value | Purpose |
|---|---|---|
| `jql` | `project = MIOS ORDER BY created DESC` | Fetch all MIOS tickets |
| `fields` | `summary,status,issuetype,created,comment` | Limit returned data |
| `maxResults` | `100` | Pagination size (max 100 per page) |
| `nextPageToken` | `string (optional)` | Token to fetch the next page of results |

**Sample Request (cURL):**
```bash
curl -u "user@example.com:<api_token>" \
  --header "Accept: application/json" \
  "https://your-domain.atlassian.net/rest/api/3/search/jql?jql=project%3DMIOS&fields=summary,status,issuetype,created,comment&maxResults=100"
```

### Secondary Endpoint: Issue Comments (if comment not included in search response)

```
GET https://{your-domain}.atlassian.net/rest/api/3/issue/{issueKey}/comment?orderBy=-created&maxResults=1
```

This returns only the most recent comment for a given ticket — minimizing API call volume.

---

## 4. Authentication Mechanism

| Authentication Method | Status | Details |
|---|---|---|
| Basic Auth (email + API token) | ✅ Recommended | Use email as username, API token as password |
| OAuth 2.0 | ✅ Supported | More secure for production; more complex to set up |
| Personal Access Token (PAT) | ✅ Supported | Scoped token from Atlassian account settings |
| Password-based Auth | ❌ Deprecated | Not supported on Jira Cloud |

**How to Generate an API Token:**
1. Go to: [https://id.atlassian.com/manage-profile/security/api-tokens](https://id.atlassian.com/manage-profile/security/api-tokens)
2. Click **Create API token**
3. Label it (e.g., `MIOS Excel Sync`) and save it securely
4. Use it as the password in HTTP Basic Auth

**Security Best Practice:** Store credentials in environment variables or a `.env` file, never hardcode them in the script.

```python
import os
EMAIL = os.getenv("JIRA_EMAIL")
API_TOKEN = os.getenv("JIRA_API_TOKEN")
```

---

## 5. Required Setup Inputs & Configuration

To automate the Excel ticket update process, the Python script requires several configurations, API credentials, and path mappings. It is recommended to supply these inputs via a local `.env` configuration file to ensure security and ease of setup.

### A. Required Configuration Inputs

| Input Category | Variable Name | Type | Description / Example |
| :--- | :--- | :--- | :--- |
| **Jira Credentials** | `JIRA_EMAIL` | String | Atlassian account email address (e.g., `support@example.com`). |
| | `JIRA_API_TOKEN` | String | API token generated from your Atlassian account settings. *Never hardcode.* |
| **Jira API Settings**| `JIRA_DOMAIN` | String | The prefix of your Jira URL (e.g., `your-domain` in `your-domain.atlassian.net`). |
| | `JIRA_PROJECT_KEY`| String | The identifier of the Jira project to sync (e.g., `MIOS`). |
| **Excel Target** | `EXCEL_FILE_PATH` | Path | Absolute or relative path to the Excel workbook (e.g., `./customer_tickets.xlsx`). |
| | `EXCEL_SHEET_NAME`| String | (Optional) Name of the sheet/tab to update. Defaults to the active sheet. |

### B. Excel Column Mapping Inputs

In order to make the script resilient to changes in the Excel sheet layout, the mapping of Jira fields to Excel columns should be configurable:

* **Ticket Creation Date Column** (Default: Column `A` or index `1`)
* **Ticket Number Column** (Default: Column `B` or index `2`) - *Used as the unique primary key for matching*
* **Summary Column** (Default: Column `C` or index `3`)
* **Last Comment Column** (Default: Column `D` or index `4`)
* **Ticket Status Column** (Default: Column `E` or index `5`)
* **Ticket Type Column** (Default: Column `F` or index `6`)

These column identifiers can be parsed dynamically (e.g., `A`, `B`, `C` or `1`, `2`, `3`) by the `openpyxl` reader/writer.

### C. Recommended Configuration File Structure (`.env`)

Create a `.env` file in the same directory as the script. The script will load these inputs at runtime using `python-dotenv`:

```env
# Jira API Authentication & Scope
JIRA_DOMAIN="your-domain"
JIRA_EMAIL="your-email@example.com"
JIRA_API_TOKEN="your_atlassian_api_token_here"
JIRA_PROJECT_KEY="MIOS"

# Excel Storage Configuration
EXCEL_FILE_PATH="/Users/vinothpandian/Documents/Jia - Sheet updation Automation/Support_Tickets.xlsx"
EXCEL_SHEET_NAME="Tickets"

# Optional Layout Column Mapping (A=1, B=2, C=3, D=4, E=5, F=6, etc.)
COL_CREATION_DATE="A"
COL_TICKET_NUMBER="B"
COL_SUMMARY="C"
COL_LAST_COMMENT="D"
COL_STATUS="E"
COL_TICKET_TYPE="F"
```

---

## 6. Complete Data Field Mapping

| Excel Column | Jira REST API Field | JSON Path | Transformation Required |
|---|---|---|---|
| **Ticket Creation Date** | `created` | `fields.created` | Convert ISO 8601 → `DD/MM/YYYY` or locale format |
| **Ticket Number** | Issue Key | `key` | No transformation; used as-is (e.g., `MIOS-123`) |
| **Summary** | `summary` | `fields.summary` | No transformation; plain text |
| **Last Comment** | `comment.comments[-1].body` | `fields.comment.comments` (last element) | Extract `.body` text; strip Atlassian Document Format (ADF) markup if using API v3 |
| **Ticket Status** | `status` | `fields.status.name` | No transformation; plain string (e.g., `Open`, `In Progress`, `Closed`) |
| **Ticket Type** | `issuetype` | `fields.issuetype.name` | No transformation; plain string (e.g., `Bug`, `Task`, `Story`) |

### Important Note: Atlassian Document Format (ADF) for Comments

Jira REST API v3 returns comment body content in **ADF (Atlassian Document Format)** — a JSON structure, not plain text.

**Example ADF response:**
```json
{
  "body": {
    "type": "doc",
    "version": 1,
    "content": [
      {
        "type": "paragraph",
        "content": [{ "type": "text", "text": "Customer issue resolved." }]
      }
    ]
  }
}
```

**Transformation Required:** A small utility function must extract plain text from the ADF structure before writing to Excel.

```python
def extract_text_from_adf(adf_body):
    """Recursively extract plain text from Atlassian Document Format."""
    if not adf_body:
        return ""
    text_parts = []
    for node in adf_body.get("content", []):
        if node.get("type") == "text":
            text_parts.append(node.get("text", ""))
        else:
            text_parts.append(extract_text_from_adf(node))
    return " ".join(text_parts).strip()
```

---

## 7. Proposed Automation Flow (Detailed)

```
┌─────────────────────────────────────────────────────────────────┐
│                    AUTOMATION TRIGGER                           │
│              (Manual / Scheduled Run)                           │
└────────────────────────┬────────────────────────────────────────┘
                         │
                         ▼
┌─────────────────────────────────────────────────────────────────┐
│  STEP 1: Load Configuration                                     │
│  - Read credentials from environment variables                  │
│  - Set Jira domain, project key (MIOS), Excel file path         │
└────────────────────────┬────────────────────────────────────────┘
                         │
                         ▼
┌─────────────────────────────────────────────────────────────────┐
│  STEP 2: Fetch Jira Tickets via REST API                        │
│  - Call GET /rest/api/3/search/jql with JQL: project = MIOS     │
│  - Paginate using nextPageToken (100 per page)                  │
│  - Fields: summary, status, issuetype, created, comment         │
└────────────────────────┬────────────────────────────────────────┘
                         │
                         ▼
┌─────────────────────────────────────────────────────────────────┐
│  STEP 3: Transform Data                                         │
│  - Parse created date → formatted date string                   │
│  - Extract issuetype.name, status.name                          │
│  - Extract last comment body from ADF → plain text              │
└────────────────────────┬────────────────────────────────────────┘
                         │
                         ▼
┌─────────────────────────────────────────────────────────────────┐
│  STEP 4: Load Existing Excel Sheet                              │
│  - Open workbook using openpyxl                                 │
│  - Read existing Ticket Numbers into a lookup dictionary        │
└────────────────────────┬────────────────────────────────────────┘
                         │
                         ▼
┌─────────────────────────────────────────────────────────────────┐
│  STEP 5: Compare and Sync                                       │
│  - For each Jira ticket:                                        │
│    • If ticket exists in Excel → UPDATE changed fields          │
│    • If ticket is new → CREATE new row                          │
└────────────────────────┬────────────────────────────────────────┘
                         │
                         ▼
┌─────────────────────────────────────────────────────────────────┐
│  STEP 6: Save Excel File                                        │
│  - Save workbook to disk                                        │
│  - Log sync result (X updated, Y created)                       │
└─────────────────────────────────────────────────────────────────┘
```

---

## 8. Recommended Technology Stack

| Component | Recommended Tool | Reason |
|---|---|---|
| Language | **Python 3.10+** | Mature ecosystem, easy to maintain, wide library support |
| HTTP Client | **`requests`** | Simple, battle-tested Jira API calls |
| Excel Handling | **`openpyxl`** | Read/write `.xlsx` files directly |
| Config/Secrets | **`python-dotenv`** | Load credentials from `.env` file |
| Logging | **`logging`** (stdlib) | Built-in, no additional install required |
| Scheduling | **`schedule`** or **Task Scheduler / cron** | Lightweight periodic execution |

**Install command:**
```bash
pip install requests openpyxl python-dotenv
```

---

## 9. Error Handling Analysis

All scenarios from the requirements are addressed below:

| Error Scenario | Detection Method | Recommended Handling |
|---|---|---|
| **Jira API unavailable** | `ConnectionError` or `Timeout` exception | Retry up to 3 times with exponential backoff; log failure; abort gracefully |
| **Authentication failure** | HTTP `401 Unauthorized` response | Log error with masked credentials hint; do not retry; alert operator |
| **API rate limit exceeded** | HTTP `429 Too Many Requests` | Read `Retry-After` header; wait and retry; implement exponential backoff |
| **Invalid Jira project** | HTTP `400 Bad Request` or empty result set | Log warning; abort; notify operator to verify project key |
| **Ticket not found** | Empty search result | Skip; log as informational; not an error for ongoing sync |
| **Missing comment** | Empty `comment.comments` list | Write empty string to Excel; do not fail |
| **Missing ticket type** | `issuetype` field is null/None | Write `"Unknown"` or blank; log warning |
| **Excel file unavailable** | `FileNotFoundError` | Log error; abort; notify operator to verify path |
| **Excel file locked/open** | `PermissionError` during save | Retry after 30s; log warning; suggest closing file |
| **Duplicate ticket numbers** | Duplicate `key` values in Excel | During load, use last-found row for update; log warning about duplicate |
| **Network failure** | `socket.timeout`, `ConnectionResetError` | Retry up to 3 times; log each attempt; abort on final failure |
| **Partial synchronization failure** | Exception during mid-sync | Catch per-ticket; continue with remaining; log failed ticket keys at end |

### Logging Strategy

```python
import logging

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler("jira_sync.log"),
        logging.StreamHandler()  # Also print to console
    ]
)
```

**Log Levels:**
- `INFO` → Successful syncs, ticket counts, start/end timestamps
- `WARNING` → Missing fields, duplicate tickets, skipped tickets
- `ERROR` → Authentication failure, file not found, total sync failure
- `DEBUG` → Raw API responses (optional, for troubleshooting)

### Retry Mechanism

```python
import time

def api_call_with_retry(func, max_retries=3):
    for attempt in range(max_retries):
        try:
            return func()
        except Exception as e:
            wait = 2 ** attempt  # 1s, 2s, 4s
            logging.warning(f"Attempt {attempt + 1} failed: {e}. Retrying in {wait}s...")
            time.sleep(wait)
    raise Exception("All retry attempts exhausted.")
```

---

## 10. Scheduling Recommendation

### Comparison of Scheduling Options

| Option | Pros | Cons | Recommended For |
|---|---|---|---|
| **Manual execution** | Full control, zero infrastructure | Requires human intervention; easy to forget | Small teams with low ticket volumes |
| **Task Scheduler (Windows)** | Built-in OS tool; no extra software | Windows-only; harder to monitor | Windows server environments |
| **cron job (macOS/Linux)** | Lightweight, built-in, reliable | No built-in alerting; needs server | Mac/Linux environments |
| **Python `schedule` library** | Pure Python, easy to configure | Requires the script to always be running | Scripts running in a long-lived process |

### Recommendation for Jira Free Plan

> [!TIP]
> **Recommended**: Manual execution via a double-clickable Python script or shell shortcut, run **once at the start of each workday** (or after each support session).

**Rationale:**
1. Jira Free plan has no webhooks — real-time sync is impossible without additional infrastructure.
2. Customer support ticket sheets do not require second-by-second accuracy.
3. A **once-daily sync** (e.g., `9:00 AM`) or **on-demand run** strikes the right balance between freshness and API consumption.
4. If a scheduled option is preferred: a **cron job** (macOS/Linux) or **Windows Task Scheduler** job running daily is the most practical approach with no additional dependencies.

**Suggested Sync Frequency:**
- **Minimum:** Once per day (beginning of business day)
- **Optimal:** Twice per day (9:00 AM + 2:00 PM) for active support periods
- **Maximum:** Every 30 minutes (only if urgent, monitoring rate limit headers carefully)

---

## 11. Pagination Handling

Jira's search/jql API returns a maximum of **100 issues per page**. For projects with more than 100 tickets, the script must paginate using the token-based pagination method (using `nextPageToken`):

```python
def fetch_all_issues(jira_url, auth, jql, fields):
    all_issues = []
    next_page_token = None
    max_results = 100

    while True:
        params = {
            "jql": jql,
            "fields": fields,
            "maxResults": max_results
        }
        if next_page_token:
            params["nextPageToken"] = next_page_token

        response = requests.get(f"{jira_url}/rest/api/3/search/jql", params=params, auth=auth)
        response.raise_for_status()
        data = response.json()

        issues = data.get("issues", [])
        all_issues.extend(issues)

        next_page_token = data.get("nextPageToken")
        if not next_page_token:
            break

    return all_issues
```

---

## 12. Excel Update Logic

### Row Matching Strategy

- **Primary Key:** `Ticket Number` (Column B in Excel) — unique per ticket.
- On script startup, load all existing ticket numbers into a dictionary: `{ "MIOS-123": row_number }`.
- For each Jira ticket fetched:
  - If found in dictionary → update that row's cells
  - If not found → append a new row at the bottom

### Update vs. Insert Decision Table

| Condition | Action |
|---|---|
| Ticket exists, data changed | Update specific cells (Status, Last Comment, etc.) |
| Ticket exists, data unchanged | Skip (no write operation needed) |
| Ticket is new (not in Excel) | Append new row |
| Ticket in Excel but not in Jira | Leave untouched (do not delete) |

---

## 13. Known Limitations and Constraints

| Limitation | Impact | Mitigation |
|---|---|---|
| **No Webhooks on Free plan** | Cannot do real-time sync | Use scheduled or manual polling |
| **ADF comment format** | Comments need text extraction | Implement ADF-to-text parser |
| **Max 100 results per API page** | Large projects need pagination | Implement token-based pagination loop (`nextPageToken`) |
| **Excel file must be closed** | Saving fails if file is open in Excel | Detect `PermissionError`; prompt user to close file |
| **API token expiry** | Script fails silently if token expires | Set a calendar reminder to renew token; log `401` clearly |
| **No real-time status** | Excel may be 24h behind Jira | Acceptable for support ticket tracking use case |
| **Free plan quota** | Heavy use may hit rate limits | Batch requests; add delays between pages |

---

## 14. Security Considerations

| Area | Risk | Recommendation |
|---|---|---|
| **API Token storage** | Token exposed in source code | Store in `.env` file; add `.env` to `.gitignore` |
| **Excel file path** | Hardcoded path fails on other machines | Use relative or configurable path via config file |
| **Jira permissions** | Script user sees only permitted data | Create a dedicated read-only service account in Jira |
| **Log file contents** | Logs may capture sensitive ticket data | Avoid logging raw API responses in production |
| **Token rotation** | Stale tokens are a security risk | Rotate API tokens every 90 days |

---

## 15. Feasibility Verdict

| Criterion | Assessment |
|---|---|
| **Jira Free API availability** | ✅ Fully available |
| **All 6 required fields accessible** | ✅ Yes — via `search` + `comment` endpoints |
| **Authentication possible** | ✅ Yes — via API token |
| **Excel update achievable** | ✅ Yes — via `openpyxl` |
| **Rate limits a blocker** | ❌ No — for daily/bi-daily sync, limits are not a concern |
| **Webhooks required** | ❌ No — polling is sufficient for this use case |
| **Overall feasibility** | ✅ **HIGH — Fully feasible with no blockers** |

---

## 16. Summary of Gaps in the Original Issue Document

> [!NOTE]
> The original Issue document referenced analysis sections 1–8 but the document only contained body text for **Error Handling (section noted as ".")**, **Scheduling (section 9)**, and **Data Mapping (section 10)**. The following sections were referenced in the document but had no detail:

| Missing Section | What It Should Cover |
|---|---|
| Section 1 | Jira Free Plan API Capability Assessment |
| Section 2 | Authentication Methods |
| Section 3 | Jira API Endpoints & Field Reference |
| Section 4 | Data Flow Diagram |
| Section 5 | Technology Stack Recommendation |
| Section 6 | Pagination Strategy |
| Section 7 | Excel Read/Write Logic |
| Section 8 | *(Not clearly defined in original doc)* |

All of the above have been covered comprehensively in this analysis document.

---

*Analysis prepared on: 2026-08-24*
*Based on: Jira Cloud REST API v3 documentation and Jira Free plan capabilities as of 2026*
