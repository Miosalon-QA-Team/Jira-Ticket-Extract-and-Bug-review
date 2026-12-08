#!/usr/bin/env python3
"""
Bug Review Document Generator
Extracts customer support tickets from Jira and compiles a structured Bug Review document
for weekly or periodic bug review meetings according to the specified review template.
"""

import os
import sys
import re
import argparse
import datetime
from sync_jira_excel import (
    load_config,
    load_date_range_properties,
    verify_jira_auth,
    fetch_all_issues,
    make_jira_request,
    extract_text_from_adf,
    is_freshdesk_status_comment
)

def classify_ticket_type(issue_type_name, summary, first_comment_text, all_comments_text):
    """
    Classifies a ticket into:
    - 'Bug'
    - 'Enhancement'
    - 'Internal Support'
    """
    combined = f"{issue_type_name} {summary} {first_comment_text} {all_comments_text}".lower()

    # 1. Check for Enhancement indicators
    enhancement_patterns = [
        r'\benhancement\b',
        r'\brequirement\b',
        r'\bfeature request\b',
        r'\bproduct enhancement\b',
        r'\boption to add\b',
        r'\badd alternate contact\b',
        r'\badditional country code\b',
        r'\bcheck the feasibility of implementing\b',
        r'\bconsider it as a requirement\b'
    ]
    if any(re.search(pat, combined) for pat in enhancement_patterns):
        # Unless it specifically mentions a bug / fix
        if not re.search(r'\bfix the bug\b|\bbug in\b|\bstopped working\b', combined):
            return "Enhancement"

    # 2. Check for Bug indicators
    bug_patterns = [
        r'\bdevelopment bug\b',
        r'\bbug\b',
        r'\bdowntime\b',
        r'\bnot loading\b',
        r'\bblank page\b',
        r'\bstuck in the processing\b',
        r'\bcamunda stop\b',
        r'\bnot reflecting\b',
        r'\bspelling mistake\b',
        r'\bspelling correction\b',
        r'\berror\b',
        r'\bfacing login issues\b',
        r'\bnot displaying any data\b',
        r'\bfailed\b',
        r'\bnot working\b'
    ]
    if any(re.search(pat, combined) for pat in bug_patterns):
        return "Bug"

    # 3. Check for Internal Support indicators
    internal_support_patterns = [
        r'\bcancel auto-subscription\b',
        r'\bcancel the auto-subscription\b',
        r'\bclear the pending campaigns\b',
        r'\bclear this campaign\b',
        r'\bdeleted a customer record\b',
        r'\bsoft delete\b',
        r'\bretrieved and restored\b',
        r'\bmultiple customer profiles\b',
        r'\bassign an existing customer number\b',
        r'\bworkaround\b',
        r'\btask\b'
    ]
    if any(re.search(pat, combined) for pat in internal_support_patterns):
        return "Internal Support"

    # Default fallback based on Jira issue type name
    if "bug" in issue_type_name.lower():
        return "Bug"
    elif "story" in issue_type_name.lower():
        return "Internal Support"
    else:
        return "Internal Support"

def clean_comment_text(text):
    """Cleans Freshdesk headers, signatures, and account metadata from comment text."""
    if not text:
        return ""
    cleaned = re.sub(r'(?i)Ticket ID:\s*\d+\s*(?:Note Added by|Freshdesk ticket).*?:\s*', '', text)
    cleaned = re.sub(r'(?i)^\s*(hi|dear|hello)\s*(team|tech\s+team|QA\s+team|developers)?\s*[,:!\-\s\u00a0]+', '', cleaned)
    cleaned = re.sub(r'\s*\((?:Account\s*ID|Outlet\s*ID|Contact\s*Number)[^)]*\)', '', cleaned, flags=re.IGNORECASE)
    cleaned = re.split(r'(?i)\b(thank\s+you|thanks|regards|please\s+let\s+us\s+know|kindly\s+check\s+and\s+confirm)\b', cleaned)[0]
    return cleaned.strip()

def derive_meaningful_summary(raw_summary, first_comment_clean, issue_type):
    """
    Derives a clear, meaningful issue summary. Replaces generic summaries like
    'Conversation with [Name]' or 'Regarding [Vague Topic]' with a specific technical summary
    derived from the ticket comments and affected page/feature.
    """
    clean_summary = raw_summary.strip()
    # Strip trailing sign-offs, filler words, or salon name suffixes
    clean_summary = re.sub(r'(?i)\s*[\-|–]\s*(?:kindly\s+investigate|please\s+check|investigate|support\s+team).*$', '', clean_summary).strip()
    clean_summary = re.sub(r'\s*\|\s*[A-Za-z0-9\s&]+(?:Salons?|Barbershop|Spa).*$', '', clean_summary).strip()
    clean_summary = re.sub(r'\s*[\-|–]\s*Celebrate Life.*$', '', clean_summary).strip()
    clean_summary = re.sub(r'(?i)^Regarding\s+', '', clean_summary).strip()

    text = (first_comment_clean + " " + raw_summary).lower()
    if "downtime" in text or "down" in text:
        return "MioSalon Application Downtime & Login Failure"
    if "service reminder" in text:
        return "Service Reminder Insights Not Displaying Data"
    if "stuck in the processing" in text or ("appointments" in text and "stuck" in text):
        return "Appointments Stuck in Processing State Across Outlets"
    if "deleted a customer record" in text or "soft delete" in text:
        return "Accidentally Deleted Customer Record – Data Restoration"
    if "campaign" in text and ("pending" in text or "processing" in text or "clear" in text or "whatsapp" in text):
        return "Promotional Campaign Stuck in Processing Status"
    if "country code" in text:
        return "Add Country Code (+82 South Korea) on Customer 360"
    if "customer 360" in text and ("profile" in text or "number" in text):
        return "Customer 360 – Duplicate Profile & Contact Number Conflict"
    if "plans & billing" in text or "billing page" in text:
        return "Plans & Billing Page Blank / Not Loading"
    if "template" in text and "variable" in text:
        return "WhatsApp Template – Promotional End Date Variable Issue"
    if "spelling" in text:
        return "Spelling Correction in Staff Access Permissions"
    if ("whatsapp" in text or "meta" in text) and ("limit" in text or "messaging limit" in text or "increase" in text):
        return "Increase Meta WhatsApp Daily Messaging Limit"
    if "ai chat bot" in text or "chatbot" in text:
        return "AI Chatbot Not Loading Chats"
    if "invoice" in text and "sms" in text:
        return "Invoice SMS Not Being Received"
    if "login" in text and ("redirect" in text or "login page" in text):
        return "Login Issue – Redirecting Back to Login Page"

    is_generic = bool(re.search(r'(?i)^(?:Conversation with|Request\s+to\b|Issue\s+with\b)', clean_summary)) or len(clean_summary.split()) <= 2
    if not is_generic and len(clean_summary) > 10:
        return clean_summary

    return clean_summary

def identify_issue_cluster(summary, first_comment, all_comments):
    """
    Categorizes tickets into normalized technical issue clusters to detect repetitions.
    """
    text = (summary + " " + first_comment + " " + all_comments).lower()
    
    if ("whatsapp" in text or "meta" in text) and ("limit" in text or "messaging limit" in text or "increase" in text):
        return ("whatsapp_message_limit", "Increase Meta WhatsApp daily messaging limit")
    if "campaign" in text and ("pending" in text or "processing" in text or "clear" in text):
        return ("promotional_campaign_stuck", "Promotional Campaign Stuck in Processing Status")
    if "stuck in the processing" in text or ("appointments" in text and "stuck" in text) or "camunda" in text:
        return ("appointments_stuck", "Appointments Stuck in Processing State")
    if "deleted a customer record" in text or "soft delete" in text:
        return ("customer_record_restoration", "Accidentally Deleted Customer Record Restoration")
    if "service reminder" in text:
        return ("service_reminder_insights", "Service Reminder Insights Not Displaying Data")
    if "login" in text and ("redirect" in text or "page again" in text or "unable to login" in text):
        return ("login_redirect_issue", "Login Issue - Redirecting Back to Login Page")
    if "plans & billing" in text or "billing page" in text:
        return ("plans_billing_loading", "Plans & Billing Page Blank / Not Loading")
    if "country code" in text:
        return ("add_country_code", "Add Country Code (+82 South Korea) on Customer 360")
    if "customer 360" in text and ("profile" in text or "duplicate" in text or "conflict" in text):
        return ("customer_360_duplicate", "Customer 360 - Duplicate Profile / Contact Number Conflict")
    if "spelling" in text:
        return ("spelling_mistake", "Spelling Mistake in Staff Access Permissions")
    if "auto-subscription" in text or "cancel subscription" in text:
        return ("cancel_auto_subscription", "Request to Cancel Auto-Subscription")
    if "downtime" in text or "down" in text:
        return ("application_downtime", "MioSalon Application Downtime")
    if "ai chat bot" in text or "chatbot" in text:
        return ("ai_chatbot_loading", "AI Chat Bot Not Loading Chats")
    if "invoice" in text and "sms" in text:
        return ("invoice_sms", "Invoice SMS Not Being Received")

    cleaned = re.sub(r"[^a-z0-9\s]", "", summary.lower()).strip()
    return (cleaned, summary)

def extract_concise_issue(raw_text, fallback_summary=""):
    """
    Extracts a short, concise, and clear 1-2 sentence description of the exact issue.
    Strictly removes conversational filler, polite requests, and support boilerplate.
    """
    if not raw_text:
        return fallback_summary
    
    # Strip Freshdesk ticket header
    text = re.sub(r'(?i)Ticket ID:\s*\d+\s*(?:Note Added by|Freshdesk ticket).*?:\s*', '', raw_text)
    # Strip greetings
    text = re.sub(r'(?i)^\s*(hi|dear|hello)\s*(team|tech\s+team|QA\s+team|developers)?\s*[,:!\-\s\u00a0]+', '', text)
    # Remove parenthetical Account / Outlet / Contact IDs
    text = re.sub(r'\s*\((?:Account\s*ID|Outlet\s*ID|Contact\s*Number)[^)]*\)', '', text, flags=re.IGNORECASE)
    
    # Strip trailing metadata
    meta_patterns = [
        r'(?i)\bBusiness\s*(?:name|mail\s*id|details)\s*:.*',
        r'(?i)\bAccount\s*id\s*:.*',
        r'(?i)\bOutlet\s*id\s*:.*',
        r'(?i)\bClient\s*details\s*:.*',
        r'(?i)\bAppointment\s*details\s*:.*',
        r'(?i)\bSa\s+clint\b.*'
    ]
    for pat in meta_patterns:
        text = re.split(pat, text)[0].strip()

    # Convert known direct action requests before stripping filler
    text = re.sub(r'(?i)^\s*kindly\s+cancel\s+(?:the\s+)?auto-subscription.*', 'Cancel auto-subscription for client account.', text)
    text = re.sub(r'(?i)^\s*kindly\s+correct\s+the\s+spelling.*', 'Correct spelling in Staff Access Permissions.', text)

    # Remove conversational / polite filler sentences
    filler_patterns = [
        r'(?i)\b(?:we\s+request\s+you\s+to\s+)?kindly\s+(?:help\s+us\s+)?(?:investigate|reprocess|check|resolve|look\s+into|clear|cancel|confirm|share|provide|let\s+us\s+know|correct)[^.\n]*\.?',
        r'(?i)\bplease\s+(?:investigate|check|review|share|verify|reprocess|evaluate)[^.\n]*\.?',
        r'(?i)\bkindly\s+consider\s+this\s+as\s+a\s+product\s+enhancement\s+request[^.\n]*\.?',
        r'(?i)\bevaluate\s+its\s+feasibility\s+and\s+implement\s+them\s+accordingly\.?',
        r'(?i)\bthis\s+ticket\s+is\s+being\s+raised\s+as\s+a\s+reference\s+from\s+the\s+support\s+team\.?',
        r'(?i)\bas\s+shown\s+in\s+the\s+attached\s+screenshot,?\s*',
        r'(?i)\bthe\s+salon\s+now\s+requires\s+the\s+deleted\s+customer\x27s\s+details[^.\n]*\.?',
        r'(?i)\bthank\s+you\b\.?',
        r'(?i)\bthanks\b\.?',
    ]
    for pat in filler_patterns:
        text = re.sub(pat, '', text)

    # Clean leading boilerplate phrases
    text = re.sub(r'(?i)^\s*(?:the\s+client\s+has\s+requested\s+(?:us\s+)?to\s+|request\s+to\s+)?clear\s+the\s+pending\s+campaigns\s+currently\s+running\s+at\s+their\s+outlet\.?\s*(?:upon\s+checking,?\s*(?:we\s+found\s+that\s+one\s+campaign\s+named\s*)?)?', 'Promotional campaign ', text)
    text = re.sub(r'\*is currently in the processing status', '* is currently stuck in processing status', text)
    text = re.sub(r'(?i)^\s*the\s+client\s+has\s+requested\s+(?:an?\s+increase\s+in\s+their|for)\s+meta\s+whatsapp\s+messaging\s+limit\s+to\s+([\d,]+).*', r'Request to increase Meta WhatsApp messaging limit to \1.', text)
    text = re.sub(r'(?i)^\s*when\s+we\s+try\s+to\s+log\s+in\s+with\s+the\s+account[^,]*,\s*', 'When trying to log in, ', text)
    text = re.sub(r'(?i)^\s*the\s+client\s+has\s+reported\s+that\s+', '', text)
    text = re.sub(r'(?i)^\s*the\s+client\s+has\s+reported\s+an\s+issue\s+with\s+(?:the\s+)?', 'Issue with ', text)
    text = re.sub(r'(?i)^\s*the\s+client\s+has\s+requested\s+(?:us\s+)?to\s+', 'Request to ', text)
    text = re.sub(r'(?i)^\s*one\s+of\s+our\s+clients\s+(?:contacted\s+us\s+regarding\s+an?\s+issue\s+while|is\s+facing\s+an\s+issue\s+with)\s+(?:the\s+)?', 'Issue with ', text)
    text = re.sub(r'(?i)^\s*as\s+per\s+the\s+client\x27s?\s+request,?\s*(?:they\s+would\s+like\s+to\s+have\s+)?', 'Request to add ', text)
    text = re.sub(r'(?i)^\s*barberforce\s+barbershop\s+has\s+requested\s+(?:the\s+option\s+to\s+)?', 'Request to ', text)
    text = re.sub(r'(?i)^\s*the\s+customer\s+from\s+[A-Za-z0-9\s]+\s+has\s+', 'Customer has ', text)

    # Clean whitespace & punctuation
    text = re.sub(r'\s+', ' ', text).strip()
    text = text.rstrip(':,.- ')
    if not text:
        text = fallback_summary

    # Limit to 1-2 concise sentences
    sentences = [s.strip() for s in text.split('. ') if s.strip()]
    if len(sentences) > 2:
        text = '. '.join(sentences[:2])
    elif sentences:
        text = '. '.join(sentences)

    if text:
        text = text[0].upper() + text[1:]
        if not text.endswith('.'):
            text += '.'
    return text

def extract_root_cause_or_resolution(comments_list, status=""):
    """
    Extracts Root Cause (RC) and resolution details from the comment history.
    """
    if not comments_list:
        return "Under technical investigation / Pending update"

    rc_texts = []
    resolution_texts = []

    for c in comments_list:
        body = c.get("body_text", "").strip()
        if not body or is_freshdesk_status_comment(body):
            continue
        
        # Ignore requests to find/identify the root cause (e.g. "identify the root cause", "share the root cause")
        if re.search(r'(?i)\b(?:identify|find|share|check|investigate)\s+(?:the\s+)?root\s+cause\b', body):
            continue

        # Check for explicit RC mention (e.g. "RC: Camunda stopped", "Root Cause: DB Migration")
        rc_match = re.search(r'(?i)\bRC\s*[:\-]\s*(.+)', body)
        if rc_match:
            rc_texts.append(rc_match.group(1).strip())
        else:
            match_rc = re.search(r'(?i)\broot\s+cause\s*(?:is|was|[:\-])\s*(.+)', body)
            if match_rc:
                rc_texts.append(match_rc.group(1).strip())

        # Check for developer actions / resolutions
        if re.search(r'(?i)\b(we changed|we cancelled|we fixed|issue is fixed|moved to live|working fine now|all the appointments are processed|as requested we|workaround|its in testings?|has been increased|limit has been increased|as requested,?\s*the|plan is expired|validity in our backend)\b', body):
            clean_res = clean_comment_text(body)
            # Remove multi-line Freshdesk headers if accidentally matched
            clean_res = re.sub(r'\s+', ' ', clean_res).strip()
            if clean_res and len(clean_res) > 5:
                resolution_texts.append(clean_res)

    if rc_texts:
        combined_rc = " | ".join(rc_texts)
        extra_res = ""
        if resolution_texts:
            last_res = resolution_texts[-1].strip()
            # Remove redundant RC portion if already present in last_res
            for r in rc_texts:
                last_res = re.sub(r'(?i)\bRC\s*[:\-]\s*' + re.escape(r), '', last_res).strip()
            last_res = re.sub(r'(?i)^RC\s*[:\-]\s*', '', last_res).strip()
            if last_res and last_res.lower() not in combined_rc.lower():
                extra_res = f" (Action: {last_res})"
        return f"RC: {combined_rc}{extra_res}"
    elif resolution_texts:
        return resolution_texts[-1]
    else:
        # Check if the only comments are support intake
        if status.lower() in ("to do", "open", "in progress"):
            return f"Under technical investigation (Current Status: {status})"
        # Fallback to the latest non-automated comment if short
        for c in reversed(comments_list):
            body = c.get("body_text", "").strip()
            if body and not is_freshdesk_status_comment(body):
                cleaned = clean_comment_text(body)
                cleaned = re.sub(r'\s+', ' ', cleaned).strip()
                if len(cleaned) < 150:
                    return cleaned
        return f"Under review (Current Status: {status})"

def format_date_dmy(date_str):
    """Converts a YYYY-MM-DD string into DD/MM/YYYY format."""
    if not date_str:
        return ""
    try:
        dt = datetime.datetime.strptime(date_str[:10], "%Y-%m-%d")
        return dt.strftime("%d/%m/%Y")
    except Exception:
        return date_str

def generate_bug_review(start_date=None, end_date=None, output_dir=None):
    """
    Main execution logic to fetch Jira data and write the Bug Review document.
    """
    from sync_jira_excel import PROJECT_ROOT
    if not output_dir:
        review_dir = os.path.join(PROJECT_ROOT, "review_document_inputs")
        output_dir = review_dir if os.path.exists(review_dir) else os.path.join(PROJECT_ROOT, "Bug Review preparation i")
    properties = load_date_range_properties()
    if not start_date:
        start_date = properties.get("START_DATE")
    if not end_date:
        end_date = properties.get("END_DATE")

    config = load_config()
    domain = config["JIRA_DOMAIN"]
    email = config["JIRA_EMAIL"]
    api_token = config["JIRA_API_TOKEN"]
    project_key = config["JIRA_PROJECT_KEY"]

    if not verify_jira_auth(domain, email, api_token):
        print("Failed to authenticate with Jira. Exiting.")
        sys.exit(1)

    print(f"Fetching Jira issues for date range: {start_date} to {end_date}...")
    issues = fetch_all_issues(domain, email, api_token, project_key, start_date, end_date)
    print(f"Retrieved {len(issues)} issues from Jira.")

    categorized = {
        "Bug": [],
        "Enhancement": [],
        "Internal Support": []
    }
    all_cluster_items = []

    for idx, issue in enumerate(issues, 1):
        key = issue["key"]
        fields = issue.get("fields", {})
        summary = fields.get("summary", "")
        status = fields.get("status", {}).get("name", "")
        created = fields.get("created", "")[:10]
        raw_type = fields.get("issuetype", {}).get("name", "")

        # Fetch all comments for full context
        url = f"https://{domain}.atlassian.net/rest/api/3/issue/{key}?fields=comment,description"
        try:
            full_data = make_jira_request(url, email, api_token)
            full_fields = full_data.get("fields", {})
            comments = full_fields.get("comment", {}).get("comments", [])
            comments_extracted = []
            for cm in comments:
                comments_extracted.append({
                    "author": cm.get("author", {}).get("displayName", ""),
                    "body_text": extract_text_from_adf(cm.get("body", "")).strip()
                })
        except Exception as e:
            print(f"  Warning: Could not fetch detailed comments for {key}: {e}")
            comments_extracted = []

        first_comment_text = comments_extracted[0]["body_text"] if comments_extracted else ""
        all_comments_text = " ".join(c["body_text"] for c in comments_extracted)

        # Categorize and derive clean summary & concise exact issue
        cat = classify_ticket_type(raw_type, summary, first_comment_text, all_comments_text)
        meaningful_summary = derive_meaningful_summary(summary, first_comment_text, raw_type)
        exact_issue = extract_concise_issue(first_comment_text, meaningful_summary)
        rc_resolution = extract_root_cause_or_resolution(comments_extracted, status)
        cid, cdesc = identify_issue_cluster(summary, first_comment_text, all_comments_text)

        all_cluster_items.append({
            "key": key,
            "ticket_type": cat,
            "cid": cid,
            "cdesc": cdesc
        })

        categorized[cat].append({
            "key": key,
            "jira_type": raw_type,
            "summary": meaningful_summary,
            "created": created,
            "status": status,
            "exact_issue": exact_issue,
            "rc_resolution": rc_resolution
        })

    total_count = len(issues)
    bug_count = len(categorized["Bug"])
    enhancement_count = len(categorized["Enhancement"])
    internal_support_count = len(categorized["Internal Support"])

    # Build the document content following the exact required format
    lines = []
    lines.append(f"# Bug Review Meeting Document")
    if start_date and end_date:
        d_start = format_date_dmy(start_date)
        d_end = format_date_dmy(end_date)
        date_header = f"Period: {d_start} To {d_end}"
    elif start_date:
        date_header = f"Period: From {format_date_dmy(start_date)}"
    elif end_date:
        date_header = f"Period: Until {format_date_dmy(end_date)}"
    else:
        date_header = "Period: All Tickets"

    lines.append(f"**{date_header}**\n")
    lines.append("## Tickets:\n")
    lines.append("| Tickets | Count |")
    lines.append("| :--- | :---: |")
    lines.append(f"| Total Tickets | {total_count} |")
    lines.append(f"| Bugs | {bug_count} |")
    lines.append(f"| Enhancement | {enhancement_count} |")
    lines.append(f"| Internal Support | {internal_support_count} |\n")

    # Repeated Issues Detection
    clusters = {}
    for item in all_cluster_items:
        cid = item["cid"]
        if cid not in clusters:
            clusters[cid] = {
                "type": item["ticket_type"],
                "desc": item["cdesc"],
                "tickets": []
            }
        clusters[cid]["tickets"].append(item["key"])

    repeated_issues = [c for c in clusters.values() if len(c["tickets"]) > 1]

    lines.append("## Repeated Issues:\n")
    if repeated_issues:
        lines.append("| Ticket Type | Ticket Numbers | Issue (Short Description) | Repeated Count |")
        lines.append("| :--- | :--- | :--- | :---: |")
        for r in repeated_issues:
            t_str = ", ".join(sorted(r["tickets"]))
            count_str = f"{len(r['tickets'])} times"
            lines.append(f"| {r['type']} | {t_str} | {r['desc']} | {count_str} |")
        lines.append("")
    else:
        lines.append("None recorded for this period.\n")

    lines.append("## Ticket Details\n")

    # Bugs Section
    lines.append("### Bugs:")
    if categorized["Bug"]:
        for i, item in enumerate(categorized["Bug"], 1):
            lines.append(f"{i}. **{item['key']}**: {item['summary']}")
            lines.append(f"   - **Exact Issue**: {item['exact_issue']}")
            lines.append(f"   - **Root Cause / Resolution**: {item['rc_resolution']}")
            lines.append(f"   - **Status**: {item['status']}\n")
    else:
        lines.append("None recorded for this period.\n")

    # Enhancement Section
    lines.append("### Enhancement:")
    if categorized["Enhancement"]:
        for i, item in enumerate(categorized["Enhancement"], 1):
            lines.append(f"{i}. **{item['key']}**: {item['summary']}")
            lines.append(f"   - **Exact Requirement**: {item['exact_issue']}")
            lines.append(f"   - **Status / Update**: {item['rc_resolution']}")
            lines.append(f"   - **Status**: {item['status']}\n")
    else:
        lines.append("None recorded for this period.\n")

    # Internal Support Section
    lines.append("### Internal Support:")
    if categorized["Internal Support"]:
        for i, item in enumerate(categorized["Internal Support"], 1):
            lines.append(f"{i}. **{item['key']}**: {item['summary']}")
            lines.append(f"   - **Exact Request**: {item['exact_issue']}")
            lines.append(f"   - **Action Taken / Workaround**: {item['rc_resolution']}")
            lines.append(f"   - **Status**: {item['status']}\n")
    else:
        lines.append("None recorded for this period.\n")

    content = "\n".join(lines)

    os.makedirs(output_dir, exist_ok=True)
    filename = f"Bug_Review_{start_date}_to_{end_date}.md" if start_date and end_date else "Bug_Review_Latest.md"
    file_path = os.path.join(output_dir, filename)

    with open(file_path, "w", encoding="utf-8") as f:
        f.write(content)

    print(f"\nBug Review Document generated successfully!")
    print(f"Saved to: {file_path}")
    print(f"Summary: Total: {total_count} | Bugs: {bug_count} | Enhancements: {enhancement_count} | Internal Support: {internal_support_count}")

    return file_path, content

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Generate Bug Review document from Jira.")
    parser.add_argument("--start-date", help="Start date (YYYY-MM-DD)", default=None)
    parser.add_argument("--end-date", help="End date (YYYY-MM-DD)", default=None)
    parser.add_argument("--output-dir", help="Output directory", default=None)
    args = parser.parse_args()

    generate_bug_review(args.start_date, args.end_date, args.output_dir)
