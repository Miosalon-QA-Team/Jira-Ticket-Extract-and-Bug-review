#!/usr/bin/env python3
import os
import sys
import re
import json
import base64
import argparse
import datetime
import urllib.request
import urllib.parse
import urllib.error

# Ensure we can import openpyxl
try:
    import openpyxl
except ImportError:
    print("Error: The 'openpyxl' library is required to run this script.")
    print("Please install it using: pip install openpyxl")
    sys.exit(1)

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
PROJECT_ROOT = os.path.abspath(os.path.join(SCRIPT_DIR, "..")) if os.path.basename(SCRIPT_DIR) in ("scripts", "python_scripts", "src") else SCRIPT_DIR

def find_file(relative_name):
    """Searches for configuration or input files in standard project directories."""
    candidates = [
        os.path.join(PROJECT_ROOT, "common_inputs", relative_name),
        os.path.join(PROJECT_ROOT, relative_name),
        os.path.join(SCRIPT_DIR, "common_inputs", relative_name),
        os.path.join(SCRIPT_DIR, relative_name),
        os.path.join(os.getcwd(), "common_inputs", relative_name),
        os.path.join(os.getcwd(), relative_name),
    ]
    for p in candidates:
        if os.path.exists(p):
            return p
    return None

def load_config():
    """
    Loads configuration settings. First checks for a .env file,
    then falls back to parsing the local 'Credentials' text file.
    """
    config = {
        "JIRA_DOMAIN": "",
        "JIRA_EMAIL": "",
        "JIRA_API_TOKEN": "",
        "JIRA_PROJECT_KEY": "MIOS",
        "EXCEL_FILE_PATH": "Jira status.xlsx",
        "EXCEL_SHEET_NAME": "Sheet1",
        "GEMINI_API_KEY": os.getenv("GEMINI_API_KEY", "")
    }

    # 1. Parse local .env file if it exists
    env_path = find_file(".env")
    if env_path:
        print(f"Loading configuration from {env_path}...")
        with open(env_path, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#"):
                    continue
                if "=" in line:
                    k, v = line.split("=", 1)
                    config[k.strip().upper()] = v.strip().strip('"').strip("'")

    # 2. Fallback to parsing the Credentials file if username or token is missing
    if not config["JIRA_EMAIL"] or not config["JIRA_API_TOKEN"]:
        cred_path = find_file("Credentials")
        if cred_path:
            print(f"Loading credentials from fallback file: {cred_path}...")
            with open(cred_path, "r", encoding="utf-8") as f:
                for line in f:
                    line = line.strip()
                    if line.startswith("User Name:"):
                        config["JIRA_EMAIL"] = line.split("User Name:", 1)[1].strip()
                    elif line.startswith("API Key:"):
                        config["JIRA_API_TOKEN"] = line.split("API Key:", 1)[1].strip()
                    elif line.startswith("Domain:"):
                        domain_url = line.split("Domain:", 1)[1].strip()
                        # Extract the subdomain (e.g. waffor from https://waffor.atlassian.net)
                        match = re.search(r'https?://([^.]+)\.atlassian\.net', domain_url)
                        if match:
                            config["JIRA_DOMAIN"] = match.group(1)
                        else:
                            config["JIRA_DOMAIN"] = domain_url

    # Check for mandatory inputs
    missing = []
    if not config["JIRA_DOMAIN"]:
        missing.append("Jira Domain")
    if not config["JIRA_EMAIL"]:
        missing.append("Jira Email (User Name)")
    if not config["JIRA_API_TOKEN"]:
        missing.append("Jira API Token (API Key)")

    if missing:
        print(f"Configuration Error: Missing required credentials: {', '.join(missing)}")
        print("Please configure them in 'common_inputs/Credentials' or '.env'.")
        sys.exit(1)

    return config

def load_date_range_properties():
    """
    Loads START_DATE, END_DATE, ENGINEER_NAME, and QA_NAME from config.properties if it exists.
    """
    props = {"START_DATE": None, "END_DATE": None, "ENGINEER_NAME": "Vinoth", "QA_NAME": "Vinoth Pandian S"}
    prop_path = find_file("config.properties")
    if prop_path:
        with open(prop_path, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#") or line.startswith(";"):
                    continue
                if "=" in line:
                    k, v = line.split("=", 1)
                    key = k.strip().upper()
                    val = v.strip().strip('"').strip("'")
                    if key in props:
                        props[key] = val if val else None
    return props

def get_next_excel_filename(base_name="Jira Status"):
    """
    Returns the next available versioned filename inside excel_inputs/ or project root.
    """
    excel_dir = os.path.join(PROJECT_ROOT, "excel_inputs")
    output_dir = excel_dir if os.path.exists(excel_dir) else PROJECT_ROOT
    os.makedirs(output_dir, exist_ok=True)
    version = 1
    while True:
        filename = f"{base_name} V{version}.xlsx"
        full_path = os.path.join(output_dir, filename)
        if not os.path.exists(full_path):
            return full_path
        version += 1

def validate_date(date_str):
    """Validates that the string matches YYYY-MM-DD format."""
    try:
        datetime.datetime.strptime(date_str, "%Y-%m-%d")
        return True
    except ValueError:
        return False

def extract_text_from_adf(adf_node):
    """
    Recursively extracts plain text from Atlassian Document Format (ADF).
    Preserves line breaks and paragraph structure.
    """
    if not adf_node:
        return ""
    
    if isinstance(adf_node, dict):
        node_type = adf_node.get("type")
        if node_type == "text":
            return adf_node.get("text", "")
        elif node_type == "hardBreak":
            return "\n"
        
        parts = []
        for key, value in adf_node.items():
            if key in ("content", "body"):
                if isinstance(value, list):
                    for child in value:
                        parts.append(extract_text_from_adf(child))
                else:
                    parts.append(extract_text_from_adf(value))
        
        if node_type in ("paragraph", "heading", "listItem"):
            return "".join(parts) + "\n"
        return "".join(parts)
        
    elif isinstance(adf_node, list):
        return "".join(extract_text_from_adf(child) for child in adf_node)
        
    return ""

def make_jira_request(url, email, api_token):
    """Executes a GET request to the Jira API using basic auth."""
    auth_str = f"{email}:{api_token}"
    auth_bytes = auth_str.encode('utf-8')
    auth_b64 = base64.b64encode(auth_bytes).decode('utf-8')

    headers = {
        "Accept": "application/json",
        "Authorization": f"Basic {auth_b64}"
    }

    req = urllib.request.Request(url, headers=headers)
    try:
        with urllib.request.urlopen(req, timeout=15) as response:
            if response.getcode() == 200:
                return json.loads(response.read().decode('utf-8'))
            else:
                raise Exception(f"HTTP response status code: {response.getcode()}")
    except urllib.error.HTTPError as e:
        error_msg = e.read().decode('utf-8')
        try:
            parsed_err = json.loads(error_msg)
            msgs = parsed_err.get("errorMessages", [])
            if msgs:
                raise Exception(f"Jira API Error: {', '.join(msgs)}")
        except json.JSONDecodeError:
            pass
        raise Exception(f"HTTP {e.code}: {e.reason}\nResponse: {error_msg}")

def fetch_first_comment(domain, email, api_token, issue_key):
    """Fetches the single oldest (first) comment for an issue."""
    url = f"https://{domain}.atlassian.net/rest/api/3/issue/{issue_key}/comment?orderBy=created&maxResults=1"
    try:
        data = make_jira_request(url, email, api_token)
        comments = data.get("comments", [])
        if comments:
            return extract_text_from_adf(comments[0].get("body")).strip()
    except Exception as e:
        print(f"  Warning: Failed to fetch first comment details for {issue_key}: {e}")
    return ""

def is_freshdesk_status_comment(text):
    """
    Checks if a comment is an automated Freshdesk status change notification, e.g.:
    'Ticket ID: 23466 - Freshdesk ticket status changed to : Closed'
    """
    if not text:
        return False
    return bool(re.search(r'Freshdesk ticket status changed to', text, re.IGNORECASE))

def select_rc_comment_from_list(comments_list):
    """
    Given a list of comments in chronological order (oldest to newest),
    selects the latest comment that is not an automated Freshdesk status change.
    If the latest comment is a status change, it chooses the comment before it.
    """
    if not comments_list:
        return ""
    
    for c in reversed(comments_list):
        text = extract_text_from_adf(c.get("body")).strip()
        if text and not is_freshdesk_status_comment(text):
            return text
            
    # Fallback to the latest comment if all comments were status changes
    return extract_text_from_adf(comments_list[-1].get("body")).strip()

def fetch_last_comment(domain, email, api_token, issue_key):
    """
    Fetches recent comments for an issue (newest first) and returns the latest
    comment that is not an automated Freshdesk status change.
    If the latest comment is a status change, it chooses the comment before it.
    """
    url = f"https://{domain}.atlassian.net/rest/api/3/issue/{issue_key}/comment?orderBy=-created&maxResults=10"
    try:
        data = make_jira_request(url, email, api_token)
        comments = data.get("comments", [])
        # Since orderBy=-created, comments are ordered newest first
        for c in comments:
            text = extract_text_from_adf(c.get("body")).strip()
            if text and not is_freshdesk_status_comment(text):
                return text
        
        # Fallback to newest comment if all fetched comments were status changes
        if comments:
            return extract_text_from_adf(comments[0].get("body")).strip()
    except Exception as e:
        print(f"  Warning: Failed to fetch last comment details for {issue_key}: {e}")
    return ""

def verify_jira_auth(domain, email, api_token):
    """Verifies Jira authentication and access to current user account."""
    url = f"https://{domain}.atlassian.net/rest/api/3/myself"
    try:
        data = make_jira_request(url, email, api_token)
        user_name = data.get("displayName", email)
        print(f"Jira Authentication: Connected as '{user_name}' ({email})")
        return True
    except Exception as e:
        print(f"\n[!] Jira Authentication Failed: {e}")
        print("Please verify/update your Jira API Token in the 'Credentials' file or '.env'.")
        print("You can generate a new token at: https://id.atlassian.net/manage-profile/security/api-tokens\n")
        return False


def ask_gemini_to_rephrase(comment_text, api_key):
    """Calls the Gemini API to summarize/rephrase the comment into a short issue."""
    prompt = (
        "You are a technical support analyst. Extract a short, action-oriented, and specific issue summary "
        "(max 8-10 words, e.g. 'Clear pending campaigns', 'Increase Meta WhatsApp messaging limits', "
        "'Enable Gallery Settings', 'Slow Online Booking page loading', 'Unable to change appointments using drag-and-drop') "
        "from the following support ticket comment. Focus on the exact technical request or problem. "
        "Correct any spelling errors, grammar mistakes, or run-on word typos (for example, fix 'campaignclient' to 'campaign', "
        "'intiate' to 'initiate', 'poending' to 'pending') in the summary. "
        "Return ONLY the plain text summary, without quotes or extra text.\n\n"
        f"Comment: {comment_text}"
    )
    
    url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent?key={api_key}"
    payload = {
        "contents": [{
            "parts": [{"text": prompt}]
        }]
    }
    
    try:
        req = urllib.request.Request(
            url,
            data=json.dumps(payload).encode('utf-8'),
            headers={"Content-Type": "application/json"}
        )
        with urllib.request.urlopen(req, timeout=10) as response:
            if response.getcode() == 200:
                result = json.loads(response.read().decode('utf-8'))
                candidates = result.get("candidates", [])
                if candidates:
                    parts = candidates[0].get("content", {}).get("parts", [])
                    if parts:
                        text = parts[0].get("text", "").strip()
                        text = text.strip('"').strip("'").strip()
                        return text
    except Exception as e:
        print(f"  Warning: Gemini API call failed: {e}. Falling back to rule-based summary.")
    return None

def classify_comment(text, gemini_api_key=None):
    """
    Categorizes the issue and extracts a clean request summary based on first comment content.
    """
    if not text:
        return "General Support", "No comments found"

    # Normalize text for keyword matching (lowercase, single spaced)
    normalized = " ".join(text.lower().split())
    
    # 1. Classify "Issue Case"
    matched_cases = []
    if "campaign" in normalized:
        matched_cases.append("Campaign")
    if "whatsapp" in normalized or "whats app" in normalized:
        matched_cases.append("WhatsApp Integration")
    if "gallery" in normalized:
        matched_cases.append("Gallery Settings")
    if "online booking" in normalized or "booking page" in normalized:
        matched_cases.append("Online Booking")
    if any(k in normalized for k in ["appointment", "drag-and-drop", "drag option"]):
        matched_cases.append("Appointments")
    if "report" in normalized or "consolidation report" in normalized:
        matched_cases.append("Reports")
    if any(k in normalized for k in ["invoice", "billing", "payment"]):
        matched_cases.append("Billing / Invoices")
    if "staff" in normalized or "employee" in normalized:
        matched_cases.append("Staff Management")
    if "product" in normalized or "stock" in normalized:
        matched_cases.append("Product / Inventory")
        
    issue_case = " / ".join(matched_cases) if matched_cases else "General Support"
        
    # 2. Extract "Issue Sub Case" (isolated short description of the request)
    issue_sub_case = ""
    
    if gemini_api_key:
        rephrased = ask_gemini_to_rephrase(text, gemini_api_key)
        if rephrased:
            issue_sub_case = rephrased

    if not issue_sub_case:
        # Strip automated Freshdesk ticket headings if present
        clean_text = re.sub(r'(?i)Ticket ID:\s*\d+\s*Note Added by.*?:', '', text).strip()
        
        # Strip leading greetings
        clean_text = re.sub(r'(?i)^\s*(hi|dear|hello)\s*(team|tech\s+team|QA\s+team|developers)?\s*[,:!\-\s\u00a0]+', '', clean_text).strip()
        
        # Prioritized patterns to search for within the text
        action_patterns = [
            r'(?i)\bunable\s+to\b',
            r'(?i)\bclient\s+is\s+facing\b',
            r'(?i)\bissue\s+with\b',
            r'(?i)\bkindly\b',
            r'(?i)\bplease\b'
        ]
        
        target_clause = ""
        for pattern in action_patterns:
            match = re.search(pattern, clean_text)
            if match:
                # Slice text from the matched keyword onward
                clause = clean_text[match.start():]
                
                # Split and discard common trailing sign-offs / closures
                clause = re.split(r'(?i)\b(thanks|thank\s+you|please\s+let\s+us|please\s+confirm)\b', clause)[0].strip()
                
                # If the clause is still long and contains double spaces (used as segment delimiters in single-line text), take the first segment
                if len(clause) > 120 and "  " in clause:
                    segments = [seg.strip() for seg in clause.split("  ") if seg.strip()]
                    if segments:
                        clause = segments[0]
                
                target_clause = clause
                break

        # If no pattern-based clause was found, fall back to parsing by lines/sentences
        if not target_clause:
            lines = [line.strip() for line in clean_text.split('\n') if line.strip()]
            if lines:
                target_clause = lines[0]

        if target_clause:
            sub_case = target_clause
            # Clean request prefixes
            sub_case = re.sub(r'(?i)^(kindly|please|the\s+)?\s*(enable|disable|increase|decrease|clear|fix|update|add|delete|remove|change|check|resolve|investigate)\s+', r'\2 ', sub_case)
            sub_case = re.sub(r'(?i)^(unable\s+to\s+)', 'Unable to ', sub_case)
            sub_case = re.sub(r'(?i)^(the\s+)?client\s+is\s+facing\s+an\s+issue\s+with\s+(the\s+)?', 'Issue with ', sub_case)
            sub_case = re.sub(r'(?i)^(client\s+is\s+facing\s+the\s+following\s+issues?\s+while\s+managing\s+)', 'Issue managing ', sub_case)
            sub_case = re.sub(r'(?i)^(the\s+)?client\s+is\s+facing\s+the\s+following\s+issues?\s+', 'Issue with ', sub_case)
            
            # Rephrasing cleanups:
            # 1. Split at secondary clauses (want to, so that, as follows, for the account, for the below, in all outlets, while managing)
            sub_case = re.split(r'(?i)\b(want\s+to|so\s+that|as\s+follows|for\s+the\s+account|for\s+the\s+below|in\s+all\s+outlets|while\s+managing)\b', sub_case)[0].strip()
            
            # 2. Strip trailing punctuation
            sub_case = sub_case.rstrip(".,:;!?")
            
            # 3. Clean articles after verbs / issue statements (e.g. "enable the gallery" -> "enable gallery")
            sub_case = re.sub(r'(?i)^(enable|disable|increase|decrease|clear|fix|update|add|delete|remove|change|check|resolve|investigate|issue\s+with)\s+(the|a|an)\s+', r'\1 ', sub_case)
            
            # 4. Clean articles after conjunctions (e.g. "and the product" -> "and product")
            sub_case = re.sub(r'(?i)\band\s+(the|a|an)\s+', 'and ', sub_case)

            # 5. Clean common typos / grammar mistakes in fallback mode
            typo_corrections = {
                r'\bcampaignclient\b': 'campaign client',
                r'\bwhatsappintegration\b': 'WhatsApp integration',
                r'\bbookingpage\b': 'booking page',
                r'\btechteam\b': 'tech team',
                r'\bintiate\b': 'initiate',
                r'\bpoending\b': 'pending',
                r'\bupdationg\b': 'updating',
                r'\bclinet\b': 'client',
                r'\bwhats\s*app\b': 'WhatsApp',
                r'\bmeta\b': 'Meta'
            }
            for typo, correction in typo_corrections.items():
                sub_case = re.sub(typo, correction, sub_case, flags=re.IGNORECASE)

            sub_case = sub_case.strip()
            if sub_case:
                # Capitalize first letter
                sub_case = sub_case[0].upper() + sub_case[1:]
                
            issue_sub_case = sub_case
            
    if not issue_sub_case:
        issue_sub_case = "Review first comment"
        
    return issue_case, issue_sub_case

def fetch_all_issues(domain, email, api_token, project_key, start_date=None, end_date=None):
    """
    Queries the Jira search/jql API, paginating with nextPageToken.
    Builds JQL dynamically incorporating date ranges if provided.
    """
    jql = f"project = {project_key}"
    if start_date:
        jql += f' AND created >= "{start_date} 00:00"'
    if end_date:
        jql += f' AND created <= "{end_date} 23:59"'
    jql += " ORDER BY created DESC"

    print(f"JQL Query: {jql}")

    all_issues = []
    next_page_token = None
    max_results = 100

    while True:
        params = {
            "jql": jql,
            "fields": "summary,status,issuetype,created,comment,assignee",
            "maxResults": max_results
        }
        if next_page_token:
            params["nextPageToken"] = next_page_token

        encoded_params = urllib.parse.urlencode(params)
        url = f"https://{domain}.atlassian.net/rest/api/3/search/jql?{encoded_params}"

        print("Fetching next page of issues from Jira...")
        data = make_jira_request(url, email, api_token)

        issues = data.get("issues", [])
        all_issues.extend(issues)
        print(f"  Fetched {len(issues)} issues (Total accumulated: {len(all_issues)})")

        next_page_token = data.get("nextPageToken")
        if not next_page_token:
            break

    return all_issues

def format_date(iso_date_str):
    """Converts a Jira ISO date string into DD/MM/YYYY format."""
    if not iso_date_str:
        return ""
    try:
        # Jira dates look like: 2026-08-24T04:45:45.703+0000
        # Parse timezone-naive part (first 19 characters)
        dt = datetime.datetime.strptime(iso_date_str[:19], "%Y-%m-%dT%H:%M:%S")
        return dt.strftime("%d/%m/%Y")
    except Exception:
        return iso_date_str

def main():
    parser = argparse.ArgumentParser(description="Sync Jira issues to an Excel spreadsheet.")
    parser.add_argument("--start-date", help="Sync tickets created on or after this date (YYYY-MM-DD)", default=None)
    parser.add_argument("--end-date", help="Sync tickets created on or before this date (YYYY-MM-DD)", default=None)
    args = parser.parse_args()

    start_date = args.start_date
    end_date = args.end_date

    properties = load_date_range_properties()
    engineer_name = properties.get("ENGINEER_NAME", "Vinoth")
    qa_name = properties.get("QA_NAME", "Vinoth Pandian S")

    # Fallback to config.properties if dates not provided via CLI
    if not start_date or not end_date:
        if not start_date:
            start_date = properties.get("START_DATE")
        if not end_date:
            end_date = properties.get("END_DATE")

    # Validate date formats if provided
    if start_date and not validate_date(start_date):
        print(f"Error: Invalid start date format '{start_date}'. Must be YYYY-MM-DD.")
        sys.exit(1)
    if end_date and not validate_date(end_date):
        print(f"Error: Invalid end date format '{end_date}'. Must be YYYY-MM-DD.")
        sys.exit(1)

    config = load_config()
    
    # Verify Jira credentials before querying
    if not verify_jira_auth(config["JIRA_DOMAIN"], config["JIRA_EMAIL"], config["JIRA_API_TOKEN"]):
        sys.exit(1)
    
    # Print execution window info
    if start_date or end_date:
        window_str = "Sync Window: "
        if start_date:
            window_str += f"from {start_date} "
        if end_date:
            window_str += f"to {end_date}"
        print(window_str)
    else:
        print("Sync Window: All tickets")

    # 1. Fetch tickets from Jira API
    try:
        issues = fetch_all_issues(
            domain=config["JIRA_DOMAIN"],
            email=config["JIRA_EMAIL"],
            api_token=config["JIRA_API_TOKEN"],
            project_key=config["JIRA_PROJECT_KEY"],
            start_date=start_date,
            end_date=end_date
        )
    except Exception as e:
        print(f"Error fetching issues from Jira: {e}")
        sys.exit(1)

    print(f"Successfully retrieved {len(issues)} matching issues from Jira.")

    # 2. Determine next versioned Excel filename
    base_file_path = config["EXCEL_FILE_PATH"]
    base_name, _ = os.path.splitext(base_file_path)
    base_name = re.sub(r'\s+V\d+$', '', base_name, flags=re.IGNORECASE)
    excel_path = get_next_excel_filename(base_name)
    sheet_name = config["EXCEL_SHEET_NAME"]

    print(f"Creating new versioned Excel file: {excel_path}...")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name

    # 3. Initialize Headers
    headers = [
        "Date", 
        "Issue Type", 
        "Ticket ID", 
        "Issue Case", 
        "Issue Sub Case", 
        "Summary", 
        "RC", 
        "Engineer Name",
        "QA Name", 
        "Status"
    ]

    # Write headers
    for col_idx, header in enumerate(headers, 1):
        ws.cell(row=1, column=col_idx, value=header)
        cell = ws.cell(row=1, column=col_idx)
        cell.font = openpyxl.styles.Font(bold=True)
        
    # Since this is a new workbook, there are no existing rows to map
    ticket_row_map = {}

    # 5. Populate/Sync tickets
    created_count = 0
    updated_count = 0
    unchanged_count = 0
    
    next_avail_row = ws.max_row + 1
    if ws.max_row == 1:
        next_avail_row = 2

    for index, issue in enumerate(issues, 1):
        key = issue["key"]
        fields = issue.get("fields", {})
        
        # Extract fields
        creation_date = format_date(fields.get("created"))
        # Map Issue Type based on bug vs other types
        raw_issuetype = fields.get("issuetype", {}).get("name", "")
        if "bug" in raw_issuetype.lower():
            issuetype = "Bug"
        else:
            issuetype = "Internal Support"
        summary = fields.get("summary", "")
        status = fields.get("status", {}).get("name", "")
        
        # QA Name is loaded from properties, no longer pulled from assignee node
        pass

        # Fetch comments to extract first and last comments
        comment_block = fields.get("comment", {})
        total_comments = comment_block.get("total", 0)
        comments_list = comment_block.get("comments", [])
        
        first_comment_text = ""
        last_comment_text = ""
        
        if total_comments > 0:
            # 1. First comment retrieval (for issue classification)
            if len(comments_list) >= 1:
                first_comment_text = extract_text_from_adf(comments_list[0].get("body")).strip()
            else:
                first_comment_text = fetch_first_comment(config["JIRA_DOMAIN"], config["JIRA_EMAIL"], config["JIRA_API_TOKEN"], key)
            
            # 2. Last comment retrieval for RC column
            # If the latest comment is an automated Freshdesk status change (e.g. 'Freshdesk ticket status changed to : Closed'),
            # ignore it and choose the comment before it.
            if total_comments <= len(comments_list):
                last_comment_text = select_rc_comment_from_list(comments_list)
            else:
                print(f"  [{index}/{len(issues)}] Fetching latest comment details for {key}...")
                last_comment_text = fetch_last_comment(config["JIRA_DOMAIN"], config["JIRA_EMAIL"], config["JIRA_API_TOKEN"], key)
                # Fallback if remote fetch failed but local comments list has items
                if not last_comment_text and comments_list:
                    last_comment_text = select_rc_comment_from_list(comments_list)
            
            # Defensive fallback if last_comment_text could not be retrieved
            if not last_comment_text and first_comment_text:
                last_comment_text = first_comment_text
        
        # Classify the issue based on the first comment content
        issue_case, issue_sub_case = classify_comment(first_comment_text, config.get("GEMINI_API_KEY"))

        # Structure the new ticket data:
        # Date, Issue Type, Ticket ID, Issue Case, Issue Sub Case, Summary, RC, Engineer Name, QA Name, Status
        new_row_data = [
            creation_date,      # Column A
            issuetype,          # Column B
            key,                # Column C (Primary Key)
            issue_case,         # Column D
            issue_sub_case,     # Column E
            summary,            # Column F
            last_comment_text,  # Column G (RC)
            engineer_name,      # Column H (Engineer Name)
            qa_name,            # Column I
            status              # Column J
        ]

        # Determine if we update or insert
        if key in ticket_row_map:
            target_row = ticket_row_map[key]
            
            # Read current values in sheet to check for changes
            current_row_data = [ws.cell(row=target_row, column=c).value for c in range(1, 11)]
            
            # Compare (handling None conversions)
            changed = False
            for col_idx in range(10):
                curr = current_row_data[col_idx]
                new_val = new_row_data[col_idx]
                if curr is None:
                    curr = ""
                if str(curr).strip() != str(new_val).strip():
                    changed = True
                    break
            
            if changed:
                for col_idx, value in enumerate(new_row_data, 1):
                    ws.cell(row=target_row, column=col_idx, value=value)
                updated_count += 1
            else:
                unchanged_count += 1
        else:
            # Insert new row
            for col_idx, value in enumerate(new_row_data, 1):
                ws.cell(row=next_avail_row, column=col_idx, value=value)
            # Add to map to avoid duplicates during runtime loop
            ticket_row_map[key] = next_avail_row
            next_avail_row += 1
            created_count += 1

    # 6. Save Excel workbook
    try:
        wb.save(excel_path)
        print("\nSync completed successfully!")
        print(f"  Excel File: {excel_path}")
        print(f"  Added:     {created_count} tickets")
        print(f"  Updated:   {updated_count} tickets")
        print(f"  Unchanged: {unchanged_count} tickets")
    except PermissionError:
        print(f"\nError: Permission denied saving '{excel_path}'. Please verify that the file is closed and try again.")
        sys.exit(1)
    except Exception as e:
        print(f"\nError saving Excel file: {e}")
        sys.exit(1)

if __name__ == "__main__":
    main()
