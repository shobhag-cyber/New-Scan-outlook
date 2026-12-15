import argparse
import os
import re
import json
import time
from datetime import datetime, timedelta, timezone

import win32com.client

# Folder where this script lives. config.json and output/ are found here,
# no matter which folder the terminal is opened in.
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

IST = timezone(timedelta(hours=5, minutes=30))
SCHEDULED_TIMES_DEFAULT = ["09:00", "18:00"]


def fmt_ist(dt):
    """Format datetime for display"""
    if dt is None:
        return "N/A"
    return dt.strftime("%d-%b-%Y %H:%M")


def get_ist_now():
    return datetime.now(timezone.utc).astimezone(IST)


def parse_hhmm(value):
    if not value or not isinstance(value, str):
        raise ValueError("Invalid HH:MM time string")
    parts = value.split(":")
    if len(parts) != 2:
        raise ValueError("Invalid HH:MM time string")
    hour, minute = map(int, parts)
    return hour, minute


def get_next_scheduled_run_utc(now_utc, scheduled_times):
    now_ist = now_utc.astimezone(IST)
    candidates = []
    for t in sorted(scheduled_times):
        hour, minute = parse_hhmm(t)
        target_ist = datetime(
            now_ist.year,
            now_ist.month,
            now_ist.day,
            hour,
            minute,
            tzinfo=IST,
        )
        if target_ist >= now_ist:
            candidates.append(target_ist)
    if not candidates:
        next_day = now_ist.date() + timedelta(days=1)
        hour, minute = parse_hhmm(sorted(scheduled_times)[0])
        next_target = datetime(
            next_day.year,
            next_day.month,
            next_day.day,
            hour,
            minute,
            tzinfo=IST,
        )
        return next_target.astimezone(timezone.utc), next_target
    target = candidates[0]
    return target.astimezone(timezone.utc), target


def get_schedule_window(target_ist):
    """Scan window for a scheduled run: midnight IST up to the run time.

    Outlook (pywin32) hands back each mail's ReceivedTime as the mailbox's
    local clock time (IST here) with a "UTC" label stuck on it. The window
    must therefore use the SAME clock-time convention, otherwise it is shifted
    by 5h30 and mails received in the last 5.5 hours before the run are missed.
    """
    start = target_ist.replace(hour=0, minute=0, second=0, microsecond=0, tzinfo=timezone.utc)
    end = target_ist.replace(tzinfo=timezone.utc)
    return start, end


def format_schedule_label(target_ist):
    return target_ist.strftime("%H%M")


CORE_SERVICES = {"ADMINSRVR", "DISTSRVR", "PMSRVR", "RECVSRVR", "MANAGER"}
BAD_STATES = {"STOPPED", "ABENDED", "FAILED", "KILLED"}
GG_STATUS_KEYWORDS = ["gg on ", "cdbprd", "ip-10-", "hfa", "hub"]


def load_config():
    config_path = os.path.join(BASE_DIR, "config.json")
    with open(config_path, "r", encoding="utf-8") as f:
        return json.load(f)


def get_outlook():
    outlook = win32com.client.Dispatch("Outlook.Application")
    namespace = outlook.GetNamespace("MAPI")
    return outlook, namespace


def get_folder(namespace, mailbox_name="", folder_name="Inbox"):
    if mailbox_name:
        mailbox = None
        for store in namespace.Folders:
            if str(store.Name).strip().lower() == mailbox_name.strip().lower():
                mailbox = store
                break
        if mailbox is None:
            raise ValueError(f"Mailbox not found: {mailbox_name}")

        for folder in mailbox.Folders:
            if str(folder.Name).strip().lower() == folder_name.strip().lower():
                return folder

        inbox = None
        for folder in mailbox.Folders:
            if str(folder.Name).strip().lower() == "inbox":
                inbox = folder
                break

        if inbox:
            for subfolder in inbox.Folders:
                if str(subfolder.Name).strip().lower() == folder_name.strip().lower():
                    return subfolder

        raise ValueError(f"Folder not found: {folder_name}")

    inbox = namespace.GetDefaultFolder(6)
    if folder_name.strip().lower() == "inbox":
        return inbox

    for subfolder in inbox.Folders:
        if str(subfolder.Name).strip().lower() == folder_name.strip().lower():
            return subfolder

    raise ValueError(f"Folder not found: {folder_name}")


def get_folders(namespace, mailbox_name="", folder_names=None):
    """Get multiple folders by name list. Returns dict of {folder_name: folder}."""
    if folder_names is None:
        folder_names = []
    found = {}
    for name in folder_names:
        try:
            folder = get_folder(namespace, mailbox_name=mailbox_name, folder_name=name)
            found[name] = folder
            print(f"  ✅ Folder found: {name}")
        except ValueError:
            print(f"  ⚠️  Folder not found: {name} — skipping")
    return found


def parse_received_time(item):
    try:
        return datetime.fromtimestamp(item.ReceivedTime.timestamp(), tz=timezone.utc)
    except Exception:
        return datetime.now(tz=timezone.utc)


def normalize_spaces(text):
    return re.sub(r"[ \t]+", " ", (text or "").strip())


def detect_env_db(subject):
    s = (subject or "").upper()
    env = "UNKNOWN"
    db = "UNKNOWN"

    if "PRD" in s:
        env = "PRD"
    elif "TST" in s:
        env = "TST"

    if "ORA" in s:
        db = "ORA"
    elif "PG" in s:
        db = "PG"

    return env, db


def detect_server(subject):
    """Detect server name from GG_Status email subject like 'GG on CDBPRD- running-'"""
    import re as _re
    m = _re.search(r'GG on ([A-Za-z0-9._-]+)', subject or "", _re.IGNORECASE)
    if m:
        return m.group(1).strip().rstrip("-")
    return "UNKNOWN"


def is_gg_status_email(subject):
    """Check if email is from GG_Status folder based on subject pattern."""
    s = (subject or "").lower()
    return "gg on " in s


def get_scan_parameters():
    """Interactive terminal prompt to get scan date/time range from user."""
    today = datetime.now(tz=timezone.utc).strftime("%d-%m-%Y")
    now_time = datetime.now(tz=timezone.utc).strftime("%H:%M")

    print("")
    print("=" * 62)
    print("  🤖 GG Outlook Agent  –  Enter Scan Parameters")
    print("=" * 62)

    # Start Date
    while True:
        val = input(f"  📅 Start Date  (DD-MM-YYYY)  [default: {today}] : ").strip()
        if not val:
            val = today
        try:
            start_date = datetime.strptime(val, "%d-%m-%Y").replace(tzinfo=timezone.utc)
            break
        except ValueError:
            print("     ⚠️  Invalid date format. Please use DD-MM-YYYY.")

    # End Date
    while True:
        val = input(f"  📅 End Date    (DD-MM-YYYY)  [default: {today}] : ").strip()
        if not val:
            val = today
        try:
            end_date = datetime.strptime(val, "%d-%m-%Y").replace(tzinfo=timezone.utc)
            if end_date < start_date:
                print("     ⚠️  End date cannot be before start date.")
                continue
            break
        except ValueError:
            print("     ⚠️  Invalid date format. Please use DD-MM-YYYY.")

    # Start Time
    while True:
        val = input(f"  🕐 Start Time  (HH:MM)       [default: 00:00]      : ").strip()
        if not val:
            val = "00:00"
        try:
            st = datetime.strptime(val, "%H:%M")
            start_dt = start_date.replace(hour=st.hour, minute=st.minute, second=0, tzinfo=timezone.utc)
            break
        except ValueError:
            print("     ⚠️  Invalid time format. Please use HH:MM.")

    # End Time
    while True:
        val = input(f"  🕐 End Time    (HH:MM)       [default: 23:59]      : ").strip()
        if not val:
            val = "23:59"
        try:
            et = datetime.strptime(val, "%H:%M")
            end_dt = end_date.replace(hour=et.hour, minute=et.minute, second=59, tzinfo=timezone.utc)
            break
        except ValueError:
            print("     ⚠️  Invalid time format. Please use HH:MM.")

    # Max Emails
    val = input(f"  🔢 Max Emails  (number)      [default: 200]        : ").strip()
    try:
        max_emails = int(val) if val else 200
    except ValueError:
        max_emails = 200

    # CC
    cc = input(f"  📧 CC          (email)       [Enter to skip]       : ").strip()

    print("=" * 62)
    print("")

    return start_dt, end_dt, max_emails, cc


def fetch_matching_emails_by_range(folder, subject_keywords, start_dt, end_dt, max_emails=None):
    """Fetch all matching emails within the selected date/time range, regardless of the user-entered cap."""
    items = folder.Items
    if hasattr(items, "Sort"):
        items.Sort("[ReceivedTime]", True)
    else:
        items = sorted(items, key=lambda item: parse_received_time(item), reverse=True)

    results = []

    for item in items:
        try:
            subject  = str(getattr(item, "Subject",    "") or "")
            body     = str(getattr(item, "Body",        "") or "")
            sender   = str(getattr(item, "SenderName",  "") or "")
            received = parse_received_time(item)

            # Stop if older than start date
            if received < start_dt:
                break

            # Skip if newer than end date
            if received > end_dt:
                continue

            if not is_relevant_email(subject, body, subject_keywords):
                continue

            results.append({
                "subject":  subject,
                "body":     body,
                "sender":   sender,
                "received": received
            })
        except Exception:
            continue

    return results


def collect_matching_emails_from_folders(folders, subject_keywords, start_dt, end_dt, max_emails=None):
    """Collect matching emails across folders so Inbox and OGG_ORA_PG_Mails messages are not skipped."""
    all_emails = []
    for folder_name, folder in folders.items():
        emails = fetch_matching_emails_by_range(
            folder=folder,
            subject_keywords=subject_keywords,
            start_dt=start_dt,
            end_dt=end_dt,
            max_emails=max_emails,
        )
        print(f"  📧 [{folder_name}] Found {len(emails)} matching email(s).")
        all_emails.extend(emails)

    seen = set()
    emails = []
    for e in all_emails:
        key = (e["subject"], str(e["received"]))
        if key not in seen:
            seen.add(key)
            emails.append(e)

    return emails


def parse_hhmmss(value):
    if not value or not re.match(r"^\d{2}:\d{2}:\d{2}$", value):
        return 0
    h, m, s = map(int, value.split(":"))
    return h * 3600 + m * 60 + s


def is_relevant_email(subject, body, subject_keywords):
    """Match OGG status mails and issue mails that were routed to Inbox due to ABENDED/FAILED/STOPPED processes."""
    if subject_keywords:
        lower_subject = (subject or "").lower()
        if any(keyword.lower() in lower_subject for keyword in subject_keywords):
            return True

    lower_body = (body or "").upper()
    if any(token in lower_body for token in ["ABENDED", "FAILED", "STOPPED", "KILLED"]):
        if any(token in lower_body for token in ["EXTRACT", "REPLICAT", "ADMINSRVR", "DISTSRVR", "PMSRVR", "RECVSRVR", "MANAGER"]):
            return True

    return False


def parse_process_rows(body):
    rows = []

    for raw_line in (body or "").splitlines():
        line = normalize_spaces(raw_line)
        if not line:
            continue

        tokens = line.split()
        if len(tokens) < 2:
            continue

        program = tokens[0].upper()
        status  = tokens[1].upper()

        if program not in {"ADMINSRVR", "DISTSRVR", "PMSRVR", "RECVSRVR", "EXTRACT", "REPLICAT", "MANAGER"}:
            continue
        if status not in {"RUNNING", "STOPPED", "ABENDED", "FAILED", "KILLED", "STARTING", "STOPPING"}:
            continue

        group = ""
        type_ = ""
        lag   = ""
        chkpt = ""

        if program in {"ADMINSRVR", "DISTSRVR", "PMSRVR", "RECVSRVR"}:
            pass
        elif len(tokens) >= 3:
            group   = tokens[2].upper()
            lag_idx = None
            for i in range(3, len(tokens)):
                if re.match(r"^\d{2}:\d{2}:\d{2}$", tokens[i]):
                    lag_idx = i
                    break
            if lag_idx is not None:
                if lag_idx > 3:
                    type_ = " ".join(tokens[3:lag_idx]).upper()
                if lag_idx < len(tokens):
                    lag = tokens[lag_idx]
                if lag_idx + 1 < len(tokens):
                    chkpt = tokens[lag_idx + 1]

        rows.append({
            "program": program,
            "status":  status,
            "group":   group,
            "type":    type_,
            "lag":     lag,
            "chkpt":   chkpt
        })

    return rows


def analyze_email(email, lag_threshold_seconds):
    subject = email["subject"]
    rows    = parse_process_rows(email["body"])

    # Detect if this is a GG_Status email (server-based) or OGG_ORA_PG email
    if is_gg_status_email(subject):
        email_type = "GG_STATUS"
        env        = detect_server(subject)
        db         = "GG_STATUS"
    else:
        email_type = "OGG_ORA_PG"
        env, db    = detect_env_db(subject)

    managers  = [r for r in rows if r["program"] == "MANAGER"]
    services  = [r for r in rows if r["program"] in CORE_SERVICES]
    extracts  = [r for r in rows if r["program"] == "EXTRACT"]
    replicats = [r for r in rows if r["program"] == "REPLICAT"]

    issues      = [r for r in rows if r["status"] in BAD_STATES]
    lagging     = []
    timing_rows = [r for r in extracts + replicats if r["lag"] or r["chkpt"]]

    for row in extracts + replicats:
        if parse_hhmmss(row["lag"]) >= lag_threshold_seconds:
            lagging.append(row)

    # High lag = time since chkpt > 1 hour for GG_Status
    high_lag = []
    for row in extracts + replicats:
        if parse_hhmmss(row["chkpt"]) >= 3600:  # 1 hour+
            high_lag.append(row)

    manager_running   = all(r["status"] == "RUNNING" for r in managers)  if managers  else True
    services_running  = all(r["status"] == "RUNNING" for r in services)  if services  else False
    extracts_running  = all(r["status"] == "RUNNING" for r in extracts)  if extracts  else True
    replicats_running = all(r["status"] == "RUNNING" for r in replicats) if replicats else True

    stopped_count = len([r for r in extracts + replicats if r["status"] == "STOPPED"])
    running_count = len([r for r in extracts + replicats if r["status"] == "RUNNING"])

    healthy = not issues and manager_running and services_running and extracts_running and replicats_running

    return {
        "subject":          subject,
        "received":         email["received"],
        "env":              env,
        "db":               db,
        "email_type":       email_type,
        "rows":             rows,
        "managers":         managers,
        "services":         services,
        "extracts":         extracts,
        "replicats":        replicats,
        "issues":           issues,
        "lagging":          lagging,
        "high_lag":         high_lag,
        "timing_rows":      timing_rows,
        "healthy":          healthy,
        "stopped_count":    stopped_count,
        "running_count":    running_count,
        "manager_running":  manager_running,
    }


def latest_by_env_db(analyses):
    latest = {}
    for item in analyses:
        key = (item["env"], item["db"])
        if key not in latest or item["received"] > latest[key]["received"]:
            latest[key] = item
    return latest


# ─────────────────────────────────────────────
#  PLAIN TEXT REPORT SECTIONS
# ─────────────────────────────────────────────

def latest_status_section(latest, start_dt, end_dt):
    order = [("PRD", "ORA"), ("PRD", "PG"), ("TST", "ORA"), ("TST", "PG")]
    period = f"{start_dt.strftime('%d %b %Y %H:%M')} to {end_dt.strftime('%d %b %Y %H:%M')}"
    lines = [
        "✅ OGG_ORA_PG_Mails – Summary",
        f"📅 Period: {period}"
    ]
    for env, db in order:
        if (env, db) in latest:
            item     = latest[(env, db)]
            received = fmt_ist(item["received"]) if item["received"] else ""
            lines.append(f"• [{received}]  {item['subject']}")
    lines.append("")
    return lines


def key_observations_section(latest):
    items = list(latest.values())
    services_items  = [i for i in items if i["services"]]
    extracts_items  = [i for i in items if i["extracts"]]
    replicats_items = [i for i in items if i["replicats"]]

    all_services_ok  = bool(services_items)  and all(all(r["status"] == "RUNNING" for r in i["services"])  for i in services_items)
    all_extracts_ok  = bool(extracts_items)  and all(all(r["status"] == "RUNNING" for r in i["extracts"])  for i in extracts_items)
    all_replicats_ok = bool(replicats_items) and all(all(r["status"] == "RUNNING" for r in i["replicats"]) for i in replicats_items)
    any_issue = any(i["issues"] for i in items)

    lines = ["🔍 Key Observations"]
    if services_items:
        lines.append("• ✅ All GoldenGate core services are RUNNING" if all_services_ok else "• ⚠️ Some GoldenGate core services need attention")
        if all_services_ok:
            lines.append("  o ADMINSRVR, DISTSRVR, PMSRVR, RECVSRVR → ✅ Healthy")
    else:
        lines.append("• ⚠️ No GoldenGate core service details found in scanned emails")

    lines.append("• ✅ All EXTRACT processes are RUNNING"  if all_extracts_ok  else "• ⚠️ Some EXTRACT processes are not RUNNING")
    lines.append("• ✅ All REPLICAT processes are RUNNING" if all_replicats_ok else "• ⚠️ Some REPLICAT processes are not RUNNING")

    if not any_issue:
        lines.append("")
        lines.append("👉 No STOPPED / ABENDED processes observed.")
    lines.append("")
    return lines


def environment_health_section(latest):
    lines = ["🧩 Environment-wise Health", ""]
    for env in ["PRD", "TST"]:
        lines.append(f"🟢 {env} ({'Production' if env == 'PRD' else 'Test'})")
        for db in ["ORA", "PG"]:
            item = latest.get((env, db))
            if not item:
                lines.append(f"• {db} → No latest mail found")
                continue
            if item["issues"]:
                lines.append(f"• {db} → Attention needed")
            elif item["healthy"]:
                lines.append(f"• {db} → Fully healthy")
            elif item["lagging"]:
                lines.append(f"• {db} → Running with minor lag")
            else:
                lines.append(f"• {db} → Running")
        lines.append("• Minor lag seen in few replicats (non-critical)" if env == "PRD" else "• Occasional lag only")
    lines.append("")
    return lines


def detailed_timing_section(latest):
    order = [("PRD", "ORA"), ("PRD", "PG"), ("TST", "ORA"), ("TST", "PG")]
    lines = ["📊 Detailed Extract & Replicat Status", ""]
    header = f"  {'#':<4} {'Program':<10} {'Status':<10} {'Group':<10} {'Type':<15} {'Lag at Chkpt':<14} {'Time Since Chkpt'}"
    divider = "  " + "-" * 80

    for env, db in order:
        if (env, db) not in latest:
            continue
        item = latest[(env, db)]
        received_str = fmt_ist(item["received"]) if item["received"] else ""
        lines.append(f"🟢 {env} {db}  —  {item['subject']}  [{received_str}]")
        lines.append("")

        all_procs = item["extracts"] + item["replicats"]
        if all_procs:
            lines.append(header)
            lines.append(divider)
            for n, row in enumerate(all_procs, 1):
                prog  = row["program"]
                stat  = row["status"]
                grp   = row["group"] or "—"
                typ   = row["type"]  or "INTEGRATED"
                lag   = row["lag"]   or "00:00:00"
                chkpt = row["chkpt"] or "00:00:00"
                flag = " ⚠️" if parse_hhmmss(chkpt) >= 3600 else ""
                lines.append(f"  {n:<4} {prog:<10} {stat:<10} {grp:<10} {typ:<20} {lag:<14} {chkpt}{flag}")
            lines.append("")

    return lines


def overall_assessment_section(latest):
    has_issues = any(i["issues"]  for i in latest.values())
    has_lag    = any(i["lagging"] for i in latest.values())
    lines = [
        "🚨 Overall Assessment",
        "Category\tStatus",
        f"Services\t{'⚠️ Attention' if has_issues else '✅ Stable'}",
        f"Extracts\t{'⚠️ Check required' if has_issues else '✅ Running'}",
        f"Replicats\t{'⚠️ Check required' if has_issues else '✅ Running'}",
        f"Sync Health\t{'⚠️ Review required' if has_issues else '✅ Healthy'}",
        f"Issues\t{'❌ Critical issue detected' if has_issues else ('⚠️ Minor lag only' if has_lag else '✅ None')}",
        ""
    ]
    return lines


def conclusion_section(latest):
    has_issues = any(i["issues"]  for i in latest.values())
    has_lag    = any(i["lagging"] for i in latest.values())

    overall_status  = "❌ ATTENTION NEEDED" if has_issues else "✅ STABLE"
    action_required = "✅ Yes (check stopped/abended processes immediately)" if has_issues else "❌ None (continue monitoring lag)"

    lines = [
        "✅ Conclusion (What you need for your daily report)",
        "GoldenGate OGG_ORA_PG Status Summary",
        "",
        "- All PRD and TST environments are RUNNING" if not has_issues else "- One or more environments need attention",
        "- No ABEND / FAILURE detected"              if not has_issues else "- ABEND / FAILURE detected in one or more processes",
        "- Extract & Replicat processes are healthy" if not has_issues else "- Some Extract / Replicat processes require validation",
        "- Minor lag observed in few replicats (non-critical)" if has_lag else "- No significant lag observed",
        "",
        f"Overall Status: {overall_status}",
        f"Action Required: {action_required}",
        ""
    ]
    return lines


def gg_status_section(analyses):
    """Build plain text section for GG_Status emails."""
    gg_items = [a for a in analyses if a.get("email_type") == "GG_STATUS"]
    if not gg_items:
        return []

    lines = ["", "=" * 60,
             "🖥️  GG_Status",
             "=" * 60, ""]

    for item in gg_items:
        received_str = fmt_ist(item["received"]) if item["received"] else ""
        lines.append(f"📧 {item['subject']}  [{received_str}]")

        mgr_status = "✅ RUNNING" if item["manager_running"] else "❌ NOT RUNNING"
        lines.append(f"   Manager   : {mgr_status}")
        lines.append(f"   Running   : {item['running_count']} process(es)")
        lines.append(f"   Stopped   : {item['stopped_count']} process(es)")

        if item["high_lag"]:
            lines.append(f"   ⚠️  High Lag: {len(item['high_lag'])} process(es) with 1hr+ checkpoint lag")

        if item["extracts"] + item["replicats"]:
            header = f"   {'#':<4} {'Program':<10} {'Status':<10} {'Group':<12} {'Lag at Chkpt':<14} {'Time Since Chkpt'}"
            divider = "   " + "-" * 70
            lines.append("")
            lines.append(header)
            lines.append(divider)
            for n, row in enumerate(item["extracts"] + item["replicats"] + item["managers"], 1):
                prog  = row["program"]
                stat  = row["status"]
                grp   = row["group"] or "—"
                lag   = row["lag"]   or "00:00:00"
                chkpt = row["chkpt"] or "00:00:00"
                flag  = " ⚠️" if parse_hhmmss(chkpt) >= 3600 else ""
                lines.append(f"   {n:<4} {prog:<10} {stat:<10} {grp:<12} {lag:<14} {chkpt}{flag}")

        # Conclusion
        if item["stopped_count"] > item["running_count"]:
            lines.append("")
            lines.append("   🔴 Status: CRITICAL — Majority of processes STOPPED")
            lines.append("   👉 Action: Immediate DBA intervention required")
        elif item["stopped_count"] > 0:
            lines.append("")
            lines.append("   🟡 Status: DEGRADED — Some processes STOPPED")
            lines.append("   👉 Action: Validate and restart stopped processes")
        else:
            lines.append("")
            lines.append("   🟢 Status: HEALTHY — All processes RUNNING")

        lines.append("")

    return lines


def issue_emails_section(analyses):
    issue_items = [a for a in analyses if a["issues"]]
    if not issue_items:
        return []

    lines = ["🚨 Recent ABENDED / STOPPED Alerts", ""]
    for item in sorted(issue_items, key=lambda x: x["received"], reverse=True):
        received = fmt_ist(item["received"])
        lines.append(f"• [{received}]  {item['subject']}")
        lines.append("")
    return lines


def build_report(analyses, start_dt, end_dt):
    if not analyses:
        return "No matching OGG emails found for the configured time range."

    latest = latest_by_env_db(analyses)
    lines  = []
    lines.extend(latest_status_section(latest, start_dt, end_dt))
    lines.extend(key_observations_section(latest))
    lines.extend(environment_health_section(latest))
    lines.extend(detailed_timing_section(latest))
    lines.extend(overall_assessment_section(latest))
    lines.extend(conclusion_section(latest))
    lines.extend(issue_emails_section(analyses))
    lines.extend(gg_status_section(analyses))
    return "\n".join(lines)


def save_report(text, output_dir, start_dt, suffix=None):
    if not os.path.isabs(output_dir):
        output_dir = os.path.join(BASE_DIR, output_dir)
    os.makedirs(output_dir, exist_ok=True)
    date_str = start_dt.strftime("%d-%m-%Y")
    if suffix:
        path = os.path.join(output_dir, f"GG_Daily_Summary_{date_str}_{suffix}.txt")
    else:
        path = os.path.join(output_dir, f"GG_Daily_Summary_{date_str}.txt")
    with open(path, "w", encoding="utf-8") as f:
        f.write(text)
    return path


# ─────────────────────────────────────────────
#  HTML REPORT
# ─────────────────────────────────────────────

def build_html(analyses, start_dt, end_dt):
    if not analyses:
        return None

    latest      = latest_by_env_db(analyses)
    now         = datetime.now().strftime("%d-%b-%Y %H:%M")
    date_str    = start_dt.strftime("%d-%m-%Y")
    period_from = start_dt.strftime("%d-%b-%Y")
    period_to   = end_dt.strftime("%d-%b-%Y")

    total = len(latest)  # count of unique env/db emails received

    lag_alerts = []
    for i in latest.values():
        for r in i["lagging"]:
            lag_alerts.append(f"{i['env']} {i['db']} \u2013 {r['group']} lag: {r['lag']}")

    issue_alerts = [
        f"{i['env']} {i['db']} \u2013 {i['subject']}"
        for i in latest.values() if i["issues"]
    ]

    total_alerts = len(lag_alerts) + len(issue_alerts)
    sync_count = max(0, total - total_alerts)

    # EMAIL RECEIVED TIME rows — split into OGG_ORA_PG and GG_Status
    order = [("PRD", "ORA"), ("PRD", "PG"), ("TST", "ORA"), ("TST", "PG")]

    # Group I — OGG_ORA_PG Mails
    ogg_rows = ""
    for n, (env, db) in enumerate(order):
        item = latest.get((env, db))
        if not item:
            continue
        received_str = item["received"].strftime("%d-%b-%Y %H:%M") if item["received"] else "N/A"
        badge_env = "prd" if env == "PRD" else "tst"
        badge_db  = "ora" if db  == "ORA" else "pg"
        ogg_rows += (
            f'<li>'
            f'<span class="num">{n+1}.</span>'
            f'<span class="badge-env badge-{badge_env}" style="font-size:10px">{env}</span>'
            f'<span class="badge-env badge-{badge_db}" style="font-size:10px">{db}</span>'
            f'<span class="good" style="flex:1">{item["subject"]}</span>'
            f'<span class="recv-time">&#128337; {received_str}</span>'
            f'</li>'
        )

    # Group II — GG_Status Mails
    gg_email_rows = ""
    gg_items_list = [a for a in analyses if a.get("email_type") == "GG_STATUS"]
    for n, item in enumerate(gg_items_list):
        received_str = item["received"].strftime("%d-%b-%Y %H:%M") if item["received"] else "N/A"
        status_icon = "&#128308;" if item["stopped_count"] > 0 else "&#128994;"
        gg_email_rows += (
            f'<li>'
            f'<span class="num">{n+1}.</span>'
            f'<span style="flex:1;color:#1a3557;font-weight:500">{item["subject"]}</span>'
            f'<span style="margin-right:8px">{status_icon}</span>'
            f'<span class="recv-time">&#128337; {received_str}</span>'
            f'</li>'
        )

    # Group III — Other mails (counted in the totals, but not one of the 4 known streams)
    other_rows = ""
    other_items = [
        i for i in latest.values()
        if i.get("email_type") != "GG_STATUS" and (i["env"], i["db"]) not in order
    ]
    for n, item in enumerate(sorted(other_items, key=lambda x: x["received"], reverse=True)):
        received_str = item["received"].strftime("%d-%b-%Y %H:%M") if item["received"] else "N/A"
        other_rows += (
            f'<li>'
            f'<span class="num">{n+1}.</span>'
            f'<span style="flex:1;color:#1a3557;font-weight:500">{item["subject"]}</span>'
            f'<span class="recv-time">&#128337; {received_str}</span>'
            f'</li>'
        )

    email_rows = (
        (f'<li class="group-header">&#73;. OGG_ORA_PG Mails</li>' + ogg_rows if ogg_rows else "") +
        (f'<li class="group-header" style="margin-top:10px">&#73;&#73;. GG_Status Mails</li>' + gg_email_rows if gg_email_rows else "") +
        (f'<li class="group-header" style="margin-top:10px">&#73;&#73;&#73;. Other Mails (stream not recognised)</li>' + other_rows if other_rows else "")
    )

    # SYNC rows
    sync_items = []
    for env, db in order:
        item = latest.get((env, db))
        if not item:
            continue
        # Count only the processes whose status really is RUNNING (an ABENDED / STOPPED one is not counted)
        healthy_count  = sum(
            1 for r in item["extracts"] + item["replicats"]
            if r["status"] == "RUNNING"
        )
        if healthy_count:
            sync_items.append({
                "subject": item["subject"],
                "count":   healthy_count
            })

    sync_rows = "".join(
        f'<li>'
        f'<span class="num">{n+1}.</span>'
        f'<span class="good" style="flex:1">{si["subject"]}</span>'
        f'<span style="color:#1d9e75;font-weight:bold;font-size:12px;white-space:nowrap;">'
        f'&#10003; {si["count"]} processes RUNNING</span>'
        f'</li>'
        for n, si in enumerate(sync_items)
    ) if sync_items else (
        '<li><span class="bad">No stream is fully running &mdash; see the alerts above</span></li>'
        if any(i["issues"] for i in latest.values())
        else '<li><span class="ok-msg">All streams healthy</span></li>'
    )

    # Environment cards
    env_cards = ""
    for env, db in order:
        item = latest.get((env, db))
        if not item:
            continue

        badge_env      = "prd" if env == "PRD" else "tst"
        badge_db       = "ora" if db  == "ORA" else "pg"
        lagging_groups = {r["group"] for r in item["lagging"]}

        received_str = fmt_ist(item["received"]) if item["received"] else ""

        # Build core services rows
        svc_rows = ""
        for n, r in enumerate(item["services"], 1):
            stat    = r["status"]
            prog    = r["program"]
            stat_bg = "background:#eaf3de;color:#3b6d11;" if stat=="RUNNING" else "background:#fcebeb;color:#a32d2d;"
            svc_rows += f"""<tr>
              <td class="td-num">{n}</td>
              <td><span class="proc-type s" style="width:auto;padding:1px 7px;">{prog}</span></td>
              <td class="td-bold">—</td>
              <td><span style="padding:1px 7px;border-radius:8px;font-size:10px;font-weight:bold;{stat_bg}">{stat}</span></td>
              <td class="td-type">—</td>
              <td class="td-lag">—</td>
              <td class="td-chkpt">—</td>
            </tr>"""

        # Build extract rows
        ext_rows = ""
        for n, r in enumerate(item["extracts"], 1):
            lag_class = " warn" if r["group"] in lagging_groups else ""
            grp   = r["group"] or "—"
            typ   = r["type"]  or "—"
            lag   = r["lag"]   or "00:00:00"
            chkpt = r["chkpt"] or "00:00:00"
            stat  = r["status"]
            stat_bg = "background:#eaf3de;color:#3b6d11;" if stat=="RUNNING" else "background:#fcebeb;color:#a32d2d;"
            ext_rows += f"""<tr>
              <td class="td-num">{n}</td>
              <td><span class="proc-type e" style="width:auto;padding:1px 7px;">EXTRACT</span></td>
              <td class="td-bold">{grp}</td>
              <td><span style="padding:1px 7px;border-radius:8px;font-size:10px;font-weight:bold;{stat_bg}">{stat}</span></td>
              <td class="td-type">{typ}</td>
              <td class="td-lag{lag_class}">{lag}</td>
              <td class="td-chkpt">{chkpt}</td>
            </tr>"""

        # Build replicat rows
        rep_rows = ""
        for n, r in enumerate(item["replicats"], 1):
            lag_class = " warn" if r["group"] in lagging_groups else ""
            grp   = r["group"] or "—"
            typ   = r["type"]  or "—"
            lag   = r["lag"]   or "00:00:00"
            chkpt = r["chkpt"] or "00:00:00"
            stat  = r["status"]
            stat_bg = "background:#eaf3de;color:#3b6d11;" if stat=="RUNNING" else "background:#fcebeb;color:#a32d2d;"
            rep_rows += f"""<tr>
              <td class="td-num">{n}</td>
              <td><span class="proc-type r" style="width:auto;padding:1px 7px;">REPLICAT</span></td>
              <td class="td-bold">{grp}</td>
              <td><span style="padding:1px 7px;border-radius:8px;font-size:10px;font-weight:bold;{stat_bg}">{stat}</span></td>
              <td class="td-type">{typ}</td>
              <td class="td-lag{lag_class}">{lag}</td>
              <td class="td-chkpt">{chkpt}</td>
            </tr>"""

        table_header = """<tr class="th-row">
              <th>#</th><th>Program</th><th>Group</th><th>Status</th>
              <th>Replication Type</th><th>Lag at Chkpt</th><th>Time Since Chkpt</th>
            </tr>"""

        env_cards += f"""
        <div class="env-card">
          <h3 style="flex-wrap:wrap;gap:6px;align-items:center;">
            <span style="color:#1a3557;font-size:13px;font-weight:bold;">{item['subject']}</span>
            <span style="font-size:11px;color:#888;margin-left:auto;">&#128337; {received_str}</span>
          </h3>
          {"<p class='section-label'>Core Services</p><table class='proc-table'>" + table_header + svc_rows + "</table>" if svc_rows else ""}
          {"<p class='section-label' style='margin-top:8px'>EXTRACT Processes</p><table class='proc-table'>" + table_header + ext_rows + "</table>" if ext_rows else ""}
          {"<p class='section-label' style='margin-top:10px'>REPLICAT Processes</p><table class='proc-table'>" + table_header + rep_rows + "</table>" if rep_rows else ""}
        </div>"""

    has_issues = any(i["issues"]  for i in latest.values())
    has_lag    = any(i["lagging"] for i in latest.values())
    if has_issues:
        action_val, action_cls = "&#10007; Action required", "red"
    elif has_lag:
        action_val, action_cls = "&#9888; Monitor lag", "amber"
    else:
        action_val, action_cls = "&#10003; None required", "green"

    def _all_running(key):
        return all(r["status"] == "RUNNING" for i in latest.values() for r in i[key])

    services_txt,  services_cls  = ("&#10003; Stable", "green")  if _all_running("services")  else ("&#10007; Attention", "red")
    extracts_txt,  extracts_cls  = ("&#10003; Running", "green") if _all_running("extracts")  else ("&#10007; Not all running", "red")
    replicats_txt, replicats_cls = ("&#10003; Running", "green") if _all_running("replicats") else ("&#10007; Not all running", "red")

    # ── GG_Status HTML section ──
    gg_items = [a for a in analyses if a.get("email_type") == "GG_STATUS"]
    issue_items = [a for a in analyses if a["issues"]]
    issue_html = ""
    if issue_items:
        issue_rows = []
        for n, item in enumerate(sorted(issue_items, key=lambda x: x["received"], reverse=True)):
            received_str = fmt_ist(item["received"]) if item["received"] else ""
            problem_text = ", ".join(
                f'{r["group"] or r["program"]} ({r["program"]}) {r["status"]}'
                + (f' &ndash; {r["chkpt"]} since checkpoint' if r["chkpt"] else "")
                for r in item["issues"]
            )
            issue_rows.append(
                f'<li><span class="num">{n+1}.</span> <span class="bad">{received_str} {item["subject"]}'
                f'<br><b>{problem_text}</b></span></li>'
            )
        issue_html = f"""
<div class="section warn">
  <h2 class="red">&#9888; Recent ABENDED / STOPPED Alerts</h2>
  <ul class="stream-list">{''.join(issue_rows)}</ul>
</div>"""

    gg_status_html = ""
    if gg_items:
        gg_cards = ""
        for item in gg_items:
            received_str = fmt_ist(item["received"]) if item["received"] else ""
            mgr_icon  = "&#10003;" if item["manager_running"] else "&#10007;"
            mgr_cls   = "green" if item["manager_running"] else "red"

            if item["stopped_count"] > item["running_count"]:
                health_badge = '<span style="background:#ffe0e0;color:#a32d2d;padding:2px 10px;border-radius:8px;font-weight:bold;font-size:12px;">&#128308; CRITICAL</span>'
                card_border  = "border-left:5px solid #e24b4a;"
            elif item["stopped_count"] > 0:
                health_badge = '<span style="background:#fff8e0;color:#7a5c00;padding:2px 10px;border-radius:8px;font-weight:bold;font-size:12px;">&#128993; DEGRADED</span>'
                card_border  = "border-left:5px solid #f0a500;"
            else:
                health_badge = '<span style="background:#eaf3de;color:#3b6d11;padding:2px 10px;border-radius:8px;font-weight:bold;font-size:12px;">&#128994; HEALTHY</span>'
                card_border  = "border-left:5px solid #1d9e75;"

            # Process rows — split into Manager / Extract / Replicat tables
            def build_proc_table(proc_list, type_cls, type_label):
                rows_html = ""
                for n, r in enumerate(proc_list, 1):
                    stat      = r["status"]
                    grp       = r["group"] or "—"
                    lag       = r["lag"]   or "—"
                    chkpt     = r["chkpt"] or "—"
                    is_stop   = stat == "STOPPED"
                    is_high   = parse_hhmmss(chkpt) >= 3600
                    row_cls   = ' style="background:#fff8f8;"' if is_stop else ""
                    stat_cls  = "background:#fcebeb;color:#a32d2d;" if is_stop else "background:#eaf3de;color:#3b6d11;"
                    chkpt_cls = "color:#a32d2d;font-weight:bold;" if is_high else "color:#aaa;"
                    rows_html += f"""<tr{row_cls}>
                      <td class="td-num">{n}</td>
                      <td><span class="proc-type {type_cls}" style="display:block;width:auto;padding:4px 10px;text-align:center;">{type_label}</span></td>
                      <td class="td-bold">{grp}</td>
                      <td><span style="padding:1px 7px;border-radius:8px;font-size:10px;font-weight:bold;{stat_cls}">{stat}</span></td>
                      <td style="color:#888;font-size:11px;">{lag}</td>
                      <td style="{chkpt_cls}font-size:11px;">{chkpt}{"&nbsp;&#9888;" if is_high else ""}</td>
                    </tr>"""
                return rows_html

            mgr_table_rows = build_proc_table(item["managers"],   "m", "MANAGER")
            ext_table_rows = build_proc_table(item["extracts"],   "e", "EXTRACT")
            rep_table_rows = build_proc_table(item["replicats"],  "r", "REPLICAT")

            gg_table_header = """<tr class="th-row">
                  <th>#</th><th>Program</th><th>Group</th><th>Status</th><th>Lag at Chkpt</th><th>Time Since Chkpt</th>
                </tr>"""

            gg_cards += f"""
            <div style="background:#fff;border:1px solid #ddd;border-radius:10px;padding:16px 18px;margin-bottom:12px;{card_border}">
              <div style="display:flex;align-items:center;gap:10px;margin-bottom:12px;flex-wrap:wrap;">
                <span style="font-size:14px;font-weight:bold;color:#1a3557;">{item["subject"]}</span>
                {health_badge}
                <span style="font-size:11px;color:#888;margin-left:auto;">&#128337; {received_str}</span>
              </div>
              <div style="display:flex;gap:16px;margin-bottom:10px;font-size:12px;">
                <span>Manager: <b style="color:{'#1d9e75' if item['manager_running'] else '#e24b4a'};">{mgr_icon} {'RUNNING' if item['manager_running'] else 'STOPPED'}</b></span>
                <span>&#10003; Running: <b style="color:#1d9e75;">{item["running_count"]}</b></span>
                <span>&#10007; Stopped: <b style="color:#e24b4a;">{item["stopped_count"]}</b></span>
                {"<span style='color:#a32d2d;font-weight:bold;'>&#9888; " + str(len(item['high_lag'])) + " process(es) with 1hr+ lag</span>" if item["high_lag"] else ""}
              </div>
              {"<p class='section-label'>MANAGER</p><table class='proc-table'>" + gg_table_header + mgr_table_rows + "</table>" if mgr_table_rows else ""}
              {"<p class='section-label' style='margin-top:10px'>EXTRACT Processes</p><table class='proc-table'>" + gg_table_header + ext_table_rows + "</table>" if ext_table_rows else ""}
              {"<p class='section-label' style='margin-top:10px'>REPLICAT Processes</p><table class='proc-table'>" + gg_table_header + rep_table_rows + "</table>" if rep_table_rows else ""}
            </div>"""

        gg_status_html = f"""
<div class="section warn" style="margin-top:18px;border-left:5px solid #c0392b;">
  <h2 class="red">&#x1F5A5;&#xFE0F; GG_Status</h2>
  {gg_cards}
</div>"""

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>GoldenGate Status-Daily AI Summary</title>
<style>
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{ font-family: Arial, sans-serif; background: #f4f6f9; padding: 20px; color: #222; }}
  .header     {{ background: #1a3557; color: #fff; padding: 18px 24px; border-radius: 10px 10px 0 0; }}
  .header h1  {{ font-size: 20px; font-weight: bold; margin-bottom: 2px; }}
  .header-bar {{ background: #16304e; padding: 8px 24px; border-radius: 0 0 10px 10px; margin-bottom: 18px; }}
  .header-bar p {{ font-size: 12px; color: #aac4e0; }}
  .kpi-grid {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 14px; margin-bottom: 18px; }}
  .kpi {{ background: #fff; border-radius: 10px; padding: 20px; text-align: center; border: 1px solid #ddd; }}
  .kpi.sync    {{ border: 2px solid #1d9e75; }}
  .kpi.notsync {{ border: 2px solid #e24b4a; }}
  .kpi-num {{ font-size: 46px; font-weight: bold; margin-bottom: 6px; color: #1a3557; }}
  .kpi-num.green {{ color: #1d9e75; }}
  .kpi-num.red   {{ color: #e24b4a; }}
  .kpi-label {{ font-size: 12px; font-weight: bold; color: #666; letter-spacing: 0.07em; }}
  .section {{ border-radius: 0 10px 10px 0; padding: 16px 20px; margin-bottom: 14px; }}
  .section.warn {{ background: #fff5f5; border-left: 5px solid #e24b4a; }}
  .section.ok   {{ background: #f0faf5; border-left: 5px solid #1d9e75; }}
  .section h2 {{ font-size: 15px; font-weight: bold; margin-bottom: 12px; }}
  .section h2.red   {{ color: #a32d2d; }}
  .section h2.green {{ color: #0f6e56; }}
  ul.stream-list {{ margin: 0; padding: 0; list-style: none; }}
  ul.stream-list li {{ font-size: 13px; padding: 5px 0; display: flex; gap: 8px; align-items: baseline; border-bottom: 1px solid rgba(0,0,0,0.05); }}
  ul.stream-list li:last-child {{ border-bottom: none; }}
  .num  {{ font-weight: bold; min-width: 22px; color: #a32d2d; }}
  .bad  {{ color: #7a2020; }}
  .good {{ color: #0f6e56; }}
  .ok-msg {{ color: #0f6e56; font-weight: bold; }}
  .recv-time {{ font-size: 11px; color: #1a3557; font-weight: bold; white-space: nowrap; margin-left: 8px; }}
  li.group-header {{ font-size: 13px; font-weight: bold; color: #1a3557; padding: 6px 0 2px;
                     border-bottom: 2px solid #1a3557; margin-bottom: 4px; display: block !important; }}
  ul.stream-list li {{ font-size: 13px; padding: 6px 0; display: flex; gap: 8px; align-items: center; border-bottom: 1px solid rgba(0,0,0,0.05); flex-wrap: wrap; }}
  .env-grid {{ display: grid; grid-template-columns: 1fr; gap: 14px; }}
  .env-card {{ background: #fff; border: 1px solid #ddd; border-radius: 10px; padding: 14px 16px; }}
  .env-card h3 {{ font-size: 13px; font-weight: bold; margin-bottom: 10px; display: flex; align-items: center; gap: 6px; flex-wrap: wrap; }}
  .proc-row {{ display: grid; grid-template-columns: 20px 80px 1fr auto auto; align-items: center; gap: 6px; font-size: 11px; padding: 4px 0; border-bottom: 1px solid #f5f5f5; }}
  .proc-row:last-child {{ border-bottom: none; }}
  .proc-type   {{ font-size: 10px; font-weight: bold; width: 18px; height: 18px; border-radius: 3px; display: flex; align-items: center; justify-content: center; }}
  .proc-type.e {{ background: #e6f1fb; color: #0c447c; }}
  .proc-type.r {{ background: #eeedfe; color: #3c3489; }}
  .proc-type.m {{ background: #faeeda; color: #633806; }}
  .proc-type.s {{ background: #e8f4fd; color: #0c447c; }}
  .proc-name   {{ font-weight: bold; color: #222; }}
  .proc-status {{ background: #eaf3de; color: #3b6d11; padding: 1px 7px; border-radius: 8px; font-size: 10px; font-weight: bold; white-space: nowrap; }}
  .proc-lag    {{ color: #888; font-size: 11px; white-space: nowrap; }}
  .proc-lag.warn {{ color: #a32d2d; font-weight: bold; }}
  .proc-chkpt  {{ color: #aaa; font-size: 10px; white-space: nowrap; }}
  .proc-table  {{ width: 100%; border-collapse: collapse; font-size: 11px; margin-top: 4px; }}
  .proc-table td, .proc-table th {{ padding: 4px 8px; text-align: left; border-bottom: 1px solid #f0f0f0; }}
  .proc-table tr:last-child td {{ border-bottom: none; }}
  .th-row th   {{ background: #f4f6f9; color: #555; font-size: 10px; font-weight: bold; letter-spacing: 0.04em; }}
  .td-num      {{ color: #999; font-size: 10px; width: 22px; }}
  .td-bold     {{ font-weight: bold; color: #222; }}
  .td-type     {{ color: #555; }}
  .td-lag      {{ color: #888; }}
  .td-lag.warn {{ color: #a32d2d; font-weight: bold; }}
  .td-chkpt    {{ color: #aaa; }}
  .proc-status-td {{ background: #eaf3de; color: #3b6d11; padding: 1px 6px; border-radius: 8px; font-size: 10px; font-weight: bold; white-space: nowrap; }}
  .section-label {{ font-size: 11px; font-weight: bold; color: #1a3557; margin: 6px 0 2px; }}
  .env-card    {{ background: #fff; border: 1px solid #ddd; border-radius: 10px; padding: 14px 16px; }}
  .badge-env {{ font-size: 11px; padding: 2px 9px; border-radius: 10px; font-weight: bold; }}
  .badge-prd {{ background: #e6f1fb; color: #0c447c; }}
  .badge-tst {{ background: #faeeda; color: #633806; }}
  .badge-ora {{ background: #eeedfe; color: #3c3489; }}
  .badge-pg  {{ background: #fbeaf0; color: #72243e; }}
  .footer {{ background: #e8edf3; border-radius: 10px; padding: 14px 18px; margin-top: 14px;
             display: grid; grid-template-columns: repeat(4, 1fr); gap: 8px; text-align: center; }}
  .footer-label {{ font-size: 11px; color: #666; margin-bottom: 4px; }}
  .footer-val {{ font-size: 13px; font-weight: bold; }}
  .footer-val.green {{ color: #1d9e75; }}
  .footer-val.red   {{ color: #e24b4a; }}
  .footer-val.amber {{ color: #ba7517; }}
</style>
</head>
<body>

<div class="header">
  <h1>&#x1F4CA; GoldenGate Status-Daily AI Summary</h1>
</div>
<div class="header-bar">
  <p>Report Date: {date_str} &nbsp;|&nbsp; Generated: {now} &nbsp;|&nbsp; Period: {period_from} to {period_to}</p>
</div>

<div class="kpi-grid">
  <div class="kpi">
    <div class="kpi-num">{total}</div>
    <div class="kpi-label">TOTAL MAILS</div>
  </div>
  <div class="kpi sync">
    <div class="kpi-num green">{sync_count} &#10003;</div>
    <div class="kpi-label">ALL RUNNING &#10003;</div>
  </div>
  <div class="kpi notsync">
    <div class="kpi-num red">{total_alerts} &#9650;</div>
    <div class="kpi-label">ISSUE ALERT &#9650;</div>
  </div>
</div>

<div class="section ok">
  <h2 class="green">&#x1F4E8; Latest Emails Received</h2>
  <ul class="stream-list">{email_rows}</ul>
</div>

{issue_html}

<div class="section ok">
  <h2 class="green">&#x2705; ALL RUNNING &ndash; Healthy Replication</h2>
  <ul class="stream-list">{sync_rows}</ul>
</div>

<div class="section ok">
  <h2 class="green">&#x1F4CB; Detailed Process Status</h2>
  <div class="env-grid">{env_cards}</div>
</div>

<div class="footer">
  <div><div class="footer-label">Services</div><div class="footer-val {services_cls}">{services_txt}</div></div>
  <div><div class="footer-label">Extracts</div><div class="footer-val {extracts_cls}">{extracts_txt}</div></div>
  <div><div class="footer-label">Replicats</div><div class="footer-val {replicats_cls}">{replicats_txt}</div></div>
  <div><div class="footer-label">Action Needed</div><div class="footer-val {action_cls}">{action_val}</div></div>
</div>

{gg_status_html}

</body>
</html>"""
    return html


def save_html_report(html_content, output_dir, start_dt, suffix=None):
    if not os.path.isabs(output_dir):
        output_dir = os.path.join(BASE_DIR, output_dir)
    os.makedirs(output_dir, exist_ok=True)
    date_str = start_dt.strftime("%d-%m-%Y")
    if suffix:
        path = os.path.join(output_dir, f"GG_Daily_Summary_{date_str}_{suffix}.html")
    else:
        path = os.path.join(output_dir, f"GG_Daily_Summary_{date_str}.html")
    with open(path, "w", encoding="utf-8") as f:
        f.write(html_content)
    return path


def send_summary_email(outlook, to_addr, cc_addr, subject, html_body, txt_path, html_path):
    mail = outlook.CreateItem(0)
    mail.To = to_addr
    if cc_addr and cc_addr.strip():
        mail.CC = cc_addr
    mail.Subject = subject
    mail.HTMLBody = html_body

    if html_path and os.path.exists(html_path):
        mail.Attachments.Add(os.path.abspath(html_path))

    mail.Send()


def execute_scan(config, start_dt, end_dt, max_emails=None, cc_override=None, schedule_label=None):
    if max_emails is None:
        max_emails = config.get("max_emails", 200)

    print(f"  🔍 Scanning emails from {start_dt.strftime('%d-%m-%Y %H:%M')} to {end_dt.strftime('%d-%m-%Y %H:%M')} ...")
    print("")

    outlook, namespace = get_outlook()

    folder_names = config.get("folder_names", [config.get("folder_name", "Inbox")])
    if isinstance(folder_names, str):
        folder_names = [folder_names]

    print(f"  📁 Scanning folders: {', '.join(folder_names)}")
    folders = get_folders(namespace, mailbox_name=config.get("mailbox_name", ""), folder_names=folder_names)

    emails = collect_matching_emails_from_folders(
        folders=folders,
        subject_keywords=config.get("subject_keywords", []),
        start_dt=start_dt,
        end_dt=end_dt,
        max_emails=max_emails,
    )

    print(f"  📧 Total unique emails: {len(emails)}")
    print("")

    analyses = [
        analyze_email(email, config.get("lag_threshold_seconds", 10))
        for email in emails
    ]

    report = build_report(analyses, start_dt, end_dt)
    txt_path = save_report(report, config.get("output_dir", "output"), start_dt, suffix=schedule_label)

    html_content = build_html(analyses, start_dt, end_dt)
    html_path = None
    if html_content:
        html_path = save_html_report(html_content, config.get("output_dir", "output"), start_dt, suffix=schedule_label)

    print(report)
    print(f"  ✅ TXT  Report saved : {txt_path}")
    if html_path:
        print(f"  ✅ HTML Report saved : {html_path}")
    print("")

    to_addr = config.get("summary_mail_to", "")
    cc_addr = cc_override if cc_override else config.get("summary_mail_cc", "")

    if config.get("send_summary_email", False) and to_addr:
        date_label = start_dt.strftime("%d-%m-%Y")
        subject_base = config.get("summary_subject", "GG_Status Summary")
        if schedule_label:
            subject = f"{subject_base} ({date_label} {schedule_label[:2]}:{schedule_label[2:]} IST)"
        else:
            subject = f"{subject_base} ({date_label})"
        send_summary_email(
            outlook=outlook,
            to_addr=to_addr,
            cc_addr=cc_addr,
            subject=subject,
            html_body=html_content or report,
            txt_path=txt_path,
            html_path=html_path
        )
        print("  ✅ Summary email sent with HTML dashboard + attachments.")
    print("")


def run_scheduler(config):
    scheduled_times = config.get("scheduled_times_ist", SCHEDULED_TIMES_DEFAULT)
    if not scheduled_times:
        print("Scheduler enabled but no scheduled_times_ist values found. Running interactive mode instead.")
        start_dt, end_dt, max_emails, cc_override = get_scan_parameters()
        execute_scan(config, start_dt, end_dt, max_emails, cc_override)
        return

    print("  ⏰ Scheduler enabled for IST times:", ", ".join(scheduled_times))
    while True:
        now_utc = datetime.now(timezone.utc)
        next_run_utc, next_run_ist = get_next_scheduled_run_utc(now_utc, scheduled_times)
        wait_seconds = (next_run_utc - now_utc).total_seconds()
        if wait_seconds > 0:
            print(f"  ⏳ Next scheduled run at {next_run_ist.strftime('%Y-%m-%d %H:%M')} IST ({next_run_utc.strftime('%Y-%m-%d %H:%M UTC')}). Waiting {int(wait_seconds)} seconds.")
            while wait_seconds > 0:
                time.sleep(min(wait_seconds, 300))
                now_utc = datetime.now(timezone.utc)
                wait_seconds = (next_run_utc - now_utc).total_seconds()

        schedule_label = format_schedule_label(next_run_ist)
        print(f"  ▶ Running scheduled GG dashboard for {next_run_ist.strftime('%H:%M')} IST.")
        start_dt, end_dt = get_schedule_window(next_run_ist)
        execute_scan(
            config,
            start_dt=start_dt,
            end_dt=end_dt,
            max_emails=config.get("max_emails", 200),
            cc_override=None,
            schedule_label=schedule_label,
        )

        if config.get("schedule_run_once", False):
            print("  ✅ schedule_run_once set; exiting after one scheduled execution.")
            break

        print("  ⏳ Waiting for next scheduled run...")


def main():
    config = load_config()

    if config.get("schedule_runs", False):
        run_scheduler(config)
        return

    # ── Get scan parameters from terminal ──
    start_dt, end_dt, max_emails, cc_override = get_scan_parameters()
    execute_scan(config, start_dt=start_dt, end_dt=end_dt, max_emails=max_emails, cc_override=cc_override)


def parse_args():
    parser = argparse.ArgumentParser(description="Run the GG Outlook summary agent.")
    parser.add_argument(
        "--manual",
        action="store_true",
        help="Run one manual scan now instead of scheduler mode.",
    )
    parser.add_argument(
        "--run-now",
        action="store_true",
        help="Run one immediate scan now and then continue scheduler loop if enabled.",
    )
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    if args.manual:
        config = load_config()
        if config.get("schedule_runs", False):
            print("Manual run requested; overriding scheduler mode for one execution.")
        start_dt, end_dt, max_emails, cc_override = get_scan_parameters()
        execute_scan(config, start_dt=start_dt, end_dt=end_dt, max_emails=max_emails, cc_override=cc_override)
    elif args.run_now:
        config = load_config()
        print("Immediate run requested; executing now.")
        start_dt, end_dt, max_emails, cc_override = get_scan_parameters()
        execute_scan(config, start_dt=start_dt, end_dt=end_dt, max_emails=max_emails, cc_override=cc_override)
        if config.get("schedule_runs", False):
            print("Continuing with scheduler mode after immediate run.")
            run_scheduler(config)
    else:
        main()
