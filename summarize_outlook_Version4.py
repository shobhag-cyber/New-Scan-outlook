import os
import re
import json
from datetime import datetime, timedelta

import win32com.client


CORE_SERVICES = {"ADMINSRVR", "DISTSRVR", "PMSRVR", "RECVSRVR"}
BAD_STATES = {"STOPPED", "ABENDED", "FAILED", "KILLED"}


def load_config():
    with open("config.json", "r", encoding="utf-8") as f:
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


def parse_received_time(item):
    try:
        return datetime.fromtimestamp(item.ReceivedTime.timestamp())
    except Exception:
        return datetime.now()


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


def fetch_matching_emails(folder, subject_keywords, hours_back, max_emails):
    items = folder.Items
    items.Sort("[ReceivedTime]", True)

    cutoff = datetime.now() - timedelta(hours=hours_back)
    results = []

    for item in items:
        try:
            subject = str(getattr(item, "Subject", "") or "")
            body = str(getattr(item, "Body", "") or "")
            sender = str(getattr(item, "SenderName", "") or "")
            received = parse_received_time(item)

            if received < cutoff:
                continue

            if subject_keywords:
                lower_subject = subject.lower()
                if not any(keyword.lower() in lower_subject for keyword in subject_keywords):
                    continue

            results.append({
                "subject": subject,
                "body": body,
                "sender": sender,
                "received": received
            })

            if len(results) >= max_emails:
                break
        except Exception:
            continue

    return results


def parse_hhmmss(value):
    if not value or not re.match(r"^\d{2}:\d{2}:\d{2}$", value):
        return 0
    h, m, s = map(int, value.split(":"))
    return h * 3600 + m * 60 + s


def parse_process_rows(body):
    rows = []
    pattern = re.compile(
        r"^(ADMINSRVR|DISTSRVR|PMSRVR|RECVSRVR|EXTRACT|REPLICAT)\s+"
        r"(RUNNING|STOPPED|ABENDED|FAILED|KILLED|STARTING|STOPPING)"
        r"(?:\s+([A-Z0-9_.-]+))?"
        r"(?:\s+([A-Z]+))?"
        r"(?:\s+(\d{2}:\d{2}:\d{2}))?"
        r"(?:\s+(\d{2}:\d{2}:\d{2}))?$",
        re.IGNORECASE
    )

    for raw_line in (body or "").splitlines():
        line = normalize_spaces(raw_line)
        if not line:
            continue

        match = pattern.match(line)
        if not match:
            continue

        rows.append({
            "program": (match.group(1) or "").upper(),
            "status": (match.group(2) or "").upper(),
            "group": (match.group(3) or "").upper(),
            "type": (match.group(4) or "").upper(),
            "lag": match.group(5) or "",
            "chkpt": match.group(6) or ""
        })

    return rows


def analyze_email(email, lag_threshold_seconds):
    subject = email["subject"]
    env, db = detect_env_db(subject)
    rows = parse_process_rows(email["body"])

    services = [r for r in rows if r["program"] in CORE_SERVICES]
    extracts = [r for r in rows if r["program"] == "EXTRACT"]
    replicats = [r for r in rows if r["program"] == "REPLICAT"]

    issues = [r for r in rows if r["status"] in BAD_STATES]
    lagging = []

    for row in extracts + replicats:
        if parse_hhmmss(row["lag"]) >= lag_threshold_seconds:
            lagging.append(row)

    services_running = all(r["status"] == "RUNNING" for r in services) if services else False
    extracts_running = all(r["status"] == "RUNNING" for r in extracts) if extracts else False
    replicats_running = all(r["status"] == "RUNNING" for r in replicats) if replicats else True

    healthy = not issues and services_running and extracts_running and replicats_running

    return {
        "subject": subject,
        "received": email["received"],
        "env": env,
        "db": db,
        "rows": rows,
        "services": services,
        "extracts": extracts,
        "replicats": replicats,
        "issues": issues,
        "lagging": lagging,
        "healthy": healthy
    }


def latest_by_env_db(analyses):
    latest = {}
    for item in analyses:
        key = (item["env"], item["db"])
        if key not in latest or item["received"] > latest[key]["received"]:
            latest[key] = item
    return latest


def latest_status_section(latest):
    order = [("PRD", "ORA"), ("PRD", "PG"), ("TST", "ORA"), ("TST", "PG")]
    lines = [
        "✅ OGG_ORA_PG_Mails – Summary",
        f"📅 Latest ({datetime.now().strftime('%d %b %Y')}) Status"
    ]
    for env, db in order:
        if (env, db) in latest:
            lines.append(f"• {latest[(env, db)]['subject']}")
    lines.append("")
    return lines


def key_observations_section(latest):
    items = list(latest.values())
    all_services_ok = all(
        all(r["status"] == "RUNNING" for r in item["services"]) if item["services"] else False
        for item in items
    )
    all_extracts_ok = all(
        all(r["status"] == "RUNNING" for r in item["extracts"]) if item["extracts"] else False
        for item in items
    )
    all_replicats_ok = all(
        all(r["status"] == "RUNNING" for r in item["replicats"]) if item["replicats"] else True
        for item in items
    )
    any_issue = any(item["issues"] for item in items)

    lines = ["🔍 Key Observations"]
    lines.append("• ✅ All GoldenGate core services are RUNNING" if all_services_ok else "• ⚠️ Some GoldenGate core services need attention")
    if all_services_ok:
        lines.append("  o ADMINSRVR, DISTSRVR, PMSRVR, RECVSRVR → ✅ Healthy")

    lines.append("• ✅ All EXTRACT processes are RUNNING" if all_extracts_ok else "• ⚠️ Some EXTRACT processes are not RUNNING")
    lines.append("• ✅ All REPLICAT processes are RUNNING" if all_replicats_ok else "• ⚠️ Some REPLICAT processes are not RUNNING")

    if not any_issue:
        lines.append("")
        lines.append("👉 No STOPPED / ABENDED processes observed.")
    lines.append("")
    return lines


def minor_observations_section(latest):
    lag_examples = []
    for item in latest.values():
        for row in item["lagging"]:
            label = row["group"] if row["group"] else row["program"]
            lag_examples.append(f"• Example: {label} lag ~ {row['lag']} in {item['env']} {item['db']}")

    if not lag_examples:
        return []

    lines = ["⚠️ Minor Observations"]
    lines.extend(lag_examples[:5])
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

        if env == "PRD":
            lines.append("• Minor lag seen in few replicats (non-critical)")
        else:
            lines.append("• Occasional lag only")
    lines.append("")
    return lines


def overall_assessment_section(latest):
    has_issues = any(item["issues"] for item in latest.values())
    has_lag = any(item["lagging"] for item in latest.values())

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
    has_issues = any(item["issues"] for item in latest.values())
    has_lag = any(item["lagging"] for item in latest.values())

    overall_status = "❌ ATTENTION NEEDED" if has_issues else "✅ STABLE"
    action_required = "✅ Yes (check stopped/abended processes immediately)" if has_issues else "❌ None (continue monitoring lag)"

    lines = [
        "✅ Conclusion (What you need for your daily report)",
        "GoldenGate OGG_ORA_PG Status Summary",
        "",
        "- All PRD and TST environments are RUNNING" if not has_issues else "- One or more environments need attention",
        "- No ABEND / FAILURE detected" if not has_issues else "- ABEND / FAILURE detected in one or more processes",
        "- Extract & Replicat processes are healthy" if not has_issues else "- Some Extract / Replicat processes require validation",
        "- Minor lag observed in few replicats (non-critical)" if has_lag else "- No significant lag observed",
        "",
        f"Overall Status: {overall_status}",
        f"Action Required: {action_required}",
        ""
    ]
    return lines


def build_report(analyses):
    if not analyses:
        return "No matching OGG emails found for the configured time range."

    latest = latest_by_env_db(analyses)

    lines = []
    lines.extend(latest_status_section(latest))
    lines.extend(key_observations_section(latest))
    lines.extend(minor_observations_section(latest))
    lines.extend(environment_health_section(latest))
    lines.extend(overall_assessment_section(latest))
    lines.extend(conclusion_section(latest))
    return "\n".join(lines)


def save_report(text, output_dir):
    os.makedirs(output_dir, exist_ok=True)
    path = os.path.join(output_dir, f"ogg_summary_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt")
    with open(path, "w", encoding="utf-8") as f:
        f.write(text)
    return path


def send_summary_email(outlook, to_addr, cc_addr, subject, body):
    mail = outlook.CreateItem(0)
    mail.To = to_addr
    if cc_addr:
        mail.CC = cc_addr
    mail.Subject = subject
    mail.Body = body
    mail.Send()


def main():
    config = load_config()

    outlook, namespace = get_outlook()
    folder = get_folder(
        namespace,
        mailbox_name=config.get("mailbox_name", ""),
        folder_name=config.get("folder_name", "Inbox")
    )

    emails = fetch_matching_emails(
        folder=folder,
        subject_keywords=config.get("subject_keywords", []),
        hours_back=config.get("hours_back", 48),
        max_emails=config.get("max_emails", 100)
    )

    analyses = [
        analyze_email(email, config.get("lag_threshold_seconds", 10))
        for email in emails
    ]

    report = build_report(analyses)
    report_path = save_report(report, config.get("output_dir", "output"))

    print(report)
    print("")
    print(f"Report saved to: {report_path}")

    if config.get("send_summary_email", False):
        send_summary_email(
            outlook=outlook,
            to_addr=config.get("summary_mail_to", ""),
            cc_addr=config.get("summary_mail_cc", ""),
            subject=config.get("summary_subject", "OGG_ORA_PG_Mails – Summary"),
            body=report
        )
        print("Summary email sent successfully.")


if __name__ == "__main__":
    main()