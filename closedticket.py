import os
import re
import pandas as pd
import requests
import sys
from datetime import datetime
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent

with (BASE_DIR / "script.log").open("a") as f:
    f.write(f"Script ran at {datetime.now()}\n")

BASE_URL = os.environ.get("SN_BASE_URL", "https://mysupportdesk.service-now.com")
USER = os.environ.get("SN_USER", "")
PWD = os.environ.get("SN_PWD", "")

HEADERS = {
    "Accept": "application/json",
    "Content-Type": "application/json"
}

AUTO_USER_NAME = "Adaptive Service_Resource Inventory"
TARGET_ASSIGNMENT_GROUPS = ["NA - ASRI - Tier 2"]
PAGE_SIZE = 200
OUTPUT_EXCEL = BASE_DIR / "auto_task_duplicates.xlsx"
OUTPUT_EXCEL_CLOSED = BASE_DIR / "auto_closed_duplicates_may2026.xlsx"

ORDER_LABEL_KEYWORDS = (
    "order",
    "order id",
    "order number",
    "service order",
    "customer order",
    "request id",
    "so number",
)

ORDER_PATTERNS = [
    re.compile(r"\bFASTR_\d+\b", re.IGNORECASE),
    re.compile(r"\b\d{6,}-\d{3,}\b"),
    re.compile(r"\b(?:SO|ORD|ORDER|SR)[-_]?\d{5,}\b", re.IGNORECASE),
    re.compile(r"\b\d{7,}\b"),
]

# PRB for duplicate tickets
DUPLICATE_PRB = "PRB0003097"

# True = print only | False = close AUTO tickets
DRY_RUN = True


def create_session():
    session = requests.Session()
    session.auth = (USER, PWD)
    session.headers.update(HEADERS)
    return session


def get_json(session, url, params=None):
    response = session.get(url, params=params, timeout=60)
    response.raise_for_status()
    return response.json()


def normalize_value(value):
    if isinstance(value, dict):
        display_value = value.get("display_value")
        raw_value = value.get("value")

        if display_value not in (None, ""):
            return str(display_value).strip()
        if raw_value not in (None, ""):
            return str(raw_value).strip()
        return ""

    if value is None:
        return ""

    return str(value).strip()


def extract_order_from_text(*texts):
    for text in texts:
        normalized = normalize_value(text)
        if not normalized:
            continue

        for pattern in ORDER_PATTERNS:
            match = pattern.search(normalized)
            if match:
                return match.group(0)

    return ""


def label_looks_like_order(label):
    normalized_label = normalize_value(label).lower()
    return any(keyword in normalized_label for keyword in ORDER_LABEL_KEYWORDS)


# =====================================================
# SYS_ID HELPERS
# =====================================================
def get_sys_id(session, table, name):
    response = get_json(
        session,
        f"{BASE_URL}/api/now/table/{table}",
        params={
            "sysparm_query": f"name={name}",
            "sysparm_fields": "sys_id",
            "sysparm_limit": "1",
        },
    )
    return response["result"][0]["sys_id"] if response.get("result") else None


def fetch_records(session, table_name, query, fields):
    records = []
    offset = 0

    while True:
        response = get_json(
            session,
            f"{BASE_URL}/api/now/table/{table_name}",
            params={
                "sysparm_query": query,
                "sysparm_fields": fields,
                "sysparm_display_value": "all",
                "sysparm_exclude_reference_link": "true",
                "sysparm_limit": str(PAGE_SIZE),
                "sysparm_offset": str(offset),
            },
        )
        batch = response.get("result", [])
        if not batch:
            break

        records.extend(batch)
        offset += PAGE_SIZE

    return records


# =====================================================
# FETCH MSD RECORDS
# =====================================================
def fetch_auto_tasks(session, opened_by, group_ids):
    query = (
        f"assignment_groupIN{','.join(group_ids)}"
        f"^request.opened_by={opened_by}"
        f"^stateIN1,2,-5"
    )
    fields = "sys_id,number,state,short_description,description,request_item"
    return fetch_records(session, "sc_task", query, fields)


def fetch_active_tasks(session, group_ids):
    query = f"assignment_groupIN{','.join(group_ids)}^stateIN1,2,-5"
    fields = "sys_id,number,state,short_description,description,request_item,request.opened_by"
    return fetch_records(session, "sc_task", query, fields)


def fetch_active_incidents(session, group_ids):
    query = f"assignment_groupIN{','.join(group_ids)}^active=true"
    fields = "sys_id,number,state,short_description,description,opened_by"
    return fetch_records(session, "incident", query, fields)


def fetch_closed_tasks_may(session, opened_by, group_ids):
    """Fetch AUTO tasks closed in May 2026 from NA - ASRI - Tier 2 group"""
    query = (
        f"assignment_groupIN{','.join(group_ids)}"
        f"^request.opened_by={opened_by}"
        f"^state=3"  # Closed Complete
        f"^closed_atBETWEENjavascript:gs.dateGenerate('2026-05-01','00:00:00')@javascript:gs.dateGenerate('2026-05-31','23:59:59')"
    )
    fields = "sys_id,number,state,short_description,description,request_item,closed_at,closed_by,close_notes,work_notes,cmdb_ci,u_related_problem_record"
    return fetch_records(session, "sc_task", query, fields)


def fetch_all_closed_tasks_may(session, group_ids):
    """Fetch ALL tasks closed in May 2026 from NA - ASRI - Tier 2 group"""
    query = (
        f"assignment_groupIN{','.join(group_ids)}"
        f"^state=3"  # Closed Complete
        f"^closed_atBETWEENjavascript:gs.dateGenerate('2026-05-01','00:00:00')@javascript:gs.dateGenerate('2026-05-31','23:59:59')"
    )
    fields = "sys_id,number,state,short_description,description,request_item,request.opened_by,closed_at,closed_by,close_notes,work_notes,cmdb_ci,u_related_problem_record"
    return fetch_records(session, "sc_task", query, fields)


def fetch_closed_incidents_may(session, group_ids):
    """Fetch incidents closed in May 2026 from NA - ASRI - Tier 2 group"""
    query = (
        f"assignment_groupIN{','.join(group_ids)}"
        f"^state=7"  # Closed
        f"^closed_atBETWEENjavascript:gs.dateGenerate('2026-05-01','00:00:00')@javascript:gs.dateGenerate('2026-05-31','23:59:59')"
    )
    fields = "sys_id,number,state,short_description,description,opened_by,closed_at,closed_by,close_notes,work_notes,cmdb_ci,u_related_problem_record"
    return fetch_records(session, "incident", query, fields)


def fetch_auto_closed_incidents_may(session, opened_by, group_ids):
    """Fetch AUTO incidents closed in May 2026 from NA - ASRI - Tier 2 group"""
    query = (
        f"assignment_groupIN{','.join(group_ids)}"
        f"^opened_by={opened_by}"
        f"^state=7"  # Closed
        f"^closed_atBETWEENjavascript:gs.dateGenerate('2026-05-01','00:00:00')@javascript:gs.dateGenerate('2026-05-31','23:59:59')"
    )
    fields = "sys_id,number,state,short_description,description,opened_by,closed_at,closed_by,close_notes,work_notes,cmdb_ci,u_related_problem_record"
    return fetch_records(session, "incident", query, fields)


def fetch_task_variables(session, request_item_sys_id):
    if not request_item_sys_id:
        return []

    mtom_rows = get_json(
        session,
        f"{BASE_URL}/api/now/table/sc_item_option_mtom",
        params={
            "sysparm_query": f"request_item={request_item_sys_id}",
            "sysparm_fields": "sc_item_option",
            "sysparm_display_value": "all",
            "sysparm_exclude_reference_link": "true",
            "sysparm_limit": "1000",
        },
    ).get("result", [])

    variables = []

    for row in mtom_rows:
        option_ref = row.get("sc_item_option") or {}
        option_sys_id = option_ref.get("value") if isinstance(option_ref, dict) else ""
        if not option_sys_id:
            continue

        option = get_json(
            session,
            f"{BASE_URL}/api/now/table/sc_item_option/{option_sys_id}",
            params={
                "sysparm_display_value": "all",
                "sysparm_exclude_reference_link": "true",
            },
        ).get("result", {})

        question_label = normalize_value(option.get("item_option_new"))
        value = normalize_value(option.get("value"))
        if not value:
            continue

        variables.append({
            "label": question_label,
            "value": value,
        })

    return variables


def get_order_number_from_task(session, task):
    request_item = task.get("request_item") or {}
    request_item_sys_id = request_item.get("value") if isinstance(request_item, dict) else ""
    variables = fetch_task_variables(session, request_item_sys_id)

    for variable in variables:
        if label_looks_like_order(variable.get("label")):
            return variable.get("value", "")

    for variable in variables:
        order_number = extract_order_from_text(variable.get("value"))
        if order_number:
            return order_number

    return extract_order_from_text(task.get("short_description"), task.get("description"))


def get_order_number_from_incident(incident):
    return extract_order_from_text(
        incident.get("short_description"),
        incident.get("description"),
    )


def classify_task(task_number, auto_task_numbers):
    return "AUTO" if task_number in auto_task_numbers else "USER"


def build_task_order_index(session, tasks, auto_task_numbers):
    indexed = {}

    for task in tasks:
        order_number = get_order_number_from_task(session, task)
        if not order_number:
            continue

        ticket_number = normalize_value(task.get("number"))
        indexed.setdefault(order_number, []).append({
            "number": ticket_number,
            "type": "SC_TASK",
            "source": classify_task(ticket_number, auto_task_numbers),
        })

    return indexed


def build_incident_order_index(incidents):
    indexed = {}

    for incident in incidents:
        order_number = get_order_number_from_incident(incident)
        if not order_number:
            continue

        ticket_number = normalize_value(incident.get("number"))
        opened_by = normalize_value(incident.get("opened_by"))
        source = "AUTO" if AUTO_USER_NAME.lower() in opened_by.lower() else "USER"

        indexed.setdefault(order_number, []).append({
            "number": ticket_number,
            "type": "INCIDENT",
            "source": source,
        })

    return indexed


def find_duplicates(order_number, current_task_no, task_index, incident_index):
    duplicates = []
    seen = set()

    for candidate in task_index.get(order_number, []) + incident_index.get(order_number, []):
        candidate_number = candidate["number"]
        candidate_key = (candidate_number, candidate["type"])

        if candidate_number == current_task_no or candidate_key in seen:
            continue

        seen.add(candidate_key)
        duplicates.append(candidate)

    return duplicates


# =====================================================
# UPDATE PRB FIELD
# =====================================================
def update_task_prb(session, sys_id, task_no, prb_number):
    """
    Update the Related Problem Record field for a task.
    
    Args:
        session: Active requests session
        sys_id: System ID of the task
        task_no: Task number (for logging)
        prb_number: Problem record number (e.g., PRB0003097)
    
    Returns:
        bool: True if successful, False otherwise
    """
    try:
        response = session.patch(
            f"{BASE_URL}/api/now/table/sc_task/{sys_id}",
            json={"u_related_problem_record": prb_number},
            timeout=60,
        )
        response.raise_for_status()
        print(f"✅ Updated PRB for {task_no} -> {prb_number}")
        return True
    except Exception as e:
        print(f"❌ Failed to update PRB for {task_no}: {str(e)}")
        return False


# =====================================================
# CLOSE AUTO TASK
# =====================================================
def close_auto_task(session, sys_id, task_no, ref):
    # First, update the PRB field
    update_task_prb(session, sys_id, task_no, DUPLICATE_PRB)
    
    # Then close the task
    response = session.patch(
        f"{BASE_URL}/api/now/table/sc_task/{sys_id}",
        json={
            "state": "Closed Complete",
            "work_notes": f"Duplicate to {ref}",
            "close_notes": f"Duplicate to {ref}"
        },
        timeout=60,
    )
    response.raise_for_status()
    print(f"✅ CLOSED {task_no} -> Duplicate to {ref}")


def analyze_duplicates_for_closing(current_task_no, duplicates):
    """
    Determine if current AUTO task should be closed based on duplicate analysis.
    
    Rules:
    1. If there are only AUTO tickets (no USER tickets):
       - Keep one AUTO ticket open, close the rest
    2. If there are USER tickets present:
       - Close all AUTO tickets
    
    Returns: (should_close, reason, reference_ticket)
    """
    # Count AUTO and USER tickets in duplicates
    user_tickets = [d for d in duplicates if d["source"] == "USER"]
    auto_tickets = [d for d in duplicates if d["source"] == "AUTO"]
    
    # If there are USER tickets, close all AUTO tickets
    if user_tickets:
        reference = user_tickets[0]["number"]
        return (True, f"USER ticket exists - closing AUTO ticket", reference)
    
    # If only AUTO tickets exist (no USER tickets)
    # Keep the first AUTO ticket open, close the rest
    if auto_tickets:
        # Current task should be closed if there's at least one other AUTO ticket
        reference = auto_tickets[0]["number"]
        return (True, f"Multiple AUTO tickets - keeping one open", reference)
    
    # No duplicates to process
    return (False, "No duplicates", None)


def export_excel(path, rows):
    columns = [
        "auto_task",
        "order_id",
        "duplicate_type",
        "duplicate_number",
        "duplicate_source",
        "reference_ticket",
        "action",
    ]
    dataframe = pd.DataFrame(rows, columns=columns)
    dataframe.to_excel(path, index=False, engine="openpyxl")


def export_excel_closed(path, rows):
    """Export closed tickets duplicate analysis to Excel"""
    columns = [
        "auto_task",
        "auto_closed_by",
        "auto_closed_at",
        "auto_close_notes",
        "auto_config_item",
        "auto_prb",
        "order_id",
        "duplicate_type",
        "duplicate_number",
        "duplicate_source",
        "duplicate_status",
        "duplicate_closed_by",
        "duplicate_closed_at",
        "duplicate_close_notes",
        "duplicate_prb",
        "status",
    ]
    dataframe = pd.DataFrame(rows, columns=columns)
    dataframe.to_excel(path, index=False, engine="openpyxl")
    print(f"\n✅ Excel created: {path}")
    print(f"   Total rows: {len(rows)}")
    print(f"   Columns: {', '.join(columns)}")


def analyze_closed_duplicates():
    """Analyze AUTO tickets closed in May 2026 for duplicates in NA - ASRI - Tier 2 group"""
    session = create_session()
    export_rows = []

    print("\n" + "=" * 80)
    print("CLOSED TICKETS DUPLICATE ANALYZER - MAY 2026")
    print(f"Group: NA - ASRI - Tier 2")
    print(f"PRB Filter: {DUPLICATE_PRB}")
    print("=" * 80)

    auto_user_id = get_sys_id(session, "sys_user", AUTO_USER_NAME)
    group_ids = [get_sys_id(session, "sys_user_group", g) for g in TARGET_ASSIGNMENT_GROUPS]

    if not auto_user_id or not all(group_ids):
        print("❌ Failed to resolve AUTO user or group sys_id")
        return

    # Fetch AUTO tickets closed in May
    print(f"\n📥 Fetching AUTO tasks closed in May...")
    auto_closed_tasks = fetch_closed_tasks_may(session, auto_user_id, group_ids)
    
    print(f"📥 Fetching AUTO incidents closed in May...")
    auto_closed_incidents = fetch_auto_closed_incidents_may(session, auto_user_id, group_ids)
    
    # Combine tasks and incidents
    all_auto_closed = list(auto_closed_tasks) + list(auto_closed_incidents)
    print(f"   Total AUTO tickets (tasks + incidents): {len(all_auto_closed)}")
    
    # Filter for tickets with PRB0003097 (duplicate problem record)
    print(f"   Filtering for tickets with PRB={DUPLICATE_PRB}...")
    duplicate_auto_tickets = []
    for ticket in all_auto_closed:
        prb = normalize_value(ticket.get("u_related_problem_record", ""))
        
        # Include only tickets with PRB0003097
        if prb == DUPLICATE_PRB:
            duplicate_auto_tickets.append(ticket)
    
    auto_closed_tasks = duplicate_auto_tickets
    print(f"   Found {len(auto_closed_tasks)} AUTO tickets with PRB={DUPLICATE_PRB}")
    
    # Fetch ALL tickets closed in May (to find duplicates)
    print("📥 Fetching ALL closed tasks in May...")
    all_closed_tasks = fetch_all_closed_tasks_may(session, group_ids)
    
    print("📥 Fetching ALL closed incidents in May...")
    all_closed_incidents = fetch_closed_incidents_may(session, group_ids)
    
    # Fetch ALL ACTIVE tickets (to find duplicates)
    print("📥 Fetching ALL active tasks...")
    all_active_tasks = fetch_active_tasks(session, group_ids)
    
    print("📥 Fetching ALL active incidents...")
    all_active_incidents = fetch_active_incidents(session, group_ids)

    print(f"\n✅ AUTO TASKS CLOSED AS DUPLICATES: {len(auto_closed_tasks)}")
    print(f"✅ ALL TASKS CLOSED IN MAY: {len(all_closed_tasks)}")
    print(f"✅ ALL INCIDENTS CLOSED IN MAY: {len(all_closed_incidents)}")
    print(f"✅ ALL ACTIVE TASKS: {len(all_active_tasks)}")
    print(f"✅ ALL ACTIVE INCIDENTS: {len(all_active_incidents)}")

    # Analyze each AUTO ticket - extract order numbers only from AUTO tickets
    duplicate_count = 0
    no_duplicate_count = 0
    no_order_count = 0
    
    print(f"\n🔎 Analyzing {len(auto_closed_tasks)} AUTO tickets for duplicates...")
    print("   (Extracting order numbers and searching for duplicates...)\n")

    for idx, task in enumerate(auto_closed_tasks, 1):
        task_no = normalize_value(task.get("number"))
        closed_at = normalize_value(task.get("closed_at"))
        closed_by = normalize_value(task.get("closed_by"))
        close_notes = normalize_value(task.get("close_notes"))
        config_item = normalize_value(task.get("cmdb_ci"))
        prb = normalize_value(task.get("u_related_problem_record"))
        
        # Extract order number from THIS AUTO ticket
        if idx % 10 == 0:
            print(f"[{idx}/{len(auto_closed_tasks)}] Processing {task_no}...")
        
        # Check if it's a task or incident
        if task_no.startswith("TASK"):
            order_no = get_order_number_from_task(session, task)
        else:  # Incident
            order_no = get_order_number_from_incident(task)

        if not order_no:
            no_order_count += 1
            export_rows.append({
                "auto_task": task_no,
                "auto_closed_by": closed_by,
                "auto_closed_at": closed_at,
                "auto_close_notes": close_notes,
                "auto_config_item": config_item,
                "auto_prb": prb,
                "order_id": "",
                "duplicate_type": "",
                "duplicate_number": "",
                "duplicate_status": "",
                "duplicate_source": "",
                "duplicate_closed_by": "",
                "duplicate_closed_at": "",
                "duplicate_close_notes": "",
                "duplicate_prb": "",
                "status": "ORDER NOT FOUND",
            })
            continue

        # Search for this order number in OTHER closed tasks/incidents using text search
        duplicates = []
        
        # Search in closed tasks
        for other_task in all_closed_tasks:
            other_task_no = normalize_value(other_task.get("number"))
            if other_task_no == task_no:  # Skip self
                continue
            
            # Check if order number appears in description or short_description
            desc = normalize_value(other_task.get("description", ""))
            short_desc = normalize_value(other_task.get("short_description", ""))
            
            if order_no in desc or order_no in short_desc:
                # Determine if it's AUTO or USER
                opened_by = normalize_value(other_task.get("request.opened_by", ""))
                source = "AUTO" if AUTO_USER_NAME.lower() in opened_by.lower() else "USER"
                
                duplicates.append({
                    "number": other_task_no,
                    "type": "SC_TASK",
                    "source": source,
                    "status": "CLOSED",
                    "closed_at": normalize_value(other_task.get("closed_at", "")),
                    "closed_by": normalize_value(other_task.get("closed_by", "")),
                    "close_notes": normalize_value(other_task.get("close_notes", "")),
                    "work_notes": normalize_value(other_task.get("work_notes", "")),
                    "config_item": normalize_value(other_task.get("cmdb_ci", "")),
                    "prb": normalize_value(other_task.get("u_related_problem_record", "")),
                })
        
        # Search in closed incidents
        for incident in all_closed_incidents:
            incident_no = normalize_value(incident.get("number"))
            desc = normalize_value(incident.get("description", ""))
            short_desc = normalize_value(incident.get("short_description", ""))
            
            if order_no in desc or order_no in short_desc:
                opened_by = normalize_value(incident.get("opened_by", ""))
                source = "AUTO" if AUTO_USER_NAME.lower() in opened_by.lower() else "USER"
                
                duplicates.append({
                    "number": incident_no,
                    "type": "INCIDENT",
                    "source": source,
                    "status": "CLOSED",
                    "closed_at": normalize_value(incident.get("closed_at", "")),
                    "closed_by": normalize_value(incident.get("closed_by", "")),
                    "close_notes": normalize_value(incident.get("close_notes", "")),
                    "work_notes": normalize_value(incident.get("work_notes", "")),
                    "config_item": normalize_value(incident.get("cmdb_ci", "")),
                    "prb": normalize_value(incident.get("u_related_problem_record", "")),
                })
        
        # Search in active tasks
        for active_task in all_active_tasks:
            active_task_no = normalize_value(active_task.get("number"))
            desc = normalize_value(active_task.get("description", ""))
            short_desc = normalize_value(active_task.get("short_description", ""))
            
            if order_no in desc or order_no in short_desc:
                opened_by = normalize_value(active_task.get("request.opened_by", ""))
                source = "AUTO" if AUTO_USER_NAME.lower() in opened_by.lower() else "USER"
                
                duplicates.append({
                    "number": active_task_no,
                    "type": "SC_TASK",
                    "source": source,
                    "status": "ACTIVE",
                    "closed_at": "",
                    "closed_by": "",
                    "close_notes": "",
                    "work_notes": "",
                    "config_item": "",
                    "prb": "",
                })
        
        # Search in active incidents
        for active_incident in all_active_incidents:
            active_incident_no = normalize_value(active_incident.get("number"))
            desc = normalize_value(active_incident.get("description", ""))
            short_desc = normalize_value(active_incident.get("short_description", ""))
            
            if order_no in desc or order_no in short_desc:
                opened_by = normalize_value(active_incident.get("opened_by", ""))
                source = "AUTO" if AUTO_USER_NAME.lower() in opened_by.lower() else "USER"
                
                duplicates.append({
                    "number": active_incident_no,
                    "type": "INCIDENT",
                    "source": source,
                    "status": "ACTIVE",
                    "closed_at": "",
                    "closed_by": "",
                    "close_notes": "",
                    "work_notes": "",
                    "config_item": "",
                    "prb": "",
                })

        if not duplicates:
            no_duplicate_count += 1
            export_rows.append({
                "auto_task": task_no,
                "auto_closed_by": closed_by,
                "auto_closed_at": closed_at,
                "auto_close_notes": close_notes,
                "auto_config_item": config_item,
                "auto_prb": prb,
                "order_id": order_no,
                "duplicate_type": "",
                "duplicate_status": "",
                "duplicate_number": "",
                "duplicate_source": "",
                "duplicate_closed_by": "",
                "duplicate_closed_at": "",
                "duplicate_close_notes": "",
                "duplicate_prb": "",
                "status": "NO DUPLICATES",
            })
            continue

        # Found duplicates - print details
        duplicate_count += 1
        print(f"\n🔴 {task_no} | Order: {order_no} | Closed: {closed_at}")
        print(f"   Found {len(duplicates)} duplicate(s):")
        
        for duplicate in duplicates:
            dup_number = duplicate['number']
            dup_type = duplicate['type']
            dup_source = duplicate['source']
            dup_status = duplicate.get('status', 'CLOSED')
            dup_closed_at = duplicate.get('closed_at', '')
            dup_closed_by = duplicate.get('closed_by', '')
            dup_close_notes = duplicate.get('close_notes', '')
            dup_prb = duplicate.get('prb', '')
            
            status_display = f"[{dup_status}]" if dup_status == "ACTIVE" else f"Closed: {dup_closed_at}"
            print(f"   → {dup_type}: {dup_number} ({dup_source}) - {status_display}")
            
            export_rows.append({
                "auto_task": task_no,
                "auto_closed_by": closed_by,
                "auto_closed_at": closed_at,
                "auto_close_notes": close_notes,
                "auto_config_item": config_item,
                "auto_prb": prb,
                "order_id": order_no,
                "duplicate_type": dup_type,
                "duplicate_number": dup_number,
                "duplicate_source": dup_source,
                "duplicate_status": dup_status,
                "duplicate_closed_by": dup_closed_by,
                "duplicate_closed_at": dup_closed_at,
                "duplicate_close_notes": dup_close_notes,
                "duplicate_prb": dup_prb,
                "status": "DUPLICATE FOUND",
            })

    # Summary
    print("\n" + "=" * 80)
    print("📊 SUMMARY")
    print("=" * 80)
    print(f"Total AUTO tickets closed in May: {len(auto_closed_tasks)}")
    print(f"AUTO tickets with duplicates: {duplicate_count}")
    print(f"AUTO tickets without duplicates: {no_duplicate_count}")
    print(f"AUTO tickets without order number: {no_order_count}")

    export_excel_closed(OUTPUT_EXCEL_CLOSED, export_rows)
    print("=" * 80)


# =====================================================
# MAIN
# =====================================================
def main():
    session = create_session()
    export_rows = []

    print("\nAUTO DUPLICATE ANALYZER")
    print("DRY RUN MODE:", DRY_RUN)
    print("=" * 70)

    auto_user_id = get_sys_id(session, "sys_user", AUTO_USER_NAME)
    group_ids = [get_sys_id(session, "sys_user_group", g) for g in TARGET_ASSIGNMENT_GROUPS]

    if not auto_user_id or not all(group_ids):
        print("Failed to resolve AUTO user or group sys_id")
        return

    auto_tasks = fetch_auto_tasks(session, auto_user_id, group_ids)
    active_tasks = fetch_active_tasks(session, group_ids)
    active_incidents = fetch_active_incidents(session, group_ids)
    auto_task_numbers = {normalize_value(task.get("number")) for task in auto_tasks}

    task_index = build_task_order_index(session, active_tasks, auto_task_numbers)
    incident_index = build_incident_order_index(active_incidents)

    print(f"AUTO TASKS FOUND: {len(auto_tasks)}")
    print(f"ACTIVE TASKS SCANNED: {len(active_tasks)}")
    print(f"ACTIVE INCIDENTS SCANNED: {len(active_incidents)}")

    # Group AUTO tasks by order number to handle multiple AUTO tickets for same order
    auto_tasks_by_order = {}
    for task in auto_tasks:
        order_no = get_order_number_from_task(session, task)
        if order_no:
            auto_tasks_by_order.setdefault(order_no, []).append(task)

    # Track which AUTO tasks to keep open
    tasks_to_keep_open = set()
    
    # For each order with multiple AUTO tickets, mark the first one to keep open
    for order_no, tasks in auto_tasks_by_order.items():
        if len(tasks) > 1:
            # Keep the first AUTO ticket open for this order
            first_task_no = normalize_value(tasks[0].get("number"))
            tasks_to_keep_open.add(first_task_no)
            print(f"\nOrder {order_no} has {len(tasks)} AUTO tickets - will keep {first_task_no} open")

    for task in auto_tasks:
        task_no = normalize_value(task.get("number"))
        sys_id = normalize_value(task.get("sys_id"))
        order_no = get_order_number_from_task(session, task)

        print("\n" + "=" * 70)
        print(f"AUTO TASK   : {task_no}")
        print(f"ORDER ID    : {order_no or 'NOT FOUND'}")

        if not order_no:
            export_rows.append({
                "auto_task": task_no,
                "order_id": "",
                "duplicate_type": "",
                "duplicate_number": "",
                "duplicate_source": "",
                "reference_ticket": "",
                "action": "ORDER NOT FOUND",
            })
            continue

        duplicates = find_duplicates(order_no, task_no, task_index, incident_index)

        if not duplicates:
            print("DUPLICATES  : NONE")
            export_rows.append({
                "auto_task": task_no,
                "order_id": order_no,
                "duplicate_type": "",
                "duplicate_number": "",
                "duplicate_source": "",
                "reference_ticket": "",
                "action": "NO DUPLICATES",
            })
            continue

        print("DUPLICATES FOUND:")
        for duplicate in duplicates:
            print(
                f" -> {duplicate['type']} : {duplicate['number']} ({duplicate['source']})"
            )

        # Analyze if this AUTO task should be closed
        should_close, reason, reference_ticket = analyze_duplicates_for_closing(
            task_no, duplicates
        )
        
        # If this task is marked to keep open (first AUTO ticket for an order with multiple AUTOs)
        # AND there are no USER tickets, then don't close it
        user_tickets = [d for d in duplicates if d["source"] == "USER"]
        if task_no in tasks_to_keep_open and not user_tickets:
            should_close = False
            reason = "Kept open - first AUTO ticket for this order"
            print(f"DECISION    : KEEP OPEN (first AUTO ticket)")
            export_rows.append({
                "auto_task": task_no,
                "order_id": order_no,
                "duplicate_type": "",
                "duplicate_number": "",
                "duplicate_source": "",
                "reference_ticket": "",
                "action": "KEPT OPEN - FIRST AUTO TICKET",
            })
            continue

        print(f"DECISION    : {reason}")
        print(f"REFERENCE   : {reference_ticket}")

        if should_close:
            if DRY_RUN:
                print("ACTION      : DRY RUN - NO CLOSE")
                action = "DRY RUN - NO CLOSE"
            else:
                close_auto_task(session, sys_id, task_no, reference_ticket)
                action = f"CLOSED AS DUPLICATE TO {reference_ticket}"
        else:
            action = "KEPT OPEN"
            print(f"ACTION      : KEPT OPEN")

        for duplicate in duplicates:
            export_rows.append({
                "auto_task": task_no,
                "order_id": order_no,
                "duplicate_type": duplicate["type"],
                "duplicate_number": duplicate["number"],
                "duplicate_source": duplicate["source"],
                "reference_ticket": reference_ticket if should_close else "",
                "action": action,
            })

    export_excel(OUTPUT_EXCEL, export_rows)
    print(f"\nExcel created: {OUTPUT_EXCEL}")

    print("\nPROCESS COMPLETED")


if __name__ == "__main__":
    # Skip active tickets analysis - only analyze closed tickets
    # main()
    
    # Analyze closed tickets from May 2026
    analyze_closed_duplicates()