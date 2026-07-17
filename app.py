import os
import re

import pandas as pd
import requests

BASE_URL = os.environ.get("SN_BASE_URL", "https://mysupportdesk.service-now.com")
USER = os.environ.get("SN_USER", "")
PWD = os.environ.get("SN_PWD", "")

HEADERS = {
    "Accept": "application/json"
}

TARGET_ASSIGNMENT_GROUPS = [
    "NA - ASRI - Tier 2"
]

AUTO_REQUESTER_NAME = "Adaptive Service_Resource Inventory"
OUTPUT_EXCEL = "auto_ticket_duplicates.xlsx"
PAGE_SIZE = 100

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


def get_opened_by_sys_id(session):
    url = f"{BASE_URL}/api/now/table/sys_user"
    params = {
        "sysparm_query": f"name={AUTO_REQUESTER_NAME}",
        "sysparm_fields": "sys_id",
        "sysparm_limit": "1"
    }

    result = get_json(session, url, params=params).get("result", [])
    return result[0]["sys_id"] if result else None


def get_assignment_group_sys_ids(session):
    url = f"{BASE_URL}/api/now/table/sys_user_group"
    sys_ids = []

    for name in TARGET_ASSIGNMENT_GROUPS:
        params = {
            "sysparm_query": f"name={name}",
            "sysparm_fields": "sys_id",
            "sysparm_limit": "1"
        }

        result = get_json(session, url, params=params).get("result", [])
        if result:
            sys_ids.append(result[0]["sys_id"])

    return sys_ids


def fetch_records(session, table_name, query, fields):
    url = f"{BASE_URL}/api/now/table/{table_name}"
    records = []
    offset = 0

    while True:
        params = {
            "sysparm_query": query,
            "sysparm_fields": fields,
            "sysparm_display_value": "all",
            "sysparm_exclude_reference_link": "true",
            "sysparm_limit": str(PAGE_SIZE),
            "sysparm_offset": str(offset)
        }
        batch = get_json(session, url, params=params).get("result", [])
        if not batch:
            break

        records.extend(batch)
        offset += PAGE_SIZE

    return records


def fetch_auto_tasks(session, opened_by_sys_id, group_sys_ids):
    query = (
        f"assignment_groupIN{','.join(group_sys_ids)}"
        f"^request.opened_by={opened_by_sys_id}"
        f"^stateIN1,2,-5"
    )
    fields = "sys_id,number,state,short_description,request_item"
    return fetch_records(session, "sc_task", query, fields)


def fetch_active_tasks(session, group_sys_ids):
    query = f"assignment_groupIN{','.join(group_sys_ids)}^stateIN1,2,-5"
    fields = "sys_id,number,state,short_description,request_item"
    return fetch_records(session, "sc_task", query, fields)


def fetch_active_incidents(session, group_sys_ids):
    query = f"assignment_groupIN{','.join(group_sys_ids)}^active=true"
    fields = "sys_id,number,state,short_description,description,opened_by"
    return fetch_records(session, "incident", query, fields)


def fetch_task_variables(session, request_item_sys_id):
    if not request_item_sys_id:
        return []

    mtom_url = f"{BASE_URL}/api/now/table/sc_item_option_mtom"
    mtom_params = {
        "sysparm_query": f"request_item={request_item_sys_id}",
        "sysparm_fields": "sc_item_option",
        "sysparm_display_value": "all",
        "sysparm_exclude_reference_link": "true",
        "sysparm_limit": "1000"
    }
    mtom_rows = get_json(session, mtom_url, params=mtom_params).get("result", [])

    variables = []

    for row in mtom_rows:
        option_ref = row.get("sc_item_option") or {}
        option_sys_id = option_ref.get("value") if isinstance(option_ref, dict) else ""
        if not option_sys_id:
            continue

        option_url = f"{BASE_URL}/api/now/table/sc_item_option/{option_sys_id}"
        option_params = {
            "sysparm_display_value": "all",
            "sysparm_exclude_reference_link": "true"
        }
        option = get_json(session, option_url, params=option_params).get("result", {})

        question_label = normalize_value(option.get("item_option_new"))
        value = normalize_value(option.get("value"))
        if not value:
            continue

        variables.append({
            "label": question_label,
            "value": value,
        })

    return variables


def get_order_number_from_task_ui(session, task):
    request_item = task.get("request_item") or {}
    request_item_sys_id = request_item.get("value") if isinstance(request_item, dict) else ""
    variables = fetch_task_variables(session, request_item_sys_id)

    for variable in variables:
        if label_looks_like_order(variable.get("label")):
            return variable.get("value", ""), variables

    for variable in variables:
        order_number = extract_order_from_text(variable.get("value"))
        if order_number:
            return order_number, variables

    return "", variables


def classify_task(task_number, auto_task_numbers):
    return "AUTO" if task_number in auto_task_numbers else "USER"


def build_task_order_index(session, tasks, auto_task_numbers):
    indexed = {}

    for task in tasks:
        order_number, _ = get_order_number_from_task_ui(session, task)
        if not order_number:
            continue

        ticket_number = normalize_value(task.get("number"))
        indexed.setdefault(order_number, []).append({
            "Duplicate Ticket": ticket_number,
            "Duplicate Type": "SC_TASK",
            "Duplicate Source": classify_task(ticket_number, auto_task_numbers),
            "State": normalize_value(task.get("state")),
        })

    return indexed


def build_incident_order_index(incidents):
    indexed = {}

    for incident in incidents:
        order_number = extract_order_from_text(
            incident.get("short_description"),
            incident.get("description"),
        )
        if not order_number:
            continue

        opened_by = normalize_value(incident.get("opened_by"))
        source = "AUTO" if AUTO_REQUESTER_NAME.lower() in opened_by.lower() else "USER"

        indexed.setdefault(order_number, []).append({
            "Duplicate Ticket": normalize_value(incident.get("number")),
            "Duplicate Type": "INCIDENT",
            "Duplicate Source": source,
            "State": normalize_value(incident.get("state")),
        })

    return indexed


def find_duplicate_rows(auto_tasks, task_index, incident_index, auto_task_orders):
    duplicate_rows = []

    for task in auto_tasks:
        task_number = normalize_value(task.get("number"))
        order_number = auto_task_orders.get(task_number, "")

        if not order_number:
            duplicate_rows.append({
                "Auto Ticket": task_number,
                "Order Number": "",
                "Duplicate Found": "NO",
                "Duplicate Ticket": "",
                "Duplicate Type": "",
                "Duplicate Source": "",
                "State": "",
            })
            continue

        matches = []
        seen = set()

        for candidate in task_index.get(order_number, []) + incident_index.get(order_number, []):
            duplicate_ticket = candidate["Duplicate Ticket"]
            duplicate_key = (duplicate_ticket, candidate["Duplicate Type"])

            if duplicate_ticket == task_number or duplicate_key in seen:
                continue

            seen.add(duplicate_key)
            matches.append(candidate)

        if not matches:
            duplicate_rows.append({
                "Auto Ticket": task_number,
                "Order Number": order_number,
                "Duplicate Found": "NO",
                "Duplicate Ticket": "",
                "Duplicate Type": "",
                "Duplicate Source": "",
                "State": "",
            })
            continue

        for match in matches:
            duplicate_rows.append({
                "Auto Ticket": task_number,
                "Order Number": order_number,
                "Duplicate Found": "YES",
                **match,
            })

    return duplicate_rows


def main():
    session = create_session()

    print("Fetching auto tickets and MSD active tickets from API...\n")

    opened_by_sys_id = get_opened_by_sys_id(session)
    group_sys_ids = get_assignment_group_sys_ids(session)

    if not opened_by_sys_id or not group_sys_ids:
        print("Missing requester or assignment group configuration")
        return

    auto_tasks = fetch_auto_tasks(session, opened_by_sys_id, group_sys_ids)
    active_tasks = fetch_active_tasks(session, group_sys_ids)
    active_incidents = fetch_active_incidents(session, group_sys_ids)

    auto_task_numbers = {
        normalize_value(task.get("number"))
        for task in auto_tasks
    }

    auto_task_orders = {}
    for task in auto_tasks:
        task_number = normalize_value(task.get("number"))
        order_number, _ = get_order_number_from_task_ui(session, task)
        auto_task_orders[task_number] = order_number

    task_index = build_task_order_index(session, active_tasks, auto_task_numbers)
    incident_index = build_incident_order_index(active_incidents)
    duplicate_rows = find_duplicate_rows(auto_tasks, task_index, incident_index, auto_task_orders)

    print(f"Auto tickets found: {len(auto_tasks)}")
    print(f"Active tasks scanned: {len(active_tasks)}")
    print(f"Active incidents scanned: {len(active_incidents)}")
    print()

    for row in duplicate_rows:
        print(f"Auto Ticket     : {row['Auto Ticket']}")
        print(f"Order Number    : {row['Order Number'] or 'Not Found'}")
        print(f"Duplicate Found : {row['Duplicate Found']}")
        if row["Duplicate Found"] == "YES":
            print(f"Duplicate Ticket: {row['Duplicate Ticket']}")
            print(f"Type            : {row['Duplicate Type']}")
            print(f"Source          : {row['Duplicate Source']}")
        print("-" * 60)

    pd.DataFrame(duplicate_rows).to_excel(OUTPUT_EXCEL, index=False, engine="openpyxl")
    print(f"Excel created: {OUTPUT_EXCEL}")


if __name__ == "__main__":
    main()


    
#     BASE_URL = "https://mysupportdesk.service-now.com"
# # it is an api -> which has an incident ids taks ids with their details -> 
# # fetch all details with their order id  can be found in any fields , list all active ids with their details
