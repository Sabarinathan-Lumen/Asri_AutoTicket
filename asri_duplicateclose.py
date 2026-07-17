import re
import pandas as pd
import requests
import sys
from datetime import datetime
from pathlib import Path
import logging
import configparser
import cx_Oracle
import traceback
import os

BASE_DIR = Path(__file__).resolve().parent

# Setup logging
logging.basicConfig(
    filename=os.path.join(BASE_DIR, 'asri_duplicateclose.log'),
    level=logging.INFO,
    format='%(asctime)s %(levelname)s %(message)s'
)

logging.info("=" * 80)
logging.info("ASRI Duplicate Detection Script Started")
logging.info("=" * 80)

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
OUTPUT_EXCEL_CLOSED = BASE_DIR / "auto_closed_duplicates.xlsx"

# Closed ticket analysis lookback (hours)
# Adjust this based on how frequently the backend scheduler runs the script
CLOSED_TICKETS_LOOKBACK_HOURS = 3  # Default: last 3 hours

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


# =====================================================
# DATABASE CONNECTION AND TABLE CREATION
# =====================================================
def get_oracle_connection():
    """Create Oracle database connection using config from db_config.ini"""
    try:
        config = configparser.ConfigParser()
        config_path = os.path.join(os.path.dirname(__file__), 'db_config.ini')
        config.read(config_path)
        
        username = config.get('oracle_db', 'username')
        password = config.get('oracle_db', 'password')
        hostname = config.get('oracle_db', 'hostname')
        servicename = config.get('oracle_db', 'servicename')
        port = config.get('oracle_db', 'port', fallback='1521')
        
        dsn = cx_Oracle.makedsn(hostname, port, service_name=servicename)
        connection = cx_Oracle.connect(username, password, dsn)
        logging.info(f"✅ Connected to Oracle: {username}@{hostname}:{port}/{servicename}")
        return connection
    except cx_Oracle.DatabaseError as e:
        error_obj, = e.args
        logging.error(f"Oracle Database Error: {error_obj.code} - {error_obj.message}")
        logging.error(f"Full traceback: {traceback.format_exc()}")
        return None
    except Exception as e:
        logging.error(f"Failed to connect to Oracle database: {e}")
        logging.error(f"Full traceback: {traceback.format_exc()}")
        return None


def create_duplicate_detect_close_table(connection):
    """Create table for storing duplicate detection and closure tracking data"""
    try:
        cursor = connection.cursor()
        
        # Create main duplicate detection table
        create_table_sql = """
        CREATE TABLE DUPLICATE_DETECT_CLOSE (
            ID NUMBER GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
            RUN_TYPE VARCHAR2(50),
            AUTO_TASK VARCHAR2(100),
            AUTO_CLOSED_BY VARCHAR2(200),
            AUTO_CLOSED_AT TIMESTAMP,
            AUTO_CLOSE_NOTES VARCHAR2(4000),
            AUTO_CONFIG_ITEM VARCHAR2(500),
            AUTO_PRB VARCHAR2(100),
            ORDER_ID VARCHAR2(200),
            DUPLICATE_TYPE VARCHAR2(50),
            DUPLICATE_NUMBER VARCHAR2(100),
            DUPLICATE_SOURCE VARCHAR2(50),
            DUPLICATE_STATUS VARCHAR2(50),
            DUPLICATE_CLOSED_BY VARCHAR2(200),
            DUPLICATE_CLOSED_AT TIMESTAMP,
            DUPLICATE_CLOSE_NOTES VARCHAR2(4000),
            DUPLICATE_PRB VARCHAR2(100),
            REFERENCE_TICKET VARCHAR2(100),
            ACTION VARCHAR2(200),
            STATUS VARCHAR2(200),
            REPORT_DATE DATE DEFAULT SYSDATE,
            CREATED_AT TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        """
        
        # Create summary table for daily statistics
        create_summary_table = """
        CREATE TABLE DUPLICATE_DETECT_SUMMARY (
            ID NUMBER GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
            RUN_TYPE VARCHAR2(50),
            REPORT_DATE DATE,
            TOTAL_AUTO_TASKS NUMBER,
            DUPLICATES_FOUND NUMBER,
            NO_DUPLICATES NUMBER,
            NO_ORDER_FOUND NUMBER,
            TICKETS_CLOSED NUMBER,
            TICKETS_KEPT_OPEN NUMBER,
            DRY_RUN_MODE VARCHAR2(10),
            CREATED_AT TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        """
        
        # Try to create main table
        try:
            cursor.execute(create_table_sql)
            connection.commit()
            logging.info("✅ Created DUPLICATE_DETECT_CLOSE table")
        except cx_Oracle.DatabaseError as e:
            error_obj, = e.args
            if error_obj.code == 955:  # Table already exists
                logging.info("ℹ️  DUPLICATE_DETECT_CLOSE table already exists")
            else:
                logging.error(f"Error creating DUPLICATE_DETECT_CLOSE: {error_obj.code} - {error_obj.message}")
                raise
        
        # Try to create summary table
        try:
            cursor.execute(create_summary_table)
            connection.commit()
            logging.info("✅ Created DUPLICATE_DETECT_SUMMARY table")
        except cx_Oracle.DatabaseError as e:
            error_obj, = e.args
            if error_obj.code == 955:  # Table already exists
                logging.info("ℹ️  DUPLICATE_DETECT_SUMMARY table already exists")
            else:
                logging.error(f"Error creating DUPLICATE_DETECT_SUMMARY: {error_obj.code} - {error_obj.message}")
                raise
        
        connection.commit()
        cursor.close()
        return True
    except cx_Oracle.DatabaseError as e:
        error_obj, = e.args
        logging.error(f"Oracle error creating tables: {error_obj.code} - {error_obj.message}")
        logging.error(f"Full traceback: {traceback.format_exc()}")
        return False
    except Exception as e:
        logging.error(f"Failed to create tables: {e}")
        logging.error(f"Full traceback: {traceback.format_exc()}")
        return False


def insert_duplicate_data_to_db(run_type, export_rows, stats):
    """Insert duplicate detection data into Oracle database"""
    connection = None
    try:
        connection = get_oracle_connection()
        if not connection:
            logging.error("❌ Could not establish database connection")
            return False
        
        # Create tables if they don't exist
        if not create_duplicate_detect_close_table(connection):
            logging.error("❌ Could not create/verify tables")
            return False
        
        cursor = connection.cursor()
        report_date = datetime.now().date()
        
        # Insert detail records
        detail_insert_sql = """
        INSERT INTO DUPLICATE_DETECT_CLOSE 
        (RUN_TYPE, AUTO_TASK, AUTO_CLOSED_BY, AUTO_CLOSED_AT, AUTO_CLOSE_NOTES, 
         AUTO_CONFIG_ITEM, AUTO_PRB, ORDER_ID, DUPLICATE_TYPE, DUPLICATE_NUMBER, 
         DUPLICATE_SOURCE, DUPLICATE_STATUS, DUPLICATE_CLOSED_BY, DUPLICATE_CLOSED_AT, 
         DUPLICATE_CLOSE_NOTES, DUPLICATE_PRB, REFERENCE_TICKET, ACTION, STATUS, REPORT_DATE)
        VALUES (:1, :2, :3, :4, :5, :6, :7, :8, :9, :10, :11, :12, :13, :14, :15, :16, :17, :18, :19, :20)
        """
        
        detail_records = []
        for row in export_rows:
            try:
                # Parse dates if present
                auto_closed_at = None
                if row.get('auto_closed_at'):
                    try:
                        auto_closed_at = pd.to_datetime(row['auto_closed_at']).to_pydatetime()
                    except:
                        pass
                
                duplicate_closed_at = None
                if row.get('duplicate_closed_at'):
                    try:
                        duplicate_closed_at = pd.to_datetime(row['duplicate_closed_at']).to_pydatetime()
                    except:
                        pass
                
                detail_records.append((
                    run_type,
                    str(row.get('auto_task', '')),
                    str(row.get('auto_closed_by', '')),
                    auto_closed_at,
                    str(row.get('auto_close_notes', ''))[:4000],  # Limit to 4000 chars
                    str(row.get('auto_config_item', '')),
                    str(row.get('auto_prb', '')),
                    str(row.get('order_id', '')),
                    str(row.get('duplicate_type', '')),
                    str(row.get('duplicate_number', '')),
                    str(row.get('duplicate_source', '')),
                    str(row.get('duplicate_status', '')),
                    str(row.get('duplicate_closed_by', '')),
                    duplicate_closed_at,
                    str(row.get('duplicate_close_notes', ''))[:4000],  # Limit to 4000 chars
                    str(row.get('duplicate_prb', '')),
                    str(row.get('reference_ticket', '')),
                    str(row.get('action', '')),
                    str(row.get('status', '')),
                    report_date
                ))
            except Exception as row_error:
                logging.warning(f"⚠️  Skipping row due to error: {row_error}")
                logging.warning(f"Row data: {row}")
                continue
        
        if detail_records:
            try:
                cursor.executemany(detail_insert_sql, detail_records)
                logging.info(f"✅ Inserted {len(detail_records)} records into DUPLICATE_DETECT_CLOSE")
            except cx_Oracle.DatabaseError as e:
                error_obj, = e.args
                logging.error(f"Oracle error inserting detail records: {error_obj.code} - {error_obj.message}")
                logging.error(f"Full traceback: {traceback.format_exc()}")
                raise
        else:
            logging.warning("⚠️  No detail records to insert")
        
        # Insert summary data
        summary_insert_sql = """
        INSERT INTO DUPLICATE_DETECT_SUMMARY 
        (RUN_TYPE, REPORT_DATE, TOTAL_AUTO_TASKS, DUPLICATES_FOUND, NO_DUPLICATES, 
         NO_ORDER_FOUND, TICKETS_CLOSED, TICKETS_KEPT_OPEN, DRY_RUN_MODE)
        VALUES (:1, :2, :3, :4, :5, :6, :7, :8, :9)
        """
        
        try:
            cursor.execute(summary_insert_sql, (
                run_type,
                report_date,
                stats.get('total_auto_tasks', 0),
                stats.get('duplicates_found', 0),
                stats.get('no_duplicates', 0),
                stats.get('no_order_found', 0),
                stats.get('tickets_closed', 0),
                stats.get('tickets_kept_open', 0),
                'YES' if DRY_RUN else 'NO'
            ))
            
            logging.info(f"✅ Inserted summary: {stats.get('total_auto_tasks', 0)} tasks, "
                        f"{stats.get('duplicates_found', 0)} duplicates, "
                        f"{stats.get('tickets_closed', 0)} closed")
        except cx_Oracle.DatabaseError as e:
            error_obj, = e.args
            logging.error(f"Oracle error inserting summary: {error_obj.code} - {error_obj.message}")
            logging.error(f"Full traceback: {traceback.format_exc()}")
            raise
        
        connection.commit()
        cursor.close()
        logging.info("✅ Successfully inserted all duplicate detection data to database")
        return True
        
    except cx_Oracle.DatabaseError as e:
        error_obj, = e.args
        logging.error(f"Oracle Database Error: {error_obj.code} - {error_obj.message}")
        logging.error(f"Full traceback: {traceback.format_exc()}")
        if connection:
            connection.rollback()
        return False
    except Exception as e:
        logging.error(f"Failed to insert duplicate data to database: {e}")
        logging.error(f"Full traceback: {traceback.format_exc()}")
        if connection:
            connection.rollback()
        return False
    finally:
        if connection:
            connection.close()
            logging.info("Database connection closed")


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


def fetch_closed_tasks_recent(session, opened_by, group_ids, hours_back=4):
    """Fetch AUTO tasks closed in the last N hours from NA - ASRI - Tier 2 group"""
    query = (
        f"assignment_groupIN{','.join(group_ids)}"
        f"^request.opened_by={opened_by}"
        f"^state=3"  # Closed Complete
        f"^closed_atONLast {hours_back} hours@javascript:gs.hoursAgo({hours_back})"
    )
    fields = "sys_id,number,state,short_description,description,request_item,closed_at,closed_by,close_notes,work_notes,cmdb_ci,u_related_problem_record"
    return fetch_records(session, "sc_task", query, fields)


def fetch_all_closed_tasks_recent(session, group_ids, hours_back=4):
    """Fetch ALL tasks closed in the last N hours from NA - ASRI - Tier 2 group"""
    query = (
        f"assignment_groupIN{','.join(group_ids)}"
        f"^state=3"  # Closed Complete
        f"^closed_atONLast {hours_back} hours@javascript:gs.hoursAgo({hours_back})"
    )
    fields = "sys_id,number,state,short_description,description,request_item,request.opened_by,closed_at,closed_by,close_notes,work_notes,cmdb_ci,u_related_problem_record"
    return fetch_records(session, "sc_task", query, fields)


def fetch_closed_incidents_recent(session, group_ids, hours_back=4):
    """Fetch incidents closed in the last N hours from NA - ASRI - Tier 2 group"""
    query = (
        f"assignment_groupIN{','.join(group_ids)}"
        f"^state=7"  # Closed
        f"^closed_atONLast {hours_back} hours@javascript:gs.hoursAgo({hours_back})"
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
    """Analyze recently closed AUTO tickets for duplicates in NA - ASRI - Tier 2 group"""
    session = create_session()
    export_rows = []

    lookback_hours = CLOSED_TICKETS_LOOKBACK_HOURS
    print("\n" + "=" * 80)
    print(f"CLOSED TICKETS DUPLICATE ANALYZER - LAST {lookback_hours} HOURS")
    print(f"Group: NA - ASRI - Tier 2")
    print(f"PRB Filter: {DUPLICATE_PRB}")
    print("=" * 80)
    
    logging.info("=" * 80)
    logging.info(f"Starting Closed Tickets Duplicate Analysis - LAST {lookback_hours} HOURS")
    logging.info("=" * 80)

    auto_user_id = get_sys_id(session, "sys_user", AUTO_USER_NAME)
    group_ids = [get_sys_id(session, "sys_user_group", g) for g in TARGET_ASSIGNMENT_GROUPS]

    if not auto_user_id or not all(group_ids):
        print("❌ Failed to resolve AUTO user or group sys_id")
        logging.error("❌ Failed to resolve AUTO user or group sys_id")
        return

    # Fetch AUTO tickets closed recently
    print(f"\n📥 Fetching AUTO tickets closed in last {lookback_hours} hours...")
    logging.info(f"Fetching AUTO tickets closed in last {lookback_hours} hours...")
    auto_closed_tasks = fetch_closed_tasks_recent(session, auto_user_id, group_ids, lookback_hours)
    
    # Filter for tickets with duplicate PRB or duplicate in close notes
    print(f"   Filtering for duplicate tickets (PRB={DUPLICATE_PRB} or 'duplicate' in close notes)...")
    logging.info(f"Filtering for duplicate tickets (PRB={DUPLICATE_PRB} or 'duplicate' in close notes)")
    duplicate_auto_tasks = []
    for task in auto_closed_tasks:
        prb = normalize_value(task.get("u_related_problem_record", ""))
        close_notes = normalize_value(task.get("close_notes", "")).lower()
        work_notes = normalize_value(task.get("work_notes", "")).lower()
        
        # Check if ticket has duplicate PRB or contains "duplicate" or "dpl" in notes
        if (prb == DUPLICATE_PRB or 
            "duplicate" in close_notes or 
            "dpl" in close_notes or
            "duplicate" in work_notes or
            "dpl" in work_notes):
            duplicate_auto_tasks.append(task)
    
    auto_closed_tasks = duplicate_auto_tasks
    print(f"   Found {len(auto_closed_tasks)} AUTO tickets closed as duplicates")
    logging.info(f"Found {len(auto_closed_tasks)} AUTO tickets closed as duplicates")
    
    # Fetch ALL tickets closed recently (to find duplicates)
    print(f"📥 Fetching ALL closed tasks in last {lookback_hours} hours...")
    logging.info(f"Fetching ALL closed tasks in last {lookback_hours} hours...")
    all_closed_tasks = fetch_all_closed_tasks_recent(session, group_ids, lookback_hours)
    
    print(f"📥 Fetching ALL closed incidents in last {lookback_hours} hours...")
    logging.info(f"Fetching ALL closed incidents in last {lookback_hours} hours...")
    all_closed_incidents = fetch_closed_incidents_recent(session, group_ids, lookback_hours)
    
    # Fetch ALL ACTIVE tickets (to find duplicates)
    print("📥 Fetching ALL active tasks...")
    logging.info("Fetching ALL active tasks...")
    all_active_tasks = fetch_active_tasks(session, group_ids)
    
    print("📥 Fetching ALL active incidents...")
    logging.info("Fetching ALL active incidents...")
    all_active_incidents = fetch_active_incidents(session, group_ids)

    print(f"\n✅ AUTO TASKS CLOSED AS DUPLICATES: {len(auto_closed_tasks)}")
    print(f"✅ ALL TASKS CLOSED (Last {lookback_hours} hours): {len(all_closed_tasks)}")
    print(f"✅ ALL INCIDENTS CLOSED (Last {lookback_hours} hours): {len(all_closed_incidents)}")
    print(f"✅ ALL ACTIVE TASKS: {len(all_active_tasks)}")
    print(f"✅ ALL ACTIVE INCIDENTS: {len(all_active_incidents)}")
    
    logging.info(f"AUTO TASKS CLOSED AS DUPLICATES: {len(auto_closed_tasks)}")
    logging.info(f"ALL TASKS CLOSED (Last {lookback_hours} hours): {len(all_closed_tasks)}")
    logging.info(f"ALL INCIDENTS CLOSED (Last {lookback_hours} hours): {len(all_closed_incidents)}")
    logging.info(f"ALL ACTIVE TASKS: {len(all_active_tasks)}")
    logging.info(f"ALL ACTIVE INCIDENTS: {len(all_active_incidents)}")

    # Analyze each AUTO ticket - extract order numbers only from AUTO tickets
    duplicate_count = 0
    no_duplicate_count = 0
    no_order_count = 0
    
    print(f"\n🔎 Analyzing {len(auto_closed_tasks)} AUTO tickets for duplicates...")
    print("   (Extracting order numbers and searching for duplicates...)\n")
    logging.info(f"Analyzing {len(auto_closed_tasks)} AUTO tickets for duplicates...")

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
            logging.info(f"[{idx}/{len(auto_closed_tasks)}] Processing {task_no}...")
        order_no = get_order_number_from_task(session, task)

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
                "reference_ticket": "",
                "action": "",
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
                "reference_ticket": "",
                "action": "",
                "status": "NO DUPLICATES",
            })
            continue

        # Found duplicates - print details
        duplicate_count += 1
        print(f"\n🔴 {task_no} | Order: {order_no} | Closed: {closed_at}")
        print(f"   Found {len(duplicates)} duplicate(s):")
        logging.info(f"🔴 {task_no} | Order: {order_no} | Found {len(duplicates)} duplicate(s)")
        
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
                "reference_ticket": "",
                "action": "",
                "status": "DUPLICATE FOUND",
            })

    # Summary
    print("\n" + "=" * 80)
    print("📊 SUMMARY")
    print("=" * 80)
    print(f"Total AUTO tickets closed (Last {lookback_hours} hours): {len(auto_closed_tasks)}")
    print(f"AUTO tickets with duplicates: {duplicate_count}")
    print(f"AUTO tickets without duplicates: {no_duplicate_count}")
    print(f"AUTO tickets without order number: {no_order_count}")
    
    logging.info("=" * 80)
    logging.info("CLOSED TICKETS ANALYSIS SUMMARY")
    logging.info("=" * 80)
    logging.info(f"Total AUTO tickets closed (Last {lookback_hours} hours): {len(auto_closed_tasks)}")
    logging.info(f"AUTO tickets with duplicates: {duplicate_count}")
    logging.info(f"AUTO tickets without duplicates: {no_duplicate_count}")
    logging.info(f"AUTO tickets without order number: {no_order_count}")

    # Export to Excel
    export_excel_closed(OUTPUT_EXCEL_CLOSED, export_rows)
    
    # Insert data into database
    print("\n📊 Inserting data into database...")
    logging.info("Inserting closed tickets analysis data into database...")
    stats = {
        'total_auto_tasks': len(auto_closed_tasks),
        'duplicates_found': duplicate_count,
        'no_duplicates': no_duplicate_count,
        'no_order_found': no_order_count,
        'tickets_closed': 0,
        'tickets_kept_open': 0,
    }
    
    db_success = insert_duplicate_data_to_db('CLOSED_ANALYSIS', export_rows, stats)
    if db_success:
        print("✅ Data successfully inserted into database")
        logging.info("✅ Data successfully inserted into database")
    else:
        print("❌ Failed to insert data into database (check logs)")
        logging.error("❌ Failed to insert data into database")
    
    print("=" * 80)


# =====================================================
# detect_duplicate MAIN
# =====================================================
def detect_duplicate():
    session = create_session()
    export_rows = []

    print("\nAUTO DUPLICATE ANALYZER")
    print("DRY RUN MODE:", DRY_RUN)
    print("=" * 70)
    
    logging.info("=" * 80)
    logging.info("Starting Active Tickets Duplicate Detection")
    logging.info(f"DRY RUN MODE: {DRY_RUN}")
    logging.info("=" * 80)

    auto_user_id = get_sys_id(session, "sys_user", AUTO_USER_NAME)
    group_ids = [get_sys_id(session, "sys_user_group", g) for g in TARGET_ASSIGNMENT_GROUPS]

    if not auto_user_id or not all(group_ids):
        print("Failed to resolve AUTO user or group sys_id")
        logging.error("❌ Failed to resolve AUTO user or group sys_id")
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
    
    logging.info(f"AUTO TASKS FOUND: {len(auto_tasks)}")
    logging.info(f"ACTIVE TASKS SCANNED: {len(active_tasks)}")
    logging.info(f"ACTIVE INCIDENTS SCANNED: {len(active_incidents)}")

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
            logging.info(f"Order {order_no} has {len(tasks)} AUTO tickets - will keep {first_task_no} open")

    # Statistics tracking
    duplicate_count = 0
    no_duplicate_count = 0
    no_order_count = 0
    tickets_closed = 0
    tickets_kept_open = 0

    for task in auto_tasks:
        task_no = normalize_value(task.get("number"))
        sys_id = normalize_value(task.get("sys_id"))
        order_no = get_order_number_from_task(session, task)

        print("\n" + "=" * 70)
        print(f"AUTO TASK   : {task_no}")
        print(f"ORDER ID    : {order_no or 'NOT FOUND'}")
        logging.info(f"Processing AUTO TASK: {task_no} | ORDER: {order_no or 'NOT FOUND'}")

        if not order_no:
            no_order_count += 1
            export_rows.append({
                "auto_task": task_no,
                "auto_closed_by": "",
                "auto_closed_at": "",
                "auto_close_notes": "",
                "auto_config_item": "",
                "auto_prb": "",
                "order_id": "",
                "duplicate_type": "",
                "duplicate_number": "",
                "duplicate_source": "",
                "duplicate_status": "",
                "duplicate_closed_by": "",
                "duplicate_closed_at": "",
                "duplicate_close_notes": "",
                "duplicate_prb": "",
                "reference_ticket": "",
                "action": "ORDER NOT FOUND",
                "status": "ORDER NOT FOUND",
            })
            continue

        duplicates = find_duplicates(order_no, task_no, task_index, incident_index)

        if not duplicates:
            no_duplicate_count += 1
            tickets_kept_open += 1
            print("DUPLICATES  : NONE")
            logging.info(f"{task_no}: No duplicates found")
            export_rows.append({
                "auto_task": task_no,
                "auto_closed_by": "",
                "auto_closed_at": "",
                "auto_close_notes": "",
                "auto_config_item": "",
                "auto_prb": "",
                "order_id": order_no,
                "duplicate_type": "",
                "duplicate_number": "",
                "duplicate_source": "",
                "duplicate_status": "",
                "duplicate_closed_by": "",
                "duplicate_closed_at": "",
                "duplicate_close_notes": "",
                "duplicate_prb": "",
                "reference_ticket": "",
                "action": "NO DUPLICATES",
                "status": "NO DUPLICATES",
            })
            continue

        duplicate_count += 1
        print("DUPLICATES FOUND:")
        logging.info(f"{task_no}: Found {len(duplicates)} duplicates")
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
            tickets_kept_open += 1
            print(f"DECISION    : KEEP OPEN (first AUTO ticket)")
            logging.info(f"{task_no}: KEPT OPEN - first AUTO ticket for this order")
            export_rows.append({
                "auto_task": task_no,
                "auto_closed_by": "",
                "auto_closed_at": "",
                "auto_close_notes": "",
                "auto_config_item": "",
                "auto_prb": "",
                "order_id": order_no,
                "duplicate_type": "",
                "duplicate_number": "",
                "duplicate_source": "",
                "duplicate_status": "",
                "duplicate_closed_by": "",
                "duplicate_closed_at": "",
                "duplicate_close_notes": "",
                "duplicate_prb": "",
                "reference_ticket": "",
                "action": "KEPT OPEN - FIRST AUTO TICKET",
                "status": "KEPT OPEN - FIRST AUTO TICKET",
            })
            continue

        print(f"DECISION    : {reason}")
        print(f"REFERENCE   : {reference_ticket}")
        logging.info(f"{task_no}: DECISION - {reason} | REFERENCE: {reference_ticket}")

        if should_close:
            if DRY_RUN:
                print("ACTION      : DRY RUN - NO CLOSE")
                logging.info(f"{task_no}: DRY RUN - would close as duplicate to {reference_ticket}")
                action = "DRY RUN - NO CLOSE"
                tickets_kept_open += 1
            else:
                close_auto_task(session, sys_id, task_no, reference_ticket)
                logging.info(f"{task_no}: CLOSED AS DUPLICATE TO {reference_ticket}")
                action = f"CLOSED AS DUPLICATE TO {reference_ticket}"
                tickets_closed += 1
        else:
            action = "KEPT OPEN"
            tickets_kept_open += 1
            print(f"ACTION      : KEPT OPEN")
            logging.info(f"{task_no}: KEPT OPEN")

        for duplicate in duplicates:
            export_rows.append({
                "auto_task": task_no,
                "auto_closed_by": "",
                "auto_closed_at": "",
                "auto_close_notes": "",
                "auto_config_item": "",
                "auto_prb": "",
                "order_id": order_no,
                "duplicate_type": duplicate["type"],
                "duplicate_number": duplicate["number"],
                "duplicate_source": duplicate["source"],
                "duplicate_status": "ACTIVE",
                "duplicate_closed_by": "",
                "duplicate_closed_at": "",
                "duplicate_close_notes": "",
                "duplicate_prb": "",
                "reference_ticket": reference_ticket if should_close else "",
                "action": action,
                "status": action,
            })

    export_excel(OUTPUT_EXCEL, export_rows)
    print(f"\nExcel created: {OUTPUT_EXCEL}")
    logging.info(f"Excel created: {OUTPUT_EXCEL}")

    # Summary
    print("\n" + "=" * 70)
    print("📊 SUMMARY")
    print("=" * 70)
    print(f"Total AUTO tasks: {len(auto_tasks)}")
    print(f"AUTO tasks with duplicates: {duplicate_count}")
    print(f"AUTO tasks without duplicates: {no_duplicate_count}")
    print(f"AUTO tasks without order number: {no_order_count}")
    print(f"Tickets closed: {tickets_closed}")
    print(f"Tickets kept open: {tickets_kept_open}")
    
    logging.info("=" * 80)
    logging.info("ACTIVE TICKETS ANALYSIS SUMMARY")
    logging.info("=" * 80)
    logging.info(f"Total AUTO tasks: {len(auto_tasks)}")
    logging.info(f"AUTO tasks with duplicates: {duplicate_count}")
    logging.info(f"AUTO tasks without duplicates: {no_duplicate_count}")
    logging.info(f"AUTO tasks without order number: {no_order_count}")
    logging.info(f"Tickets closed: {tickets_closed}")
    logging.info(f"Tickets kept open: {tickets_kept_open}")

    # Insert data into database
    print("\n📊 Inserting data into database...")
    logging.info("Inserting active tickets analysis data into database...")
    stats = {
        'total_auto_tasks': len(auto_tasks),
        'duplicates_found': duplicate_count,
        'no_duplicates': no_duplicate_count,
        'no_order_found': no_order_count,
        'tickets_closed': tickets_closed,
        'tickets_kept_open': tickets_kept_open,
    }
    
    db_success = insert_duplicate_data_to_db('ACTIVE_DETECTION', export_rows, stats)
    if db_success:
        print("✅ Data successfully inserted into database")
        logging.info("✅ Data successfully inserted into database")
    else:
        print("❌ Failed to insert data into database (check logs)")
        logging.error("❌ Failed to insert data into database")

    print("\nPROCESS COMPLETED")
    logging.info("=" * 80)
    logging.info("PROCESS COMPLETED SUCCESSFULLY")
    logging.info("=" * 80)


if __name__ == "__main__":
    try:
        logging.info("="*80)
        logging.info("ASRI Duplicate Detection Script Started")
        logging.info(f"DRY RUN: {DRY_RUN}")
        logging.info(f"Started at: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        logging.info("="*80)
        
        print("\n" + "="*80)
        print("🚀 ASRI DUPLICATE DETECTION")
        print("="*80)
        print(f"DRY RUN: {DRY_RUN}")
        print(f"Closed Tickets Lookback: {CLOSED_TICKETS_LOOKBACK_HOURS} hours")
        print(f"Started: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        print("="*80)
        
        # Active tickets duplicate detection
        detect_duplicate()
        
        # Analyze recently closed tickets for duplicates
        analyze_closed_duplicates()
        
        logging.info("="*80)
        logging.info("Script execution completed successfully")
        logging.info(f"Completed at: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        logging.info("="*80)
        
        print("\n" + "="*80)
        print("✅ EXECUTION COMPLETED SUCCESSFULLY")
        print(f"Completed: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        print("="*80)
        
    except Exception as e:
        logging.error(f"Script execution failed: {e}")
        logging.error(f"Full traceback: {traceback.format_exc()}")
        print(f"\n❌ Script execution failed: {e}")
        print("Check logs for details")
        sys.exit(1)