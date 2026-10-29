#### TDS_DAILY_BLOBSTORAGE_UPDATE

# CONFIG ______________________________________________________________________________________________________________________________________________________________
# ── IMPORT PACKAGES ────────────────────────────────────────────────────────────────────
import pandas as pd
import numpy as np
import pyodbc
import openpyxl
from openpyxl.styles import Font
from datetime import date, datetime, timedelta
import os
import sys
import traceback
import re
import csv
import io
from azure.storage.blob import BlobServiceClient, ContentSettings
from azure.identity import ClientSecretCredential

import warnings

warnings.filterwarnings('ignore')

import subprocess

data_dir = os.getenv("DATASETS")

sys.path.insert(0, '..\\..\\..\\utils\\4.0')
import utils as u
import utils_SQL as u_sql
import utils_Mailbot as u_mailbot
import utils_sharepoint as u_sharepoint
import utils_BlobStorage as u_blob

# ── SCRIPT SETTINGS ────────────────────────────────────────────────────────────────────
branch = subprocess.check_output(["git", "rev-parse", "--abbrev-ref", "HEAD"], universal_newlines=True).strip()
print(branch)

if branch == "DEV":
    path_bcc_list = data_dir + "\\MASTER DATA\\MAILING_LIST\\" + 'DATA_DistributionList_MS.txt'
    branch_prefix = "dev_"

if branch == "PROD":
    path_bcc_list = data_dir + "\\MASTER DATA\\MAILING_LIST\\" + 'DATA_DistributionList.txt'
    branch_prefix = ""

py_name = 'TDS_BLOB_SYNC.py'
project = 'TDS_MANAGEMENT_PORTAL'

_, ASANA_TOKEN = u.get_from_keyvault("ETL-ASANA")
ASANA_CUSTOM_FIELDS = {
    "1211933980664270": "1215829056372737",
    "1208329878525308": "1208773744950348"
}
ASANA_PROJECT = "1212327141692815"

# ── FOLDER -> CONTAINER CONFIG ─────────────────────────────────────────────────────────
#### Sharepoint/azure blob
sharepoint_site = 'christeyns.sharepoint.com:/sites/CorporateMarketing:'


# "allowed_subfolders" is optional - omit it (or leave as None) to sync
# every subfolder for that department. Set it to a list of subfolder names
# (just the last path segment, e.g. "1_EN-corp" - not the full folder path,
# and not the language code parsed from the filename) to restrict that
# department to only files found in those specific subfolders.
FOLDER_CONFIG = [

    {
        "sharepoint_lib": "Professional Hygiene",
        "folder": "06. TDS",
        "department": "PH",
        "allowed_subfolders": ['ES'],
    },
]

#### SQL06
server = 'SV-CHBE-SQL06'
database = 'Chr_Masterdata'
TRACKING_TABLE = "[Chr_Masterdata].[pim].[TDS_V2]"
SEGMENTATION_TABLE = "[Chr_Masterdata].[pim].[SEGMENTATION]"

# Real columns (TDS PIM database): DEPARTMENT, ITEM_MASTER_DESCRIPTION, LANGUAGE_CODE,
# SHAREPOINT_FILE_NAME, BLOB_URL, CREATION_DATE, LAST_DATE_MODIFIED, CURRENT_VERSION
# - primary key (ITEM_MASTER_DESCRIPTION, LANGUAGE_CODE).
# CREATION_DATE and LAST_DATE_MODIFIED are SharePoint's own file timestamps
# (not this script's run time) - they reflect the current published file.


# ── FILENAME CONVENTION ────────────────────────────────────────────────────────────────
# <ProductName>_TDS <Department>_<Language>_<YYYYMM>v<Revision>.<ext>
# e.g. MIDA ADD 411 PH_TDS FH_BA_202606v1.pdf
STRICT_PATTERN = re.compile(
    r"^(?P<product>.+)_TDS (?P<department>[A-Z]{2,4})_(?P<language>[A-Za-z]{2}(?:-[A-Za-z]+)?)_"
    r"(?P<version>\d{6}v\d+)\.(?P<ext>pdf|docx)$"
)

# Tolerant of whitespace/underscore noise around the fixed tokens, so common
# formatting mistakes can be auto-corrected. First draft - tighten/loosen
# once we've seen real bad filenames from SharePoint.
LOOSE_PATTERN = re.compile(
    r"^(?P<product>.+?)[_\s]+TDS[_\s]+(?P<department>[A-Za-z]{2,4})[_\s]+"
    r"(?P<language>[A-Za-z]{2}(?:-[A-Za-z]+)?)[_\s]+(?P<version_date>\d{6})[_\s]*[vV][_\s]*(?P<version_rev>\d+)"
    r"\.(?P<ext>pdf|docx|PDF|DOCX)$"
)


def parse_filename(filename):
    m = STRICT_PATTERN.match(filename)
    if not m:
        return None
    return {
        "product": m.group("product"),
        "department": m.group("department").upper(),
        "language": m.group("language").upper(),
        "version": m.group("version"),
        "ext": m.group("ext").lower(),
    }


def try_fix_filename(filename):
    m = LOOSE_PATTERN.match(filename)
    if not m:
        return None
    product = m.group("product").strip()
    department = m.group("department").upper()
    language = m.group("language").upper()
    version_date = m.group("version_date")
    version_rev = int(m.group("version_rev"))
    ext = m.group("ext").lower()
    return f"{product}_TDS {department}_{language}_{version_date}v{version_rev}.{ext}"


def version_str_to_sort_key(version_str):
    """Version looks like '202605v1' - sort by (yyyymm, revision) as ints so
    v10 correctly sorts after v9, and dates compare chronologically."""
    m = re.match(r"^(\d{6})v(\d+)$", version_str)
    if not m:
        raise ValueError(f"Unrecognized version string: {version_str}")
    return (int(m.group(1)), int(m.group(2)))


def stable_blob_name(parsed, item_master_code, sharepoint_lib):
    """Version-free name so the blob URL never changes across republishes.
    Prefixed with the SharePoint library name, then the language code, so
    it lands in that department's virtual subfolder, split further by
    language, within the shared container."""
    return f"{sharepoint_lib}/{parsed['language']}/{item_master_code}_{parsed['product']}_TDS {parsed['department']}_{parsed['language']}.{parsed['ext']}"



def parse_graph_datetime(value):
    """Microsoft Graph returns timestamps like '2026-06-01T12:34:56Z'.
    Stripped back to a naive datetime (still UTC) because SQL Server's
    DATETIME2 columns are naive too - comparing an aware datetime against
    a naive one raises TypeError, so both sides need to match."""
    return datetime.fromisoformat(value.replace("Z", "+00:00")).replace(tzinfo=None)


def sql_escape(value):
    """Defensive quoting for values interpolated into SQL text built as a
    plain string. If utils_SQL exposes a parameterized query function,
    prefer that instead of string interpolation - swap this out then."""
    return str(value).replace("'", "''")


def get_item_master_code(server, database, item_master_description):
    query = f"""
        SELECT MASTER_ITEM_CODE
        FROM [Chr_Masterdata].[pim].[SEGMENTATION]
        WHERE MASTER_ITEM_DESCRIPTION = '{sql_escape(item_master_description)}'
    """
    df = u_sql.SQL_Query(server, database, query)
    if df is None or df.empty:
        return None
    return df.iloc[0]["MASTER_ITEM_CODE"]


# ── SQL06 UPDATE PIM TABLE ───────────────────────────────────────────────────────────────────────
def get_tracked_row(server, database, item_master_description, language_code):
    query = f"""
        SELECT DEPARTMENT, ITEM_MASTER_DESCRIPTION, LANGUAGE_CODE, SHAREPOINT_FILE_NAME,
               BLOB_URL, CREATION_DATE, LAST_DATE_MODIFIED, CURRENT_VERSION
        FROM {TRACKING_TABLE}
        WHERE ITEM_MASTER_DESCRIPTION = '{sql_escape(item_master_description)}'
          AND LANGUAGE_CODE = '{sql_escape(language_code)}'
    """
    df = u_sql.SQL_Query(server, database, query)
    if df is None or df.empty:
        return None
    return df.iloc[0].to_dict()


TRACKING_TABLE_NAME = "TDS_V2"
TRACKING_TABLE_SCHEMA = "pim"
TRACKING_TABLE_ID_COLUMN = "TDS_KEY"


def upsert_tracked_row(server, database, record):
    """SQL_Query can't do writes (it's a pandas.read_sql wrapper, breaks on
    statements with no result set). SQL_UploadCommit's SYNC mode does a real
    MERGE (update if matched, insert if not) in one call. It matches on a
    single id_column, so TDS_KEY is a plain (non-computed) column we
    populate ourselves here - product+language combined, since neither
    alone uniquely identifies a row."""
    tds_key = f"{record['item_master_description']}||{record['language_code']}"
    df = pd.DataFrame([{
        "DEPARTMENT": record["department"],
        "ITEM_MASTER_DESCRIPTION": record["item_master_description"],
        "LANGUAGE_CODE": record["language_code"],
        "SHAREPOINT_FILE_NAME": record["sharepoint_file_name"],
        "BLOB_URL": record["blob_url"],
        "CREATION_DATE": record["creation_date"],
        "LAST_DATE_MODIFIED": record["last_date_modified"],
        "CURRENT_VERSION": record["current_version"],
        TRACKING_TABLE_ID_COLUMN: tds_key,
    }])
    u_sql.SQL_UploadCommit(
        server, database, TRACKING_TABLE_NAME, "SYNC", df,
        schema=TRACKING_TABLE_SCHEMA, id_column=TRACKING_TABLE_ID_COLUMN,
    )


# ── DAILY RUN LOG ───────────────────────────────────────────────────────────────────────
# One line per file that was actually adapted (uploaded) or hit a problem
# this run - unchanged/up-to-date files are not logged. Never overwritten -
# each run appends, so this grows into a full history.
RUN_LOG_FILE = data_dir + "\\MASTER DATA\\MARKETING_PROJECTS\\TDS-MANAGEMENT-PORTAL\\tds_blob_sync_log.csv"
RUN_LOG_COLUMNS = [
    "run_date", "department", "product", "language", "version",
    "status", "reason", "sharepoint_filename",
]









def log_result(department, product, language, version, status, reason, sharepoint_filename):
    file_exists = os.path.isfile(RUN_LOG_FILE)
    with open(RUN_LOG_FILE, "a", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        if not file_exists:
            writer.writerow(RUN_LOG_COLUMNS)
        writer.writerow([
            date.today().isoformat(), department, product, language, version,
            status, reason, sharepoint_filename,
        ])


# ── PER-DIVISION URL OVERVIEW ─────────────────────────────────────────────────────────────
# One Excel per division, saved into that division's own SharePoint TDS
# folder, rebuilt from scratch every run so it always reflects exactly
# what's currently live - not a history, just today's snapshot.
URL_OVERVIEW_FILENAME = "TDS_URL_Overview.xlsx"
URL_OVERVIEW_COLUMNS = ["ITEM_MASTER_DESCRIPTION", "LANGUAGE_CODE", "CURRENT_VERSION", "BLOB_URL", "LAST_DATE_MODIFIED"]

# JOB ______________________________________________________________________________________________________________________________________________________________
try:
    all_needs_attention = []
    for entry in FOLDER_CONFIG:
        sharepoint_lib = entry["sharepoint_lib"]
        folder = entry["folder"]
        expected_department = entry["department"]
        allowed_subfolders = entry.get("allowed_subfolders")
        allowed_subfolders_upper = {s.upper() for s in allowed_subfolders} if allowed_subfolders else None
        needs_attention = []
        print(f"Scanning sharepoint library {sharepoint_lib} -> {folder} (department={expected_department}, subfolders={allowed_subfolders or 'all'})")

        files = u_sharepoint.select_sharepoint_files_recursively(sharepoint_site, sharepoint_lib, folder)

        for f in files:
            file_folder = f["folder"]
            filename = f["name"]

            if allowed_subfolders_upper is not None:
                subfolder_name = file_folder.rsplit("/", 1)[-1]
                if subfolder_name.upper() not in allowed_subfolders_upper:
                    # Not logged: this is routine, expected to fire every run
                    # for every file outside this department's configured
                    # subfolder(s) - not a problem needing attention.
                    continue

            created_utc = parse_graph_datetime(f["created_utc"])
            modified_utc = parse_graph_datetime(f["modified_utc"])

            parsed = parse_filename(filename)

            print(filename)
            print(parsed)

            if parsed is None:
                fixed_name = try_fix_filename(filename)
                if fixed_name is None:
                    print(f"Cannot parse or fix filename, skipping: {file_folder}/{filename}")
                    needs_attention.append(f"{file_folder}/{filename}: cannot parse or fix filename")
                    continue
                print(f"Renaming {filename} -> {fixed_name}")
                u_sharepoint.rename_file(file_folder, filename, fixed_name)  # TODO: confirm real signature
                filename = fixed_name
                parsed = parse_filename(filename)

            tracked = get_tracked_row(server, database, parsed["product"], parsed["language"])
            new_key = version_str_to_sort_key(parsed["version"])

            if tracked is None:
                reason = "new"
            else:
                tracked_key = version_str_to_sort_key(tracked["CURRENT_VERSION"])
                if new_key > tracked_key:
                    reason = "version bump"
                elif new_key == tracked_key and modified_utc > tracked["LAST_DATE_MODIFIED"]:
                    reason = "same version, file modified on SharePoint without version bump"
                elif new_key < tracked_key:
                    reason = f"older version than tracked ({tracked['CURRENT_VERSION']})"
                    print(f"Found {reason} for {parsed['product']}/{parsed['language']}, skipping")
                    log_result(parsed["department"], parsed["product"], parsed["language"], parsed["version"],
                               "SKIPPED", reason, filename)
                    needs_attention.append(f"{file_folder}/{filename}: {reason}")
                    continue
                else:
                    # Not logged: this fires for every unchanged file, every run, and
                    # would dwarf the log with rows for files nothing happened to.
                    continue

            item_master_code = get_item_master_code(server, database, parsed["product"])
            if item_master_code is None:
                skip_reason = f"ITEM_MASTER_DESCRIPTION '{parsed['product']}' not found in {SEGMENTATION_TABLE}"
                print(f"{skip_reason}, skipping - needs attention: {file_folder}/{filename}")
                log_result(parsed["department"], parsed["product"], parsed["language"], parsed["version"], "SKIPPED",
                           skip_reason, filename)
                needs_attention.append(f"{file_folder}/{filename}: {skip_reason}")
                continue

            print(f"Syncing {filename} ({reason})")

            content = u_sharepoint.from_sharepoint_to_bytes(sharepoint_site, sharepoint_lib, file_folder, filename)
            blob_name = stable_blob_name(parsed, item_master_code, sharepoint_lib)
            client_id, secret = u.get_from_keyvault("bs-constr--stdatadocumentsprdweu001")
            container_client = u_blob.get_container_client_connection_string(secret, 'technicaldatasheets')
            blob_url = u_blob.upload_blob(container_client, content, blob_name, overwrite=True)


            record = {
                "item_master_description": parsed["product"],
                "language_code": parsed["language"],
                "department": parsed["department"],
                "sharepoint_file_name": filename,
                "current_version": parsed["version"],
                "blob_url": blob_url,
                "creation_date": created_utc,
                "last_date_modified": modified_utc,
            }

            upsert_tracked_row(server, database, record)

            log_result(parsed["department"], parsed["product"], parsed["language"], parsed["version"],
                       "UPLOADED", reason, filename)

        all_needs_attention.extend(needs_attention)

        query = f"""
                SELECT {', '.join(URL_OVERVIEW_COLUMNS)}
                FROM {TRACKING_TABLE}
                WHERE DEPARTMENT = '{expected_department}'
                ORDER BY ITEM_MASTER_DESCRIPTION, LANGUAGE_CODE
            """
        df = u_sql.SQL_Query(server, database, query)
        if df is None or df.empty:
            rows = []
        else:
            rows = df.to_dict(orient="records")

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "TDS URL Overview"

        ws.append(URL_OVERVIEW_COLUMNS)
        for cell in ws[1]:
            cell.font = Font(bold=True)

        for row in rows:
            ws.append([row[col] for col in URL_OVERVIEW_COLUMNS])

        buffer = io.BytesIO()
        wb.save(buffer)
        content = buffer.getvalue()
        response = u_sharepoint.file_to_sharepoint(sharepoint_site, sharepoint_lib, folder, URL_OVERVIEW_FILENAME,content)
        print(
            f"Published URL overview for {expected_department} -> {sharepoint_lib}/{folder}/{URL_OVERVIEW_FILENAME} ({len(rows)} rows)")

    # Alert email - only sent when something was skipped and needs a human
    # look. New/updated syncs are routine and already fully visible in
    # RUN_LOG_FILE, so they don't need their own email on top of that.
    if all_needs_attention:
        subject = f"NEEDS ATTENTION - {py_name}: {len(all_needs_attention)} TDS file(s) skipped"
        body = (
            f"The following {len(all_needs_attention)} TDS file(s) were skipped - NOT synced to blob "
            "storage - and need a manual look (unparseable filename, an older version than what's "
            f"already live, or an ITEM_MASTER_DESCRIPTION not found in {SEGMENTATION_TABLE}). "
            f"See {RUN_LOG_FILE} for the full daily history.\n\n"
            + "\n".join(f"- {item}" for item in all_needs_attention)
        )

        # TODO: asana_project_mail is referenced here (and in the existing error
        # handler below) but is never actually defined anywhere in this script -
        # this will NameError as soon as either path is hit. Needs a real
        # recipient (e.g. a distribution list) assigned in the Config section.
        mail_bcc_list = [line.strip() for line in open(path_bcc_list)]
        u_mailbot.send_mail(subject, body, "F", mail_to_list=[], mail_bcc_list=mail_bcc_list,
                            mail_send_type="G")

    u.update_success_log_line_xlsx(project, py_name, "DAILY")

except Exception as e:
    exc_type, exc_obj, exc_tb = sys.exc_info()
    fname = os.path.split(exc_tb.tb_frame.f_code.co_filename)[1]
    subject = "Error - " + py_name
    # traceback.format_exc() walks all the way down to where the exception
    # was actually raised, not just the outermost frame - exc_tb.tb_lineno
    # only ever points at the top-level try block's line, which is
    # misleading once errors happen inside nested function calls.
    body = '''An error has occured in the ''' + str(fname) + ''' script:
    		Line: ''' + str(exc_tb.tb_lineno) + '''.
    		Error: ''' + str(e) + '''.

Full traceback:
''' + traceback.format_exc()
    print(body)

    if branch.startswith("PROD"):
        u.update_fail_log_line_xlsx(project, py_name, e, exc_tb.tb_lineno)

        path_bcc_list = data_dir + "\MASTER DATA\MAILING_LIST\\" + bcc_list
        mail_bcc_list = [line.strip() for line in open(path_bcc_list)]
        u_mailbot.send_mail(subject, body, "F", mail_to_list=[], mail_bcc_list=mail_bcc_list,
                            mail_send_type="G")
        u.create_asana_task(
            project_id=ASANA_PROJECT,
            name=subject,
            notes=body,
            custom_fields=ASANA_CUSTOM_FIELDS,
            asana_token=ASANA_TOKEN
        )
