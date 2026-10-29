# This is the MAIN application file For the TDS_GENERATION
# The app contains the following components:
# - Christeyns-landing-page
# - Christeyns-Base

### IMPORT PACKAGES
from flask import Flask, render_template, request, send_from_directory, url_for, Response, session
from jinja2 import ChoiceLoader, FileSystemLoader
import pandas as pd
import sys
import os.path
import subprocess
import traceback
import warnings
from openpyxl import load_workbook, Workbook

warnings.filterwarnings('ignore')
warnings.simplefilter(action="ignore")

sys.path.insert(0, 'Library')
import helper_functions_TDS_GENERATION_PROTOTYPE as f_generate_prototype
import helper_functions_TDS_TRANSLATE_DATABASE as f_translate_database
import helper_functions_TDS_SYNC_DATABASE as f_sync_database
import helper_functions_TDS_GENERATION_FINAL as f_generate_final

#### DEFINE FIXED PATHS
data_dir = os.getenv("DATASETS")
base_local_path = data_dir + r'\MASTER DATA\MARKETING_PROJECTS\TDS-MANAGEMENT-PORTAL\{department}'
path_sharepoint_file_MAIN = r'db_products_{department}.xlsx'
path_sharepoint_file_TRANSLATION = r'A_db_products_{department}_translation_check.xlsx'

### SET UP APP
basedir = os.path.abspath(os.path.dirname(__file__))  # define path
local_templates = os.path.join(os.path.dirname(__file__), "templates")
shared_base = os.path.join("..", "..", "..", "CHR-UTILS", "FLASK-COMPONENTS", "FLASK-BASE")
shared_landing_page = os.path.join("..", "..", "..", "CHR-UTILS", "FLASK-COMPONENTS", "FLASK-LANDING-PAGE")
shared_table = os.path.join("..", "..", "..", "CHR-UTILS", "FLASK-COMPONENTS", "FLASK-TABLE_MS")
shared_tablefilter = os.path.join("..", "..", "..", "CHR-UTILS", "FLASK-COMPONENTS", "FLASK-TABLE-FILTER_MS")
shared_buttons = os.path.join("..", "..", "..", "CHR-UTILS", "FLASK-COMPONENTS", "FLASK-BUTTONS_MS")
shared_spinner = os.path.join("..", "..", "..", "CHR-UTILS", "FLASK-COMPONENTS", "FLASK-SPINNER")
shared_success_page = os.path.join("..", "..", "..", "CHR-UTILS", "FLASK-COMPONENTS", "FLASK-SUCCESS")
shared_simple_selector = os.path.join("..", "..", "..", "CHR-UTILS", "FLASK-COMPONENTS", "FLASK-SIMPLE-SELECTOR")

app = Flask(__name__, static_folder="static")
app.secret_key = os.urandom(24)

### TELL FLASK TO CHECK FOR TEMPLATES ON ALL THOSE LOCATIONS
app.jinja_loader = ChoiceLoader([
    FileSystemLoader(local_templates),
    FileSystemLoader(shared_base),
    FileSystemLoader(shared_landing_page),
    FileSystemLoader(shared_table),
    FileSystemLoader(shared_tablefilter),
    FileSystemLoader(shared_success_page),
    FileSystemLoader(shared_buttons),
    FileSystemLoader(shared_spinner),
    FileSystemLoader(shared_simple_selector)
])

#### -----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
#### DEFINE BRANCH
branch = subprocess.check_output(["git", "rev-parse", "--abbrev-ref", "HEAD"], universal_newlines=True).strip()
print(branch)

#### BRANCH SETUP + DEPARTMENT CONFIGS	
if branch == "DEV":
    CHR_UTILS_PATH = os.path.abspath(r"..\..\..\CHR-UTILS")
    sharepoint_lib = "Documents"
    CONFIG = {
        "default": {
            "sharepoint_site_main": "christeyns.sharepoint.com:/sites/TDSCREATION",
            "sharepoint_site_translation": "christeyns.sharepoint.com:/sites/TDSCREATION",
            "path_sharepoint_folder_main": r"General/{department}/{portal} {department}",
            "path_sharepoint_folder_images": r"General/{department}/IMAGES_picto-graph-logo",
            "sheet_name_en_corp": 'EN-corp',
            "sheet_name_headers": 'IV reps-addresses-sections (B)',
            "info_pages": ["I structure-process-templates", "II status overview", "III picto-logo (B)",
                           "IV reps-addresses-sections (B)", "V feedback status STEP 1", "attention points",
                           "tabel templates", "Blad2", "memcare"],
            "columns_to_translate": ["I", "J", "K", "M", "P", "R", "T", "V", "X", "Y", "Z", "AB", "AC", "AD"],
            "password": '130685'
        }
    }

elif branch == "PROD":
    CHR_UTILS_PATH = os.path.abspath(r"..\..\..\CHR-UTILS")
    sharepoint_lib = "Documents"
    CONFIG = {
        "departments": {
            "FOOD HYGIENE": {
                "sharepoint_site_main": "christeyns.sharepoint.com:/sites/CorporateFoodHygiene-TDS",
                "sharepoint_site_translation": "christeyns.sharepoint.com:/sites/TDSCorporateFoodHygiene-countrychecks",
                "path_sharepoint_folder_main": "General/{portal} FOOD",
                "path_sharepoint_folder_images": "General/IMAGES_picto-graph-logo",
                "sheet_name_en_corp": 'EN-corp',
                "sheet_name_headers": 'IV reps-addresses-sections (B)',
                "info_pages": ["I structure-process-templates", "III picto-logo (B)", "IV reps-addresses-sections (B)",
                               "V feedback status STEP 1", "attention points", "tabel templates", "Blad2", "memcare"],
                "columns_to_translate": ["I", "J", "K", "M", "P", "R", "T", "V", "X", "Y", "Z", "AB", "AC", "AD"],
                "password": '130685'
            },
            "FOOD HYGIENE AGRI": {
                "sharepoint_site_main": "christeyns.sharepoint.com:/sites/CorporateFoodHygiene-TDS",
                "sharepoint_site_translation": "christeyns.sharepoint.com:/sites/TDSCorporateFoodHygiene-countrychecks",
                "path_sharepoint_folder_main": "General/{portal} AGRI",
                "path_sharepoint_folder_images": "General/IMAGES_picto-graph-logo",
                "sheet_name_en_corp": 'EN-corp',
                "sheet_name_headers": 'IV reps-addresses-sections (B)',
                "info_pages": ["I structure-process-templates", "III picto-logo (B)", "IV reps-addresses-sections (B)",
                               "attention points", "tabel templates"],
                "columns_to_translate": ["I", "J", "K", "M", "P", "R", "T", "V", "X", "Y", "Z", "AB", "AC", "AD"],
                "password": '020887'
            },
            "TEXTILE CARE": {
                "sharepoint_site_main": "christeyns.sharepoint.com:/sites/CorporateTextileCare-TDS",
                "sharepoint_site_translation": "christeyns.sharepoint.com:/sites/TDSCorporatetextile-countrychecks",
                "path_sharepoint_folder_images": "TDS_TEXTILE/General/IMAGES_picto-graph-logo",
            },
        }
    }

sys.path.insert(0, CHR_UTILS_PATH)
sys.modules.pop("utils_sharepoint", None)
sys.modules.pop("utils", None)
import utils as u
import utils_sharepoint as usharepoint
from data_types import DataType, HtmlInput, Operator


def sharepoint_config(department, portal):
    dep_config = None
    if branch == "DEV":
        dep_config = CONFIG["default"]
    elif branch == "PROD":
        dep_config = CONFIG["departments"].get(department.upper())
    if not dep_config:
        abort(404, f"No config found for department: {department}")

    sharepoint_site_main = dep_config["sharepoint_site_main"]
    sharepoint_site_translation = dep_config["sharepoint_site_translation"]
    path_sharepoint_folder_main = dep_config["path_sharepoint_folder_main"].format(department=department, portal=portal)
    path_sharepoint_folder_images = dep_config["path_sharepoint_folder_images"].format(department=department)
    sheet_name_en_corp = dep_config["sheet_name_en_corp"]
    sheet_name_headers = dep_config["sheet_name_headers"]
    info_pages = dep_config["info_pages"]
    columns_to_translate = dep_config["columns_to_translate"]
    password = dep_config["password"]
    return (sharepoint_site_main, sharepoint_site_translation, path_sharepoint_folder_main,
            path_sharepoint_folder_images, path_sharepoint_file_MAIN, path_sharepoint_file_TRANSLATION,
            sheet_name_en_corp, sheet_name_headers, info_pages, columns_to_translate, password)


def server_config(department):
    return (base_local_path)


#### -----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------


#### NEEDED TO USE TABLE RESOURCES IN LIBRARY
BASE_UTILS_PATH = os.path.abspath(os.path.join(os.path.dirname(__file__), '../../../CHR-UTILS/FLASK-COMPONENTS'))


@app.route('/utils_static/<path:filename>')
def utils_static(filename):
    return send_from_directory(BASE_UTILS_PATH, filename)


### TEST ROUTE -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
@app.route('/')
def home():
    return "Hello, Flask! TEST TDS MANAGEMENT PORTAL"


### LANDING PAGE-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
@app.route('/<department>/<portal>')
def landing(department, portal):
    print(portal)
    print(department)
    base_local_path = server_config(department)
    base_local_path = base_local_path.format(department=department)
    # Configure portal type (TDS or PIS)
    portal_type = None
    if portal.upper() == "TDS PORTAL":
        portal_type = "TDS"
    elif portal.upper() == "PIS PORTAL":
        portal_type = "PIS"
    else:
        return "Invalid portal", 404
    session['portal'] = portal
    # Dynamic endpoints for TDS/PIS
    actions = [
        {
            "type": "button",
            "label": "Sync Databases",
            "url": url_for('sync_databases', department=department)
        },
        {
            "type": "button",
            "label": "Translate Database",
            "url": url_for('translate_database', department=department)
        },
        {
            "type": "dropdown",
            "id": f"generate{portal_type}",
            "label": f"Generate {portal_type}",
            "items": [
                {"label": "Generate Prototypes (WaterMark)",
                 "url": url_for('generate_prototype_tds', department=department)},
                {"label": "Generate Final Versions", "url": url_for('generate_final_tds', department=department)}
            ]
        },
        {
            "type": "button",
            "label": "Status Overview",
            "url": url_for('status_overview', department=department)
        },
    ]
    # config
    landing_page_config = {"logo": True, "actions": actions}

    # !!!!!! Generate status csv when not yet available !!!!!!!!!
    # Path to status csv file
    csv_file = "tds_generation_status.csv"
    csv_path = base_local_path + "/" + csv_file

    ### CONFIG SHAREPOINT
    sharepoint_site_main, sharepoint_site_translation, path_sharepoint_folder_main, path_sharepoint_folder_images, path_sharepoint_file_MAIN, path_sharepoint_file_TRANSLATION, sheet_name_en_corp, sheet_name_headers, info_pages, columns_to_translate, password = sharepoint_config(
        department, portal_type)
    path_sharepoint_file_MAIN = path_sharepoint_file_MAIN.format(department=department)
    path_sharepoint_file_TRANSLATION = path_sharepoint_file_TRANSLATION.format(department=department)
    ### GET SHAREPOINT MAIN EXCEL
    file_bytes = usharepoint.from_sharepoint_to_bytes(sharepoint_site_main, sharepoint_lib, path_sharepoint_folder_main,
                                                      path_sharepoint_file_MAIN)
    xls = pd.ExcelFile(file_bytes)
    sheet_names = xls.sheet_names
    sheet_names = [s for s in sheet_names if s not in info_pages]
    ### GET SHAREPOINT A EXCEL
    file_bytes_a = usharepoint.from_sharepoint_to_bytes(sharepoint_site_translation, sharepoint_lib,
                                                        path_sharepoint_folder_main, path_sharepoint_file_TRANSLATION)
    xls_a = pd.ExcelFile(file_bytes_a)

    ### GET ALL LANGUAGES
    df_headers = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,
                                             sheet_name=sheet_name_headers).astype(str)
    languages = (df_headers[df_headers["B_translation_status"] == "OK"]["B_Language_country"].dropna().astype(
        str).unique().tolist())

    ### CREATE STATUS DATAFRAME (if not yet exist)
    df = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,
                                     sheet_name=sheet_name_en_corp).astype(str)
    df = df[["A_Product_Name", "A_SEQUENCE", "A_Status"]].copy()
    df = df.rename(columns={"A_SEQUENCE": "Batch", "A_Product_Name": "Product", "A_Status": sheet_name_en_corp})

    for lang in languages:
        if lang == sheet_name_en_corp:
            continue
        elif lang in sheet_names:
            df_main = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None, sheet_name=lang).astype(
                str)
            df_main = df_main[["A_Product_Name", "A_Status"]].copy()
            df_a = u.from_bytes_to_dataframe_2(file_bytes_a, skiprows=1, header=0, dtype=None, sheet_name=lang).astype(
                str)
            df_a = df_a[["A_Product_Name", "A_Status"]].copy()
            combined = df_main.merge(df_a, how="left", on="A_Product_Name", suffixes=("_main", "_a"))
            combined["A_Status"] = combined["A_Status_main"].where(combined["A_Status_main"] == combined["A_Status_a"],
                                                                   combined["A_Status_a"] + " (a file)")
            combined = combined[["A_Product_Name", "A_Status"]].copy()
            combined = combined.rename(columns={"A_Product_Name": "Product", "A_Status": lang})
            df = df.merge(combined, how="left", on="Product")
        else:
            df[lang] = ""

    df["en_corp_status_num"] = (df[sheet_name_en_corp].str.extract(r"(\d+)", expand=False).astype(float))
    columns = df.columns
    for col in columns:
        empty_mask = df[col].isna() | (df[col] == "")
        df.loc[empty_mask & (df["en_corp_status_num"] <= 3), col] = "not yet in database"
        df.loc[empty_mask & (df["en_corp_status_num"] >= 4), col] = "4-ready to translate"
    df.drop(columns="en_corp_status_num", inplace=True)
    df.drop_duplicates(inplace=True)
    df.to_csv(csv_path, index=False, encoding="utf-8-sig")

    return render_template(
        "HOME.html",
        title=f"{portal_type} Management Portal",
        subtitle="Choose an action below:",
        landing_page_config=landing_page_config
    )


### SYNC DATABASES-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
@app.route('/<department>/sync_databases')
def sync_databases(department):
    portal_type = session.get("portal", "")[:3]
    portal = session.get("portal")
    failed_language = None
    finished_languages = []
    error_message = ""
    try:
        ### CONFIG SHAREPOINT
        sharepoint_site_main, sharepoint_site_translation, path_sharepoint_folder_main, path_sharepoint_folder_images, path_sharepoint_file_MAIN, path_sharepoint_file_TRANSLATION, sheet_name_en_corp, sheet_name_headers, info_pages, columns_to_translate, password = sharepoint_config(
            department, portal_type)
        sharepoint_main = sharepoint_site_main.rsplit("/", 1)[-1]
        sharepoint_a = sharepoint_site_translation.rsplit("/", 1)[-1]
        path_sharepoint_file_MAIN = path_sharepoint_file_MAIN.format(department=department)
        path_sharepoint_file_TRANSLATION = path_sharepoint_file_TRANSLATION.format(department=department)
        # Get source and target worksheets
        file_stream_source = usharepoint.connect_to_sharepoint_file_in_memory(sharepoint_site_translation,
                                                                              sharepoint_lib,
                                                                              path_sharepoint_folder_main,
                                                                              path_sharepoint_file_TRANSLATION)
        source_wb = load_workbook(file_stream_source)

        for sheet_name in source_wb.sheetnames:
            file_stream_target = usharepoint.connect_to_sharepoint_file_in_memory(sharepoint_site_main, sharepoint_lib,
                                                                                  path_sharepoint_folder_main,
                                                                                  path_sharepoint_file_MAIN)
            target_wb = load_workbook(file_stream_target)
            if sheet_name in info_pages:
                continue
            if sheet_name == sheet_name_en_corp:
                continue
            else:
                print('\nSTART SYNC: ', sheet_name)
                source_ws = source_wb[sheet_name]
                target_ws = target_wb[sheet_name]
                file_stream_source.seek(0)
                source_df = pd.read_excel(file_stream_source, sheet_name=sheet_name, header=1)

                # Find rows to sync
                syncable_products = source_df[source_df["A_Status"] == "6-ok"]
                if syncable_products.empty:
                    print(f"No products to sync for sheet: {sheet_name}. Skipping.")
                    continue

                syncable_products = syncable_products["A_Product_Name"].tolist()
                sync_dict = f_sync_database.rows_to_sync(source_ws, target_ws, syncable_products)
                print('Products to sync: ', list(sync_dict.keys()))

                # sync one language
                updated_file_stream_source, updated_file_stream_target = f_sync_database.sync_database(source_wb,
                                                                                                       source_ws,
                                                                                                       target_wb,
                                                                                                       target_ws,
                                                                                                       sync_dict,
                                                                                                       password)
                usharepoint.file_to_sharepoint(sharepoint_site_translation, sharepoint_lib, path_sharepoint_folder_main,
                                               path_sharepoint_file_TRANSLATION, updated_file_stream_source)
                usharepoint.file_to_sharepoint(sharepoint_site_main, sharepoint_lib, path_sharepoint_folder_main,
                                               path_sharepoint_file_MAIN, updated_file_stream_target)
                print('language synced')

                finished_languages.append(sheet_name)
                print("✓ Finished:", sheet_name)

        header_config = {"block_header": "SYNCHRONIZE DATABASE", "header_back": True, "header_home": True,
                         "url": url_for('landing', department=department, portal=portal)}
        return render_template("SYNC_DATABASE_SYNCED.html", header_config=header_config, department=department,
                               portal=portal, portal_type=portal_type, sharepoint_main=sharepoint_main,
                               sharepoint_a=sharepoint_a, path_sharepoint_file_MAIN=path_sharepoint_file_MAIN,
                               path_sharepoint_file_TRANSLATION=path_sharepoint_file_TRANSLATION)

    ### ON A FAILURE
    except f_sync_database.SyncError as e:
        traceback.print_exc()
        error_message = traceback.format_exc()
        failed_language = sheet_name
    except Exception as e:
        tb = traceback.format_exc()
        error_message = tb
        failed_language = sheet_name

    # Decide the user-friendly explanation
    if "423 Client Error: Locked" in error_message:
        explanation = "The file you're trying to overwrite is currently open or locked in SharePoint. \n Please ensure the file is closed in all browser tabs or applications, then try again."
    else:
        explanation = "An unexpected error occurred while translating the database."

    # Generate HTML error response
    if failed_language:
        html = f"""
			<strong>{explanation}</strong><br><br>
			<b>Failed Language:</b> {failed_language or 'Unknown'}<br>
			<b>Finished Languages:</b><br>{finished_languages}<br>
			<b>Error Detail:</b><br><pre>{error_message}</pre>"""
    else:
        html = f"""
			<strong>{explanation}</strong><br><br>
			<b>Error Detail:</b><br><pre>{error_message}</pre>"""

    header_config = {"block_header": "SYNCHRONIZING DATABASE", "header_back": True, "header_home": True,
                     "url": url_for('landing', department=department, portal=portal)}
    return render_template("ERROR.html", header_config=header_config, message=html, department=department,
                           portal=portal)


# ~ @app.route('/<department>/sync_databases')
# ~ def sync_databases(department):
# ~ ### CONFIG SHAREPOINT
# ~ sharepoint_site_main,path_sharepoint_folder_main,path_sharepoint_folder_images,sheet_name_en_corp,sheet_name_headers = sharepoint_config(department)
# ~ #GET SHAREPOINT EN-CORP from MAIN EXCEL
# ~ file_stream_target  = usharepoint.connect_to_sharepoint_file_in_memory(sharepoint_site_main, sharepoint_lib,path_sharepoint_folder, path_sharepoint_file_MAIN)
# ~ target_wb = load_workbook(file_stream_target)
# ~ file_stream_source  = usharepoint.connect_to_sharepoint_file_in_memory(sharepoint_site_2, sharepoint_lib,path_sharepoint_folder_2, path_sharepoint_file_A)
# ~ source_wb = load_workbook(file_stream_source)


# ~ for sheet_name in source_wb.sheetnames:
# ~ if sheet_name in [ 'I structure-process-templates', 'tabel templates']:
# ~ continue
# ~ else:
# ~ print(sheet_name)
# ~ source_ws = source_wb[sheet_name]
# ~ target_ws = target_wb[sheet_name]

# ~ products_to_sync = set()

# ~ for row_idx in range(1, source_ws.max_row + 1):
# ~ cell_value = source_ws.cell(row=row_idx, column=1).value  # Product name
# ~ cell_value2 = source_ws.cell(row=row_idx, column=3).value  # Status
# ~ version_cell_value = source_ws.cell(row=row_idx, column=6).value

# ~ if str(cell_value2).strip().lower() == '6-ok':
# ~ print('sync:', cell_value)

# ~ # Handle versioning
# ~ current_version = str(version_cell_value).strip() if version_cell_value else ""
# ~ if current_version.startswith(today_version_prefix + "v"):
# ~ try:
# ~ current_v = int(current_version.split("v")[-1])
# ~ except ValueError:
# ~ current_v = 0
# ~ new_version = f"{today_version_prefix}v{current_v + 1}"
# ~ else:
# ~ new_version = f"{today_version_prefix}v1"

# ~ # Update the version cell
# ~ source_ws.cell(row=row_idx, column=6).value = new_version
# ~ print(f"Updated version: {new_version}")

# ~ # Track this product
# ~ products_to_sync.add(cell_value)

# ~ # Now sync all the collected rows for this sheet
# ~ print(products_to_sync)
# ~ sync_rows_by_item_number(source_ws, target_ws, products_to_sync, key_col_idx=1)
# ~ for row in target_ws.iter_rows(min_row=1, max_row=target_ws.max_row,min_col=1, max_col=target_ws.max_column):
# ~ for cell in row:
# ~ cell.alignment = Alignment(vertical='top', wrap_text=True)

# ~ # Save once after all sheets processed
# ~ updated_file_stream = io.BytesIO()
# ~ target_wb.save(updated_file_stream)
# ~ updated_file_stream.seek(0)

# ~ print(updated_file_stream)
# ~ # Upload once
# ~ usharepoint.file_to_sharepoint(sharepoint_site_main,sharepoint_lib,path_sharepoint_folder,path_sharepoint_file_MAIN,updated_file_stream)
# ~ # Build SharePoint file links (adjust as needed for real URLs)
# ~ main_file_url = "https://christeyns.sharepoint.com/:x:/r/sites/CorporateFoodHygiene-TDS/_layouts/15/Doc.aspx?sourcedoc=%7B2E43FA99-C929-4EE8-916E-54582ED8EA37%7D&file=db_products_FOOD_V1.xlsx&action=default&mobileredirect=true"
# ~ a_file_url = "https://christeyns.sharepoint.com/:x:/r/sites/TDSCorporateFoodHygiene-countrychecks/_layouts/15/Doc.aspx?sourcedoc=%7BAE7B9D31-A584-49BC-A88B-26FF63A64200%7D&file=A_db_FOOD_products_translation_check.xlsx&action=default&mobileredirect=true"

# ~ return render_template("SYNCED_2.html", main_file_url=main_file_url, a_file_url=a_file_url)


### TRANSLATE DATABASES-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
# 1. Landing page for translation database
@app.route('/<department>/translate_database')
def translate_database(department):
    portal_type = session.get("portal", "")[:3]
    portal = session.get("portal")
    ### CONFIG SHAREPOINT
    sharepoint_site_main, sharepoint_site_translation, path_sharepoint_folder_main, path_sharepoint_folder_images, path_sharepoint_file_MAIN, path_sharepoint_file_TRANSLATION, sheet_name_en_corp, sheet_name_headers, info_pages, columns_to_translate, password = sharepoint_config(
        department, portal_type)
    path_sharepoint_file_MAIN = path_sharepoint_file_MAIN.format(department=department)
    ### GET SHAREPOINT EN-CORP from MAIN EXCEL
    file_bytes = usharepoint.from_sharepoint_to_bytes(sharepoint_site_main, sharepoint_lib, path_sharepoint_folder_main,
                                                      path_sharepoint_file_MAIN)
    df_en_corp = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,
                                             sheet_name=sheet_name_en_corp).astype(str)
    ### GET SHAREPOINT EN-CORP_headers from MAIN EXCEL
    file_bytes = usharepoint.from_sharepoint_to_bytes(sharepoint_site_main, sharepoint_lib, path_sharepoint_folder_main,
                                                      path_sharepoint_file_MAIN)
    df_headers = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,
                                             sheet_name=sheet_name_headers).astype(str)
    df_headers = df_headers[df_headers['B_translation_status'] == 'OK']
    ### GET STATUS CSV
    base_local_path = server_config(department)
    base_local_path = base_local_path.format(department=department)
    csv_file = "tds_generation_status.csv"
    csv_path = base_local_path + "/" + csv_file
    df_status = pd.read_csv(csv_path, dtype=str).fillna("not in database")
    mask = df_status.eq('4-ready to translate')
    df_status['translate_count'] = mask.sum(axis=1)
    df_status['translate_languages'] = mask.apply(lambda row: row.index[row].tolist(), axis=1)
    df_status_translation = df_status[df_status['translate_count'] > 0]
    products = df_status_translation['Product'].unique()  # use unique for efficiency
    df_for_translation = df_en_corp[df_en_corp['A_Product_Name'].isin(products)]
    df_for_translation = df_for_translation.merge(
        df_status_translation[['Product', 'translate_count', 'translate_languages']], left_on='A_Product_Name',
        right_on='Product', how='left')

    columns_1 = {"A_Product_Name": "Product Name", "A_SEQUENCE": "Batch", "A_Version": "TDS Version",
                 "translate_count": "Languages open for translation", "A_Product_description": "Product Description",
                 "translate_languages": "Open languages"}
    df_for_translation = df_for_translation[list(columns_1.keys())]
    df_for_translation = df_for_translation.to_dict(orient='records')

    columns_2 = {"B_Language_country": "Name", "PYTHON_iso": "Code"}
    languages = df_headers[df_headers["B_Language_country"] != sheet_name_en_corp]
    languages = languages[list(columns_2.keys())]
    languages = languages.to_dict(orient='records')

    header_config = {"block_header": "TRANSLATE TDS DATABASE", "header_back": True, "header_home": True,
                     "url": url_for('landing', department=department, portal=portal)}

    return render_template('TRANSLATE_DATABASE.html', products=df_for_translation, languages=languages,
                           header_config=header_config, columns_1=columns_1, columns_2=columns_2, department=department)


# 2. Translation function
@app.route("/<department>/translate_products", methods=["POST"])
def translate_products(department):
    portal_type = session.get("portal", "")[:3]
    portal = session.get("portal")
    failed_language = None
    finished_languages = []
    error_message = ""
    try:
        ### CONFIG SHAREPOINT
        sharepoint_site_main, sharepoint_site_translation, path_sharepoint_folder_main, path_sharepoint_folder_images, path_sharepoint_file_MAIN, path_sharepoint_file_TRANSLATION, sheet_name_en_corp, sheet_name_headers, info_pages, columns_to_translate, password = sharepoint_config(
            department, portal_type)
        sharepoint_main = sharepoint_site_main.rsplit("/", 1)[-1]
        sharepoint_a = sharepoint_site_translation.rsplit("/", 1)[-1]
        path_sharepoint_file_MAIN = path_sharepoint_file_MAIN.format(department=department)
        path_sharepoint_file_TRANSLATION = path_sharepoint_file_TRANSLATION.format(department=department)
        ### GET SHAREPOINT EN-CORP from MAIN EXCEL
        file_bytes = usharepoint.from_sharepoint_to_bytes(sharepoint_site_main, sharepoint_lib,
                                                          path_sharepoint_folder_main, path_sharepoint_file_MAIN)
        df_en_corp = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,
                                                 sheet_name=sheet_name_en_corp).astype(str)
        ### GET SHAREPOINT EN-CORP_headers from MAIN EXCEL
        file_bytes = usharepoint.from_sharepoint_to_bytes(sharepoint_site_main, sharepoint_lib,
                                                          path_sharepoint_folder_main, path_sharepoint_file_MAIN)
        df_headers = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,
                                                 sheet_name=sheet_name_headers).astype(str)
        df_headers = df_headers[df_headers['B_translation_status'] == 'OK']

        ### GET SELECTED PRODUCTS
        print('start translation')
        data = request.get_json()
        selection = data.get('ids', [])
        selectors = data.get('selectors', {})
        translator = selectors.get('Translator')

        selected_languages = df_headers[df_headers["B_Language_country"].isin(selection)]
        sheet_lst = selected_languages['B_Language_country'].tolist()
        selected_products = df_en_corp.loc[df_en_corp["A_Product_Name"].isin(selection), "A_Product_Name"].tolist()

        print("SHEETS: ", sheet_lst)
        print("PRODUCTS: ", selected_products)
        print("TRANSLATOR: ", translator)

        for i, row in selected_languages.iterrows():
            targetlang = row['PYTHON_iso']
            sheet_name = row['B_Language_country']
            print('\nSTART TRANSLATION: ', sheet_name)

            # Get source and target worksheets
            file_stream_source = usharepoint.connect_to_sharepoint_file_in_memory(sharepoint_site_main, sharepoint_lib,
                                                                                  path_sharepoint_folder_main,
                                                                                  path_sharepoint_file_MAIN)
            source_wb = load_workbook(file_stream_source)
            source_ws = source_wb[sheet_name_en_corp]
            target_ws = f_translate_database.create_sheet(source_wb, source_ws, sheet_name)
            print('source and target available')

            # Create word_map for not translated parts
            df_headers_for_wordmap = df_headers.drop('PYTHON_iso', axis=1)
            word_map = f_translate_database.create_word_map(df_headers_for_wordmap, sheet_name)
            print('word_map created')

            # Check for conflicts (if item is already translated -> overwrite or skip)
            print('Checking conflicts ...')
            existing_products = set()
            for row_idx in range(3, target_ws.max_row + 1):  # skip headers
                val = target_ws.cell(row=row_idx, column=1).value
                if val:
                    existing_products.add(val)
            conflicts = [p for p in selected_products if
                         p in existing_products]  # existing_products is collection of all products that already exist in the target worksheet.

            if conflicts:
                print(f" -> Conflicts found: {conflicts}")
                remaining_languages = selected_languages.rename(
                    columns={"PYTHON_iso": "code", "B_Language_country": "name"}
                ).to_dict(orient='records')
                header_config = {"block_header": "TRANSLATE DATABASE", "header_back": True, "header_home": True,
                                 "url": url_for('landing', department=department, portal=portal)}
                return render_template("CONFIRM_OVERWRITE.html", header_config=header_config, conflicts=conflicts,
                                       selected_products=selected_products, sheet_name=sheet_name, sheet_lst=sheet_lst,
                                       current_lang=targetlang, remaining_languages=remaining_languages,
                                       translator=translator, department=department, portal=portal)

            print(" -> No conflicts   start translation")
            selected_languages = selected_languages.drop(
                i)  # delete current language from selected_languages list -> why at this point?
            is_last_language = selected_languages.empty

            # Find rows to translate
            products_to_translate, index_products_to_translate = f_translate_database.rows_to_translate(source_ws,
                                                                                                        target_ws,
                                                                                                        selected_products,
                                                                                                        existing_products,
                                                                                                        "overwrite")
            print('Products to translate: ', products_to_translate)

            # Translate one language
            updated_file_stream = f_translate_database.translate_database_in_MAIN(source_wb, source_ws, target_ws,
                                                                                  index_products_to_translate,
                                                                                  products_to_translate, targetlang,
                                                                                  word_map, sheet_name, translator,
                                                                                  columns_to_translate,
                                                                                  is_last_language)
            usharepoint.file_to_sharepoint(sharepoint_site_main, sharepoint_lib, path_sharepoint_folder_main,
                                           path_sharepoint_file_MAIN, updated_file_stream)
            print('translation finished in main file')

            # Update language in A file
            # Get source and target worksheets
            file_stream_target = usharepoint.connect_to_sharepoint_file_in_memory(sharepoint_site_translation,
                                                                                  sharepoint_lib,
                                                                                  path_sharepoint_folder_main,
                                                                                  path_sharepoint_file_TRANSLATION)
            target_wb_A = load_workbook(file_stream_target)
            target_ws_A = f_translate_database.create_sheet(target_wb_A, source_ws, sheet_name)
            print('sheet created: ', sheet_name)

            # Find rows to translate
            existing_products_A = {
                target_ws_A.cell(row=r, column=1).value
                for r in range(3, target_ws_A.max_row + 1)
                if target_ws_A.cell(row=r, column=1).value
            }
            products_to_add, index_products_to_add = f_translate_database.rows_to_translate(target_ws, target_ws_A,
                                                                                            selected_products,
                                                                                            existing_products_A,
                                                                                            "overwrite")
            print('Products to add in A file: ', products_to_add)

            updated_file_stream_A = f_translate_database.Copy_to_A_file(target_wb_A, target_ws, target_ws_A,
                                                                        index_products_to_add, products_to_add,
                                                                        columns_to_translate, is_last_language,
                                                                        password, sheet_name)
            usharepoint.file_to_sharepoint(sharepoint_site_translation, sharepoint_lib, path_sharepoint_folder_main,
                                           path_sharepoint_file_TRANSLATION, updated_file_stream_A)
            print('A file updated')

            finished_languages.append(sheet_name)
            print("✓ Finished:", sheet_name)

        # Update EN_CORP in A file
        # Get source and target worksheets
        file_stream_target = usharepoint.connect_to_sharepoint_file_in_memory(sharepoint_site_translation,
                                                                              sharepoint_lib,
                                                                              path_sharepoint_folder_main,
                                                                              path_sharepoint_file_TRANSLATION)
        target_wb_A = load_workbook(file_stream_target)
        target_ws_A = f_translate_database.create_sheet(target_wb_A, source_ws, sheet_name_en_corp)
        print('sheet created: ', sheet_name_en_corp)

        # Find rows to translate
        print('Checking conflicts ...')
        existing_products_en_corp = set()
        for row_idx in range(3, target_ws_A.max_row + 1):  # skip headers
            val = target_ws_A.cell(row=row_idx, column=1).value
            if val:
                existing_products_en_corp.add(val)

        products_to_add, index_products_to_add = f_translate_database.rows_to_translate(source_ws, target_ws_A,
                                                                                        selected_products,
                                                                                        existing_products_en_corp,
                                                                                        "skip")
        print('Products to add in A file: ', products_to_add)

        updated_file_stream_A = f_translate_database.Copy_to_A_file(target_wb_A, source_ws, target_ws_A,
                                                                    index_products_to_add, products_to_add,
                                                                    columns_to_translate, is_last_language, password,
                                                                    sheet_name_en_corp)
        usharepoint.file_to_sharepoint(sharepoint_site_translation, sharepoint_lib, path_sharepoint_folder_main,
                                       path_sharepoint_file_TRANSLATION, updated_file_stream_A)
        print('A file updated')

        finished_languages.append(sheet_name_en_corp)
        print("✓ Finished:", sheet_name_en_corp)

        header_config = {"block_header": "TRANSLATE DATABASE", "header_back": True, "header_home": True,
                         "url": url_for('landing', department=department, portal=portal)}
        return render_template("TRANSLATE_DATABASE_TRANSLATED.html", header_config=header_config, department=department,
                               portal=portal, portal_type=portal_type, sharepoint_main=sharepoint_main,
                               sharepoint_a=sharepoint_a, path_sharepoint_file_MAIN=path_sharepoint_file_MAIN,
                               path_sharepoint_file_TRANSLATION=path_sharepoint_file_TRANSLATION)

    ### ON A FAILURE
    except f_translate_database.TranslationError as e:
        traceback.print_exc()
        error_message = traceback.format_exc()
        failed_language = sheet_name
    except f_translate_database.AfileError as e:
        traceback.print_exc()
        error_message = traceback.format_exc()
        failed_language = sheet_name
    except Exception as e:
        tb = traceback.format_exc()
        error_message = tb
        failed_language = sheet_name

    # Decide the user-friendly explanation
    if "423 Client Error: Locked" in error_message:
        explanation = "The file you're trying to overwrite is currently open or locked in SharePoint. \n Please ensure the file is closed in all browser tabs or applications, then try again."
    else:
        explanation = "An unexpected error occurred while translating the database."

    # Generate HTML error response
    if failed_language:
        html = f"""
			<strong>{explanation}</strong><br><br>
			<b>Failed Language:</b> {failed_language or 'Unknown'}<br>
			<b>Finished Languages:</b><br>{finished_languages}<br>
			<b>Error Detail:</b><br><pre>{error_message}</pre>"""
    else:
        html = f"""
			<strong>{explanation}</strong><br><br>
			<b>Error Detail:</b><br><pre>{error_message}</pre>"""

    header_config = {"block_header": "TRANSLATE DATABASE", "header_back": True, "header_home": True,
                     "url": url_for('landing', department=department, portal=portal)}
    return render_template("ERROR.html", header_config=header_config, message=html, department=department,
                           portal=portal)


@app.route("/<department>/resolve_conflict", methods=["POST"])
def resolve_conflict(department):
    portal_type = session.get("portal", "")[:3]
    portal = session.get("portal")
    failed_language = None
    finished_languages = []
    error_message = ""
    try:
        ### CONFIG SHAREPOINT
        sharepoint_site_main, sharepoint_site_translation, path_sharepoint_folder_main, path_sharepoint_folder_images, path_sharepoint_file_MAIN, path_sharepoint_file_TRANSLATION, sheet_name_en_corp, sheet_name_headers, info_pages, columns_to_translate, password = sharepoint_config(
            department, portal_type)
        sharepoint_main = sharepoint_site_main.rsplit("/", 1)[-1]
        sharepoint_a = sharepoint_site_translation.rsplit("/", 1)[-1]
        path_sharepoint_file_MAIN = path_sharepoint_file_MAIN.format(department=department)
        path_sharepoint_file_TRANSLATION = path_sharepoint_file_TRANSLATION.format(department=department)
        ### GET SHAREPOINT EN-CORP from MAIN EXCEL
        file_bytes = usharepoint.from_sharepoint_to_bytes(sharepoint_site_main, sharepoint_lib,
                                                          path_sharepoint_folder_main, path_sharepoint_file_MAIN)
        df_en_corp = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,
                                                 sheet_name=sheet_name_en_corp).astype(str)
        ### GET SHAREPOINT EN-CORP_headers from MAIN EXCEL
        file_bytes = usharepoint.from_sharepoint_to_bytes(sharepoint_site_main, sharepoint_lib,
                                                          path_sharepoint_folder_main, path_sharepoint_file_MAIN)
        df_headers = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,
                                                 sheet_name=sheet_name_headers).astype(str)
        df_headers = df_headers[df_headers['B_translation_status'] == 'OK']

        ### GET SELECTED PRODUCTS FROM CONFLICT FORM
        print('resolve conflict translation')
        selected_products = request.form.getlist('selected_products[]')
        conflicts = request.form.getlist("conflicts[]")
        conflict_resolution = request.form.get('action', 'overwrite')
        remaining_languages = []
        i = 0

        while True:
            code = request.form.get(f"remaining_languages[{i}][code]")
            name = request.form.get(f"remaining_languages[{i}][name]")
            if code is None or name is None:
                break
            remaining_languages.append({"PYTHON_iso": code, "B_Language_country": name})
            i += 1
        current_lang = request.form.get("current_lang")
        print(current_lang)
        translator = request.form.get("translator")
        sheet_name = request.form.get("sheet_name")
        sheet_lst = request.form.getlist("sheet_lst[]")

        # Step 2: Convert to DataFrame
        selected_languages = pd.DataFrame(remaining_languages)
        print(selected_languages)

        # First translate the current language
        print(f" -> -> " + conflict_resolution + " conflicts")

        # Continue with the remaining languages
        for step_idx, (i, row) in enumerate(selected_languages.copy().iterrows()):
            targetlang = row['PYTHON_iso']
            sheet_name = row['B_Language_country']
            print('\nSTART TRANSLATION: ', sheet_name)

            # Get source and target worksheets
            file_stream_source = usharepoint.connect_to_sharepoint_file_in_memory(sharepoint_site_main, sharepoint_lib,
                                                                                  path_sharepoint_folder_main,
                                                                                  path_sharepoint_file_MAIN)
            source_wb = load_workbook(file_stream_source)
            source_ws = source_wb[sheet_name_en_corp]
            target_ws = f_translate_database.create_sheet(source_wb, source_ws, sheet_name)
            print('source and target available')

            # Create word_map for not translated parts
            df_headers_for_wordmap = df_headers.drop('PYTHON_iso', axis=1)
            word_map = f_translate_database.create_word_map(df_headers_for_wordmap, sheet_name)
            print('word_map created')

            # Check for conflicts (if item is already translated -> overwrite or skip)
            print('Checking conflicts ...')
            existing_products = set()
            for row_idx in range(3, target_ws.max_row + 1):  # skip headers
                val = target_ws.cell(row=row_idx, column=1).value
                if val:
                    existing_products.add(val)
            conflicts = [p for p in selected_products if
                         p in existing_products]  # existing_products is collection of all products that already exist in the target worksheet.

            resolution_mode = conflict_resolution
            print(f" -> Proceeding with translation ({resolution_mode})")
            selected_languages = selected_languages.drop(i)
            is_last_language = selected_languages.empty

            # Find rows to translate
            products_to_translate, index_products_to_translate = f_translate_database.rows_to_translate(source_ws,
                                                                                                        target_ws,
                                                                                                        selected_products,
                                                                                                        existing_products,
                                                                                                        resolution_mode)
            print('Products to translate: ', products_to_translate)

            # Translate one language
            updated_file_stream = f_translate_database.translate_database_in_MAIN(source_wb, source_ws, target_ws,
                                                                                  index_products_to_translate,
                                                                                  products_to_translate, targetlang,
                                                                                  word_map, sheet_name, translator,
                                                                                  columns_to_translate,
                                                                                  is_last_language)
            usharepoint.file_to_sharepoint(sharepoint_site_main, sharepoint_lib, path_sharepoint_folder_main,
                                           path_sharepoint_file_MAIN, updated_file_stream)
            print('translation finished in main file')

            # Update language in A file
            # Get source and target worksheets
            file_stream_target = usharepoint.connect_to_sharepoint_file_in_memory(sharepoint_site_translation,
                                                                                  sharepoint_lib,
                                                                                  path_sharepoint_folder_main,
                                                                                  path_sharepoint_file_TRANSLATION)
            target_wb_A = load_workbook(file_stream_target)
            target_ws_A = f_translate_database.create_sheet(target_wb_A, source_ws, sheet_name)
            print('sheet created: ', sheet_name)

            # Find rows to translate
            existing_products_A = {
                target_ws_A.cell(row=r, column=1).value
                for r in range(3, target_ws_A.max_row + 1)
                if target_ws_A.cell(row=r, column=1).value
            }
            products_to_add, index_products_to_add = f_translate_database.rows_to_translate(target_ws, target_ws_A,
                                                                                            selected_products,
                                                                                            existing_products_A,
                                                                                            resolution_mode)
            print('Products to add in A file: ', products_to_add)

            updated_file_stream_A = f_translate_database.Copy_to_A_file(target_wb_A, target_ws, target_ws_A,
                                                                        index_products_to_add, products_to_add,
                                                                        columns_to_translate, is_last_language,
                                                                        password, sheet_name)
            usharepoint.file_to_sharepoint(sharepoint_site_translation, sharepoint_lib, path_sharepoint_folder_main,
                                           path_sharepoint_file_TRANSLATION, updated_file_stream_A)
            print('A file updated')

            finished_languages.append(sheet_name)
            print("✓ Finished:", sheet_name)

        header_config = {"block_header": "TRANSLATE DATABASE", "header_back": True, "header_home": True,
                         "url": url_for('landing', department=department, portal=portal)}
        return render_template("TRANSLATE_DATABASE_TRANSLATED.html", header_config=header_config, department=department,
                               portal=portal, portal_type=portal_type, sharepoint_main=sharepoint_main,
                               sharepoint_a=sharepoint_a, path_sharepoint_file_MAIN=path_sharepoint_file_MAIN,
                               path_sharepoint_file_TRANSLATION=path_sharepoint_file_TRANSLATION)

    ### ON A FAILURE
    except f_translate_database.TranslationError as e:
        traceback.print_exc()
        error_message = traceback.format_exc()
        failed_language = sheet_name
    except f_translate_database.AfileError as e:
        traceback.print_exc()
        error_message = traceback.format_exc()
        failed_language = sheet_name
    except Exception as e:
        tb = traceback.format_exc()
        error_message = tb
        failed_language = sheet_name

    # Decide the user-friendly explanation
    if "423 Client Error: Locked" in error_message:
        explanation = "The file you're trying to overwrite is currently open or locked in SharePoint. \n Please ensure the file is closed in all browser tabs or applications, then try again."
    else:
        explanation = "An unexpected error occurred while translating the database."

    # Generate HTML error response
    if failed_language:
        html = f"""
			<strong>{explanation}</strong><br><br>
			<b>Failed Language:</b> {failed_language or 'Unknown'}<br>
			<b>Finished Languages:</b><br>{finished_languages}<br>
			<b>Error Detail:</b><br><pre>{error_message}</pre>"""
    else:
        html = f"""
			<strong>{explanation}</strong><br><br>
			<b>Error Detail:</b><br><pre>{error_message}</pre>"""

    header_config = {"block_header": "TRANSLATE DATABASE", "header_back": True, "header_home": True,
                     "url": url_for('landing', department=department, portal=portal)}
    return render_template("ERROR.html", header_config=header_config, message=html, department=department,
                           portal=portal)


### GENERATE TDS--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
# 1. General function to download generated files
@app.route("/<department>/download_file/<filename>")
def download_file(filename, department):
    base_local_path = server_config(department)
    base_local_path = base_local_path.format(department=department)
    app.config["UPLOAD_FOLDER_PDF"] = base_local_path + '/TDS - PDF'
    print(base_local_path + '/TDS - PDF')
    return send_from_directory(app.config["UPLOAD_FOLDER_PDF"], filename)


# 2. landing page for prototype tds
@app.route(
    '/<department>/generate_prototype_tds')  ### this definition starts when clicking on 'generate_prototype_tds button' in TDS_PORTAL_FH.html    -> url above is used and html GENERATE_PROTOTYPE_TDS.html is shown
def generate_prototype_tds(department):
    portal_type = session.get("portal", "")[:3]
    portal = session.get("portal")
    ### CONFIG SHAREPOINT
    sharepoint_site_main, sharepoint_site_translation, path_sharepoint_folder_main, path_sharepoint_folder_images, path_sharepoint_file_MAIN, path_sharepoint_file_TRANSLATION, sheet_name_en_corp, sheet_name_headers, info_pages, columns_to_translate, password = sharepoint_config(
        department, portal_type)
    path_sharepoint_file_MAIN = path_sharepoint_file_MAIN.format(department=department)
    print(portal_type)
    print(path_sharepoint_folder_main)
    ### GET SHAREPOINT EN-CORP from MAIN EXCEL
    file_bytes = usharepoint.from_sharepoint_to_bytes(sharepoint_site_main, sharepoint_lib, path_sharepoint_folder_main,
                                                      path_sharepoint_file_MAIN)
    df_en_corp = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,
                                             sheet_name=sheet_name_en_corp).astype(str)
    ### GET SHAREPOINT EN-CORP_headers from MAIN EXCEL
    file_bytes = usharepoint.from_sharepoint_to_bytes(sharepoint_site_main, sharepoint_lib, path_sharepoint_folder_main,
                                                      path_sharepoint_file_MAIN)
    df_headers = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,
                                             sheet_name=sheet_name_headers).astype(str)
    df_headers = df_headers[df_headers['B_translation_status'] == 'OK']

    columns = {"A_Product_Name": "Product Name", "A_Product_description": "Product Description", "A_Status": "Status",
               "A_SEQUENCE": "Batch", "A_Version": "TDS Version", "A_Template": "TDS Template"}
    df_for_prototypes = df_en_corp[list(columns.keys())]
    df_for_prototypes = df_for_prototypes.to_dict(orient='records')

    header_config = {"block_header": "PROTOTYPE TDS GENERATION", "header_back": True, "header_home": True,
                     "url": url_for('landing', department=department, portal=portal)}

    return render_template('GENERATE_PROTOTYPE.html', header_config=header_config, data=df_for_prototypes,
                           columns=columns, department=department)


# 3. Generation Function	
@app.route("/<department>/generation_prototypes", methods=[
    "POST"])  ### this url is consulted when clicking on a generate button in GENERATE_PROTOTYPE_TDS.html  -> def below starts and GENERATED.html is shown
def generation_prototypes(department):
    # Initialize defaults so error handling works
    portal_type = session.get("portal", "")[:3]
    portal = session.get("portal")
    failed_product = None
    generated_files = []
    error_message = ""
    try:
        ### CONFIG SHAREPOINT
        sharepoint_site_main, sharepoint_site_translation, path_sharepoint_folder_main, path_sharepoint_folder_images, path_sharepoint_file_MAIN, path_sharepoint_file_TRANSLATION, sheet_name_en_corp, sheet_name_headers, info_pages, columns_to_translate, password = sharepoint_config(
            department, portal_type)
        sharepoint = sharepoint_site_main.rsplit("/", 1)[-1]
        path_sharepoint_file_MAIN = path_sharepoint_file_MAIN.format(department=department)
        ### GET SHAREPOINT EN-CORP from MAIN EXCEL
        file_bytes = usharepoint.from_sharepoint_to_bytes(sharepoint_site_main, sharepoint_lib,
                                                          path_sharepoint_folder_main, path_sharepoint_file_MAIN)
        df_en_corp = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,
                                                 sheet_name=sheet_name_en_corp).astype(str)
        ### GET SHAREPOINT EN-CORP_headers from MAIN EXCEL
        file_bytes = usharepoint.from_sharepoint_to_bytes(sharepoint_site_main, sharepoint_lib,
                                                          path_sharepoint_folder_main, path_sharepoint_file_MAIN)
        df_headers = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,
                                                 sheet_name=sheet_name_headers).astype(str)

        ### GET SELECTED PRODUCTS
        print('start')
        data = request.get_json()
        selected_products = data.get('ids', [])
        selected_products = [p for p in selected_products if p is not None]
        print(f"\n=== GENERATE PROTOTYPES for {department.upper()} ===")
        print(f"Number of TDS to be generated: {len(selected_products)}")
        print(f"Selected products: {selected_products}\n")

        ### GENERATE PDF AND WORD FILES
        generated_files = f_generate_prototype.generate_tds_prototype(department, portal, df_en_corp, df_headers,
                                                                      selected_products, usharepoint,
                                                                      sharepoint_site_main, sharepoint_lib,
                                                                      path_sharepoint_folder_main,
                                                                      path_sharepoint_folder_images)
        df_generated_files = pd.DataFrame(generated_files)

        columns = {col: col.title() for col in df_generated_files.columns}
        df_generated_files = df_generated_files[list(columns.keys())]
        df_generated_files = df_generated_files.to_dict(orient='records')
        button_column = {'label': 'Actions', 'text': 'Download PDF',
                         'url': lambda row: url_for('download_file', department=department, filename=row['pdf'])}
        header_config = {"block_header": "PROTOTYPE TDS GENERATION", "header_back": True, "header_home": True,
                         "url": url_for('landing', department=department, portal=portal)}
        return render_template('GENERATE_PROTOTYPE_GENERATED.html', data=df_generated_files, columns=columns,
                               button_column=button_column, department=department, portal=portal,
                               portal_type=portal_type, sharepoint=sharepoint, header_config=header_config,
                               path_sharepoint_folder_main=path_sharepoint_folder_main)

    ### ON A FAILURE
    except f_generate_prototype.TDSGenerationError as e:
        traceback.print_exc()
        failed_product = e.failed_product
        generated_files = e.generated_files
        error_message = traceback.format_exc()

    except Exception as e:
        tb = traceback.format_exc()
        failed_product = None
        generated_files = []
        error_message = tb

    # Decide the user-friendly explanation
    if "Word experienced an error" in error_message or "(-2147352567" in error_message:
        explanation = "There was an error generating the TDS. \n Please check that all required fields in the Excel file are properly filled in. \n Incomplete or malformed data may prevent the document from being created."
    elif "423 Client Error: Locked" in error_message:
        explanation = "The file you're trying to overwrite is currently open or locked in SharePoint. \n Please ensure the file is closed in all browser tabs or applications, then try again."
    else:
        explanation = "An unexpected error occurred while generating the TDS."

    generated_list = "<ul>" + "".join(f"<li>{f['product']} (PDF: {f['pdf']}, Word: {f['word']})</li>" for f in
                                      generated_files) + "</ul>" if generated_files else "None"

    # Generate HTML error response
    if failed_product:
        html = f"""
			<strong>{explanation}</strong><br><br>
			<b>Failed Product:</b> {failed_product or 'Unknown'}<br>
			<b>Generated Products:</b><br>{generated_list}<br>
			<b>Error Detail:</b><br><pre>{error_message}</pre>"""
    else:
        html = f"""
			<strong>{explanation}</strong><br><br>
			<b>Error Detail:</b><br><pre>{error_message}</pre>"""

    header_config = {"block_header": "PROTOTYPE TDS GENERATION", "header_back": True, "header_home": True,
                     "url": url_for('landing', department=department, portal=portal)}
    return render_template("ERROR.html", header_config=header_config, message=html, department=department,
                           portal=portal)


# 4. landing page for final tds
@app.route('/<department>/generate_final_tds')
def generate_final_tds(department):
    portal_type = session.get("portal", "")[:3]
    portal = session.get("portal")
    ### CONFIG SHAREPOINT
    sharepoint_site_main, sharepoint_site_translation, path_sharepoint_folder_main, path_sharepoint_folder_images, path_sharepoint_file_MAIN, path_sharepoint_file_TRANSLATION, sheet_name_en_corp, sheet_name_headers, info_pages, columns_to_translate, password = sharepoint_config(
        department, portal_type)
    path_sharepoint_file_MAIN = path_sharepoint_file_MAIN.format(department=department)
    ### GET SHAREPOINT EN-CORP from MAIN EXCEL
    file_bytes = usharepoint.from_sharepoint_to_bytes(sharepoint_site_main, sharepoint_lib, path_sharepoint_folder_main,
                                                      path_sharepoint_file_MAIN)
    df_en_corp = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,
                                             sheet_name=sheet_name_en_corp).astype(str)
    ### GET STATUS CSV
    base_local_path = server_config(department)
    base_local_path = base_local_path.format(department=department)
    csv_file = "tds_generation_status.csv"
    csv_path = base_local_path + "/" + csv_file
    df_status = pd.read_csv(csv_path, dtype=str).fillna("not in database")
    mask = df_status.eq('6-ok')
    df_status['language_count'] = mask.sum(axis=1)
    df_status['generate_languages'] = mask.apply(lambda row: row.index[row].tolist(), axis=1)
    df_status_generation = df_status[df_status['language_count'] > 0]
    products = df_status_generation['Product'].unique()  # use unique for efficiency
    df_for_generation = df_en_corp[df_en_corp['A_Product_Name'].isin(products)]
    df_for_generation = df_for_generation.merge(
        df_status_generation[['Product', 'language_count', 'generate_languages']], left_on='A_Product_Name',
        right_on='Product', how='left')

    columns_1 = {"A_Product_Name": "Product Name", "A_SEQUENCE": "Batch", "A_Version": "TDS Version",
                 "language_count": "Languages to generate", "A_Product_description": "Product Description",
                 "generate_languages": "Open languages"}
    df_for_generation = df_for_generation[list(columns_1.keys())]
    df_for_generation = df_for_generation.to_dict(orient='records')

    languages = {lang for langs in df_status_generation['generate_languages'] for lang in langs}
    columns_2 = {"Name": "Name"}
    languages = [{"Name": lang} for lang in languages]
    print(languages)

    header_config = {"block_header": "GENERATE FINAL TDS", "header_back": True, "header_home": True,
                     "url": url_for('landing', department=department, portal=portal)}

    return render_template('GENERATE_FINAL.html', products=df_for_generation, languages=languages,
                           header_config=header_config, columns_1=columns_1, columns_2=columns_2, department=department)


# 5. Generation Function final
@app.route("/<department>/generation_final_tds", methods=[
    "POST"])  ### this url is consulted when clicking on a generate button in GENERATE_PROTOTYPE_TDS.html  -> def below starts and GENERATED.html is shown
def generation_final_tds(department):
    # Initialize defaults so error handling works
    portal_type = session.get("portal", "")[:3]
    portal = session.get("portal")
    failed_product = None
    generated_files = []
    error_message = ""
    try:
        ### CONFIG SHAREPOINT
        sharepoint_site_main, sharepoint_site_translation, path_sharepoint_folder_main, path_sharepoint_folder_images, path_sharepoint_file_MAIN, path_sharepoint_file_TRANSLATION, sheet_name_en_corp, sheet_name_headers, info_pages, columns_to_translate, password = sharepoint_config(
            department, portal_type)
        sharepoint = sharepoint_site_main.rsplit("/", 1)[-1]
        path_sharepoint_file_MAIN = path_sharepoint_file_MAIN.format(department=department)
        ### GET SHAREPOINT EN-CORP from MAIN EXCEL
        file_bytes = usharepoint.from_sharepoint_to_bytes(sharepoint_site_main, sharepoint_lib,
                                                          path_sharepoint_folder_main, path_sharepoint_file_MAIN)
        df_en_corp = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,
                                                 sheet_name=sheet_name_en_corp).astype(str)
        ### GET SHAREPOINT EN-CORP_headers from MAIN EXCEL
        file_bytes_a = usharepoint.from_sharepoint_to_bytes(sharepoint_site_main, sharepoint_lib,
                                                            path_sharepoint_folder_main, path_sharepoint_file_MAIN)
        df_headers = u.from_bytes_to_dataframe_2(file_bytes_a, skiprows=1, header=0, dtype=None,
                                                 sheet_name=sheet_name_headers).astype(str)

        ### GET SELECTED PRODUCTS
        data = request.get_json()
        selection = data.get('ids', [])
        selectors = data.get('selectors', {})

        selected_languages = df_headers[df_headers["B_Language_country"].isin(selection)]
        sheet_lst = selected_languages['B_Language_country'].tolist()
        selected_products = df_en_corp.loc[df_en_corp["A_Product_Name"].isin(selection), "A_Product_Name"].tolist()

        print("LANGUAGE: ", sheet_lst)
        print("PRODUCTS: ", selected_products)

        for i, row in selected_languages.iterrows():
            sheet_name = row['B_Language_country']
            print('\nSTART GENERATION: ', sheet_name)

            # Get source and target worksheets
            df = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,
                                             sheet_name=sheet_name).astype(str)
            generated_files = f_generate_final.generate_tds_final(department, portal, sheet_name, df, df_headers,
                                                                  selected_products, usharepoint, sharepoint_site_main,
                                                                  sharepoint_lib, path_sharepoint_folder_main,
                                                                  path_sharepoint_folder_images, generated_files)
            df_generated_files = pd.DataFrame(generated_files)

        columns = {col: col.title() for col in df_generated_files.columns}
        df_generated_files = df_generated_files[list(columns.keys())]
        df_generated_files = df_generated_files.to_dict(orient='records')
        button_column = {'label': 'Actions', 'text': 'Download PDF',
                         'url': lambda row: url_for('download_file', department=department, filename=row['pdf'])}
        header_config = {"block_header": "FINAL TDS GENERATION", "header_back": True, "header_home": True,
                         "url": url_for('landing', department=department, portal=portal)}
        return render_template('GENERATE_FINAL_GENERATED.html', data=df_generated_files, columns=columns,
                               button_column=button_column, department=department, portal=portal,
                               portal_type=portal_type, sharepoint=sharepoint, header_config=header_config,
                               path_sharepoint_folder_main=path_sharepoint_folder_main)

    ### ON A FAILURE
    except f_generate_final.TDSGenerationError as e:
        traceback.print_exc()
        failed_product = e.failed_product
        language = e.language
        generated_files = e.generated_files
        error_message = traceback.format_exc()

    except Exception as e:
        tb = traceback.format_exc()
        failed_product = None
        generated_files = []
        error_message = tb

    # Decide the user-friendly explanation
    if "Word experienced an error" in error_message or "(-2147352567" in error_message:
        explanation = "There was an error generating the TDS. \n Please check that all required fields in the Excel file are properly filled in. \n Incomplete or malformed data may prevent the document from being created."
    elif "423 Client Error: Locked" in error_message:
        explanation = "The file you're trying to overwrite is currently open or locked in SharePoint. \n Please ensure the file is closed in all browser tabs or applications, then try again."
    else:
        explanation = "An unexpected error occurred while generating the TDS."

    generated_list = "<ul>" + "".join(f"<li>{f['product']} (PDF: {f['pdf']}, Word: {f['word']})</li>" for f in
                                      generated_files) + "</ul>" if generated_files else "None"

    # Generate HTML error response
    if failed_product:
        html = f"""
			<strong>{explanation}</strong><br><br>
			<b>Failed Product:</b> {failed_product or 'Unknown'} ({language or 'Unknown'})<br>
			<b>Generated Products:</b><br>{generated_list}<br>
			<b>Error Detail:</b><br><pre>{error_message}</pre>"""
    else:
        html = f"""
			<strong>{explanation}</strong><br><br>
			<b>Error Detail:</b><br><pre>{error_message}</pre>"""

    header_config = {"block_header": "FINAL TDS GENERATION", "header_back": True, "header_home": True,
                     "url": url_for('landing', department=department, portal=portal)}
    return render_template("ERROR.html", header_config=header_config, message=html, department=department,
                           portal=portal)


### STATUS OVERVIEW--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

# 1. Status overview page	
@app.route('/<department>/status_overview')
def status_overview(department):
    # Initialize defaults so error handling works
    portal_type = session.get("portal", "")[:3]
    portal = session.get("portal")
    base_local_path = server_config(department)
    base_local_path = base_local_path.format(department=department)
    header_config = {"block_header": "STATUS OVERVIEW", "header_back": True, "header_home": True,
                     "url": url_for('landing', department=department, portal=portal)}
    try:
        csv_file = "tds_generation_status.csv"
        csv_path = base_local_path + "/" + csv_file
        df_status = pd.read_csv(csv_path, dtype=str).fillna("not in database")

        columns = {col: col for col in df_status.columns}
        df_status = df_status.to_dict(orient='records')

        return render_template('STATUS_OVERVIEW.html', data=df_status, header_config=header_config, columns=columns,
                               department=department)

    except Exception as e:
        tb = traceback.format_exc()
        error_message = tb
        html = f"""
			<b>Error Detail:</b><br><pre>{error_message}</pre>"""

        return render_template("ERROR.html", header_config=header_config, message=html, department=department,
                               portal=portal)

# ~ # 3. Generation Function
# ~ @app.route("/<department>/generation_prototypes", methods=["POST"])                                      	                           ### this url is consulted when clicking on a generate button in GENERATE_PROTOTYPE_TDS.html  -> def below starts and GENERATED.html is shown
# ~ def generation_prototypes(department):
# ~ # Initialize defaults so error handling works
# ~ portal_type = session.get("portal", "")[:3]
# ~ portal = session.get("portal")
# ~ failed_product = None
# ~ generated_files = []
# ~ error_message = ""
# ~ try:
# ~ ### CONFIG SHAREPOINT
# ~ sharepoint_site_main,path_sharepoint_folder_main,path_sharepoint_folder_images,path_sharepoint_file_MAIN,sheet_name_en_corp,sheet_name_headers = sharepoint_config(department,portal_type)
# ~ path_sharepoint_file_MAIN=path_sharepoint_file_MAIN.format(department=department)
# ~ ### GET SHAREPOINT EN-CORP from MAIN EXCEL
# ~ file_bytes = usharepoint.from_sharepoint_to_bytes(sharepoint_site_main, sharepoint_lib, path_sharepoint_folder_main, path_sharepoint_file_MAIN)
# ~ df_en_corp = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,sheet_name=sheet_name_en_corp).astype(str)
# ~ ### GET SHAREPOINT EN-CORP_headers from MAIN EXCEL
# ~ file_bytes = usharepoint.from_sharepoint_to_bytes(sharepoint_site_main, sharepoint_lib, path_sharepoint_folder_main, path_sharepoint_file_MAIN)
# ~ df_headers = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,sheet_name=sheet_name_headers).astype(str)

# ~ ### GET SELECTED PRODUCTS
# ~ data = request.get_json()
# ~ selected_products = data.get('ids', [])
# ~ selected_products = [p for p in selected_products if p is not None]
# ~ print(f"\n=== GENERATE PROTOTYPES for {department.upper()} ===")
# ~ print(f"Number of TDS to be generated: {len(selected_products)}")
# ~ print(f"Selected products: {selected_products}\n")

# ~ ### GENERATE PDF AND WORD FILES
# ~ generated_files  = generate_prototype.generate_tds_prototype(department,df_en_corp,df_headers,selected_products, usharepoint, sharepoint_site_main, sharepoint_lib,path_sharepoint_folder_main,path_sharepoint_folder_images)
# ~ df_generated_files = pd.DataFrame(generated_files)

# ~ columns = {col: col.title() for col in df_generated_files.columns}
# ~ df_generated_files = df_generated_files[list(columns.keys())]
# ~ df_generated_files = df_generated_files.to_dict(orient='records')
# ~ button_column = {'label': 'Actions','text': 'Download PDF','url': lambda row: url_for('download_file', department=department, filename=row['pdf'])}
# ~ return render_template('GENERATE_PROTOTYPE_GENERATED.html', data=df_generated_files, columns=columns, button_column = button_column, department = department, portal = portal)

# ~ ### ON A FAILURE
# ~ except generate_prototype.TDSGenerationError as e:
# ~ traceback.print_exc()
# ~ failed_product = e.failed_product
# ~ generated_files = e.generated_files
# ~ error_message = traceback.format_exc()

# ~ except Exception as e:
# ~ tb = traceback.format_exc()
# ~ failed_product = None
# ~ generated_files = []
# ~ error_message = tb

# ~ # Decide the user-friendly explanation
# ~ if "Word experienced an error" in error_message or "(-2147352567" in error_message:
# ~ explanation = "There was an error generating the TDS. \n Please check that all required fields in the Excel file are properly filled in. \n Incomplete or malformed data may prevent the document from being created."
# ~ elif "423 Client Error: Locked" in error_message:
# ~ explanation = "The file you're trying to overwrite is currently open or locked in SharePoint. \n Please ensure the file is closed in all browser tabs or applications, then try again."
# ~ else:
# ~ explanation = "An unexpected error occurred while generating the TDS."

# ~ generated_list = "<ul>" + "".join(f"<li>{f['product']} (PDF: {f['pdf']}, Word: {f['word']})</li>" for f in generated_files) + "</ul>" if generated_files else "None"

# ~ # Generate HTML error response
# ~ if failed_product:
# ~ html = f"""
# ~ <strong>{explanation}</strong><br><br>
# ~ <b>Failed Product:</b> {failed_product or 'Unknown'}<br>
# ~ <b>Generated Products:</b><br>{generated_list}<br>
# ~ <b>Error Detail:</b><br><pre>{error_message}</pre>"""
# ~ else:
# ~ html = f"""
# ~ <strong>{explanation}</strong><br><br>
# ~ <b>Error Detail:</b><br><pre>{error_message}</pre>"""

# ~ header_config = {"block_header": "PROTOTYPE TDS GENERATION","header_back": True,"header_home": True,"url": url_for('landing', department=department, portal=portal)}
# ~ return render_template("GENERATE_PROTOTYPE_ERROR.html", header_config = header_config, message=html, department = department, portal = portal)


# ~ @app.route('/<department>/sync_sharepoint_folder')
# ~ def sync_sharepoint_folder(department): 
# ~ #CONFIG SHAREPOINT
# ~ dep_config = None
# ~ if branch == "DEV":
# ~ dep_config = CONFIG["default"]
# ~ elif branch == "PROD":
# ~ dep_config = CONFIG["departments"].get(department.upper())
# ~ if not dep_config:
# ~ abort(404, f"No config found for department: {department}")

# ~ sharepoint_site_main = dep_config["sharepoint_site_main"]
# ~ path_sharepoint_folder_main = dep_config["path_sharepoint_folder_images"].format(department=department)
# ~ path_sharepoint_folder_images = dep_config["path_sharepoint_folder_images"].format(department=department)

# ~ #DOWNLOAD FOLDERS
# ~ usharepoint.download_sharepoint_folder(sharepoint_site_main, sharepoint_lib, path_sharepoint_folder_main, base_local_path)
# ~ usharepoint.download_sharepoint_folder(sharepoint_site_main, sharepoint_lib, path_sharepoint_folder_images, base_local_path+'\IMAGES')

# ~ #RETURN
# ~ return render_template(
# ~ 'success.html',
# ~ title="Folder Synced Successfully!",
# ~ message=(
# ~ f"SharePoint folder: {path_sharepoint_folder} - Local folder: {base_local_path}\n"
# ~ f"SharePoint folder: {path_sharepoint_folder_images} - Local folder: {images_path}"
# ~ )
# ~ )
