# This is the MAIN application file For the TDS_GENERATION
# The app contains the following components:
# - Christeyns-landing-page
# - Christeyns-Base

### IMPORT PACKAGES
from flask import Flask, render_template, request, send_from_directory,url_for,Response,session
from jinja2 import ChoiceLoader, FileSystemLoader
import pandas as pd
import sys
import os.path
import subprocess
import traceback
import warnings

warnings.filterwarnings('ignore')
warnings.simplefilter(action="ignore")

sys.path.insert(0, 'Library')   
import helper_functions_TDS_GENERATION_PROTOTYPE as generate_prototype


#### DEFINE FIXED PATHS
data_dir = os.getenv("DATASETS")
base_local_path = data_dir + r'\MASTER DATA\MARKETING_PROJECTS\TDS-MANAGEMENT-PORTAL\{department}'
path_sharepoint_file_MAIN = r'db_products_{department}.xlsx'


### SET UP APP
basedir = os.path.abspath(os.path.dirname(__file__))    #define path
local_templates = os.path.join(os.path.dirname(__file__), "templates")
shared_base = os.path.join("..", "..", "..", "CHR-UTILS FLASK TDS", "FLASK-COMPONENTS", "FLASK-BASE")
shared_landing_page = os.path.join("..", "..", "..", "CHR-UTILS FLASK TDS", "FLASK-COMPONENTS", "FLASK-LANDING-PAGE")
shared_table = os.path.join("..", "..", "..", "CHR-UTILS FLASK TDS", "FLASK-COMPONENTS", "FLASK-TABLE_MS")
shared_tablefilter = os.path.join("..", "..", "..", "CHR-UTILS FLASK TDS", "FLASK-COMPONENTS", "FLASK-TABLE-FILTER_MS")
shared_buttons = os.path.join("..", "..", "..", "CHR-UTILS FLASK TDS", "FLASK-COMPONENTS", "FLASK-BUTTONS")
shared_spinner = os.path.join("..", "..", "..", "CHR-UTILS FLASK TDS", "FLASK-COMPONENTS", "FLASK-SPINNER")
shared_success_page = os.path.join("..", "..", "..", "CHR-UTILS FLASK TDS", "FLASK-COMPONENTS", "FLASK-SUCCESS")

app = Flask(__name__, static_folder="static")
app.secret_key = "000"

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
])

#### -----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
#### DEFINE BRANCH
subprocess.run(["git", "config", "--global", "--add", "safe.directory", "*"], check=True) #everyone can pull from every directory
branch = subprocess.check_output( ["git", "rev-parse", "--abbrev-ref", "HEAD"], universal_newlines=True).strip()
print(branch)

#### BRANCH SETUP + DEPARTMENT CONFIGS	
if branch == "DEV":
    sys.path.insert(0, '..\\..\\..\\CHR-UTILS FLASK TDS')
    sharepoint_lib = "Documents"
    CONFIG = {
		"default": {
			"sharepoint_site_main": "christeyns.sharepoint.com:/sites/TDSCREATION",
			"sharepoint_site_translation": "christeyns.sharepoint.com:/sites/TDSCREATION",
			"path_sharepoint_folder_main": r"General/{department}/{portal} {department}",
			"path_sharepoint_folder_images": r"General/{department}/IMAGES_picto-graph-logo",
			"sheet_name_en_corp" : 'EN-corp',
			"sheet_name_headers" :'IV reps-addresses-sections (B)'
        }
    }

elif branch == "PROD":
    sys.path.insert(0, '..\\..\\..\\CHR-UTILS FLASK TDS')
    sharepoint_lib = "Documents"
    CONFIG = {
        "departments": {
			"FOOD HYGIENE": {
				"sharepoint_site_main": "christeyns.sharepoint.com:/sites/CorporateFoodHygiene-TDS",
				"sharepoint_site_translation": "christeyns.sharepoint.com:/sites/TDSCorporateFoodHygiene-countrychecks",
				"path_sharepoint_folder_main": "General/{portal} FOOD",
				"path_sharepoint_folder_images": "General/IMAGES_picto-graph-logo",
				"sheet_name_en_corp" : 'EN-corp',
				"sheet_name_headers" : 'IV reps-addresses-sections (B)'
            },
            "FOOD HYGIENE AGRI": {
                "sharepoint_site_main": "christeyns.sharepoint.com:/sites/CorporateFoodHygiene-TDS",
                "sharepoint_site_translation": "christeyns.sharepoint.com:/sites/TDSCorporateFoodHygiene-countrychecks",
                "path_sharepoint_folder_main": "General/{portal} AGRI",
                "path_sharepoint_folder_images": "General/IMAGES_picto-graph-logo",
            },
            "TEXTILE CARE": {
                "sharepoint_site_main": "christeyns.sharepoint.com:/sites/CorporateTextileCare-TDS",
                "sharepoint_site_translation": "christeyns.sharepoint.com:/sites/TDSCorporatetextile-countrychecks",
                "path_sharepoint_folder_images": "TDS_TEXTILE/General/IMAGES_picto-graph-logo",
            },
        }
    }
    
import utils as u
import utils_sharepoint as usharepoint


def sharepoint_config(department,portal):
	dep_config = None
	if branch == "DEV":
		dep_config = CONFIG["default"]
	elif branch == "PROD":
		dep_config = CONFIG["departments"].get(department.upper())
	if not dep_config:
		abort(404, f"No config found for department: {department}")

	sharepoint_site_main = dep_config["sharepoint_site_main"]
	path_sharepoint_folder_main = dep_config["path_sharepoint_folder_main"].format(department=department,portal = portal)
	path_sharepoint_folder_images = dep_config["path_sharepoint_folder_images"].format(department=department)
	sheet_name_en_corp = dep_config["sheet_name_en_corp"]
	sheet_name_headers = dep_config["sheet_name_headers"]
	return(sharepoint_site_main,path_sharepoint_folder_main,path_sharepoint_folder_images,path_sharepoint_file_MAIN,sheet_name_en_corp,sheet_name_headers)
	
def server_config(department):
	return(base_local_path)	
	
#### -----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------


#### NEEDED TO USE TABLE RESOURCES IN LIBRARY
BASE_UTILS_PATH = os.path.abspath(os.path.join(os.path.dirname(__file__), '../../../CHR-UTILS FLASK TDS/FLASK-COMPONENTS'))
@app.route('/utils_static/<path:filename>')
def utils_static(filename):
    return send_from_directory(BASE_UTILS_PATH, filename)

### TEST ROUTE -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
@app.route('/')
def home():
    return "Hello, Flask! TEST TDS MANAGEMENT PORTAL"

### LANDING PAGE-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
@app.route('/<department>/<portal>')
def landing(department,portal):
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
			"url": url_for('sync_databases', department=department),
			"url_type": 'url'
		},
		{
			"type": "button",
			"label": "Translate Database",
			"url": url_for('translate', department=department),
			"url_type": 'url'
		},
		{
			"type": "dropdown",
			"id": f"generate{portal_type}",
			"label": f"Generate {portal_type}",
			"items": [
				{"label": "Generate Prototypes (WaterMark)", "url": url_for('generate_prototype_tds', department=department),"url_type": 'url'},
				{"label": "Generate Final Versions",  "url": url_for('generate_final_tds', department=department),"url_type": 'url'}
			]
		}
	]
	# config
	landing_page_config = {"logo": True,"actions": actions}
            
	return render_template(
        "HOME.html",
        title=f"{portal_type} Management Portal",
        subtitle="Choose an action below:",
        landing_page_config = landing_page_config
    )
    

    

### SYNC DATABASES-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
@app.route('/<department>/sync_databases')
def sync_databases(department):
    return "SYNCHRONISING DATASETS..."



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
@app.route('/translate')
def translate():
    return "TRANSLATIG..."


# 1. landing page for translation
# ~ @app.route('/translate')   
# ~ def translate():  ### this definition starts when clicking on 'Translate button' in TDS_PORTAL_FH.html    -> url above is used and html translate.html is shown
	# ~ ### CONFIG SHAREPOINT
	# ~ sharepoint_site_main,path_sharepoint_folder_main,path_sharepoint_folder_images,sheet_name_en_corp,sheet_name_headers = sharepoint_config(department)
	# ~ ### GET SHAREPOINT EN-CORP from MAIN EXCEL
	# ~ file_bytes = usharepoint.from_sharepoint_to_bytes(sharepoint_site_main, sharepoint_lib, path_sharepoint_folder, path_sharepoint_file_MAIN)
	# ~ df_en_corp = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,sheet_name=sheet_name_en_corp).astype(str)


	# ~ ### GET SHAREPOINT EN-CORP_headers from MAIN EXCEL
	# ~ file_bytes = usharepoint.from_sharepoint_to_bytes(sharepoint_site_main, sharepoint_lib, path_sharepoint_folder, path_sharepoint_file_MAIN)
	# ~ df_headers = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,sheet_name=sheet_name_headers).astype(str)

	# ~ df_for_translation = df_en_corp[df_en_corp['A_Status'] == '4-ready to translate']
	# ~ df_for_translation = df_for_translation[['A_Product_Name','A_Version','A_Status','A_Product_description']]
	# ~ df_for_translation = df_for_translation.to_dict(orient='records')
	# ~ df_languages = df_headers[['B_Language_country', 'PYTHON_iso']].rename(columns={'B_Language_country': 'name','PYTHON_iso': 'code'})
	# ~ languages = df_languages[['name', 'code']] 
	# ~ return render_template('TRANSLATE.html', data=df_for_translation, languages=languages.to_dict(orient='records'))

### GENERATE TDS--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
# 1. General function to download generated files
@app.route("/<department>/download_file/<filename>")
def download_file(filename,department):
	base_local_path = server_config(department)
	base_local_path=base_local_path.format(department=department)
	app.config["UPLOAD_FOLDER_PDF"] = base_local_path + '/TDS - PDF'
	print(base_local_path + '/TDS - PDF')
	return send_from_directory(app.config["UPLOAD_FOLDER_PDF"], filename)

# 2. landing page for prototype tds
@app.route('/<department>/generate_prototype_tds') ### this definition starts when clicking on 'generate_prototype_tds button' in TDS_PORTAL_FH.html    -> url above is used and html GENERATE_PROTOTYPE_TDS.html is shown
def generate_prototype_tds(department):
	portal = session.get("portal", "")[:3]
	### CONFIG SHAREPOINT
	sharepoint_site_main,path_sharepoint_folder_main,path_sharepoint_folder_images,path_sharepoint_file_MAIN,sheet_name_en_corp,sheet_name_headers = sharepoint_config(department,portal)
	path_sharepoint_file_MAIN=path_sharepoint_file_MAIN.format(department=department)
	### GET SHAREPOINT EN-CORP from MAIN EXCEL
	file_bytes = usharepoint.from_sharepoint_to_bytes(sharepoint_site_main, sharepoint_lib, path_sharepoint_folder_main, path_sharepoint_file_MAIN)
	df_en_corp = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,sheet_name=sheet_name_en_corp).astype(str)
	### GET SHAREPOINT EN-CORP_headers from MAIN EXCEL
	file_bytes = usharepoint.from_sharepoint_to_bytes(sharepoint_site_main, sharepoint_lib, path_sharepoint_folder_main, path_sharepoint_file_MAIN)
	df_headers = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,sheet_name=sheet_name_headers).astype(str)
                                                                                                          
	columns = {"A_Product_Name": "Product Name","A_Product_description": "Product Description","A_Status": "Status","A_SEQUENCE":"Batch","A_Version": "TDS Version","A_Template": "TDS Template"}
	df_for_prototypes = df_en_corp[list(columns.keys())]
	df_for_prototypes = df_for_prototypes.to_dict(orient='records')
	
	header_config = {"block_header": "PROTOTYPE TDS GENERATION","header_back": True,"header_home": True}
	
	return render_template('GENERATE_PROTOTYPE - Copy.html', header_config=header_config, data=df_for_prototypes, columns=columns,  department = department)

# 3. Generation Function	
@app.route("/<department>/generation_prototypes", methods=["POST"])                                      	                           ### this url is consulted when clicking on a generate button in GENERATE_PROTOTYPE_TDS.html  -> def below starts and GENERATED.html is shown
def generation_prototypes(department):
	try:
		### CONFIG SHAREPOINT
		sharepoint_site_main,path_sharepoint_folder_main,path_sharepoint_folder_images,path_sharepoint_file_MAIN,sheet_name_en_corp,sheet_name_headers = sharepoint_config(department,portal)
		path_sharepoint_file_MAIN=path_sharepoint_file_MAIN.format(department=department)
		### GET SHAREPOINT EN-CORP from MAIN EXCEL
		file_bytes = usharepoint.from_sharepoint_to_bytes(sharepoint_site_main, sharepoint_lib, path_sharepoint_folder_main, path_sharepoint_file_MAIN)
		df_en_corp = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,sheet_name=sheet_name_en_corp).astype(str)
		### GET SHAREPOINT EN-CORP_headers from MAIN EXCEL
		file_bytes = usharepoint.from_sharepoint_to_bytes(sharepoint_site_main, sharepoint_lib, path_sharepoint_folder_main, path_sharepoint_file_MAIN)
		df_headers = u.from_bytes_to_dataframe_2(file_bytes, skiprows=1, header=0, dtype=None,sheet_name=sheet_name_headers).astype(str)
		
		### GET SELECTED PRODUCTS
		data = request.get_json()
		selected_products = data.get('ids', [])
		selected_products = [p for p in selected_products if p is not None]
		print(f"\n=== GENERATE PROTOTYPES for {department.upper()} ===")
		print(f"Number of TDS to be generated: {len(selected_products)}")
		print(f"Selected products: {selected_products}\n")
		
		### GENERATE PDF AND WORD FILES
		generated_files  = generate_prototype.generate_tds_prototype(department,df_en_corp,df_headers,selected_products, usharepoint, sharepoint_site_main, sharepoint_lib,path_sharepoint_folder_main,path_sharepoint_folder_images)
		df_generated_files = pd.DataFrame(generated_files) 
		
		columns = {col: col.title() for col in df_generated_files.columns}
		df_generated_files = df_generated_files[list(columns.keys())]
		df_generated_files = df_generated_files.to_dict(orient='records')
		button_column = {'label': 'Actions','text': 'Download PDF','url': lambda row: url_for('download_file', department=department, filename=row['pdf'])}
		return render_template('GENERATE_PROTOTYPE_GENERATED.html', data=df_generated_files, columns=columns, button_column = button_column, department = department, portal = portal)
	
	### ON A FAILURE
	except generate_prototype.TDSGenerationError as e:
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
	
	generated_list = "<ul>" + "".join(f"<li>{f['product']} (PDF: {f['pdf']}, Word: {f['word']})</li>" for f in generated_files) + "</ul>" if generated_files else "None"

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
			
	return render_template("GENERATE_PROTOTYPE_ERROR.html", message=html, department = department)   
    
    
    
    
    
    
    
    
    
    
    
    
    
    

@app.route('/generate_final_tds')
def generate_final_tds():
    return "Generating final versions..."


	
	
	
	
	
	
	
	
	
	
	
	
	
	
	
	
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
