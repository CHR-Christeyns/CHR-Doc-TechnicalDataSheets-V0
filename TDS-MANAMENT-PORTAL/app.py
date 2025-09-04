# This is the MAIN application file For the TDS_GENERATION
# The app contains the following components:
# - Christeyns-landing-page
# - Christeyns-Base

### IMPORT PACKAGES
from flask import Flask, render_template, request, send_from_directory,url_for
from jinja2 import ChoiceLoader, FileSystemLoader
import sys
import os.path
import subprocess
import warnings

warnings.filterwarnings('ignore')
warnings.simplefilter(action="ignore")

### SET UP APP
basedir = os.path.abspath(os.path.dirname(__file__))    #define path
local_templates = os.path.join(os.path.dirname(__file__), "templates")
shared_base = os.path.join("..", "..", "..", "CHR-UTILS", "FLASK-COMPONENTS", "FLASK-BASE")
shared_landing_page = os.path.join("..", "..", "..", "CHR-UTILS", "FLASK-COMPONENTS", "FLASK-LANDING-PAGE")
shared_success_page = os.path.join("..", "..", "..", "CHR-UTILS", "FLASK-COMPONENTS", "FLASK-SUCCESS")

app = Flask(__name__, static_folder="static")

### TELL FLASK TO CHECK FOR TEMPLATES ON ALL THOSE LOCATIONS
app.jinja_loader = ChoiceLoader([
    FileSystemLoader(local_templates),
    FileSystemLoader(shared_base),
    FileSystemLoader(shared_landing_page),
    FileSystemLoader(shared_success_page),
])

#### DEFINE BRANCH
subprocess.run(["git", "config", "--global", "--add", "safe.directory", "*"], check=True) #everyone can pull from every directory
branch = subprocess.check_output( ["git", "rev-parse", "--abbrev-ref", "HEAD"], universal_newlines=True).strip()
print(branch)

#### BRANCH SETUP + DEPARTMENT CONFIGS	
if branch == "DEV":
    sys.path.insert(0, '..\\..\\..\\CHR-UTILS')
    sharepoint_lib = "Documents"
    CONFIG = {
        "default": {
            "sharepoint_site_main": "christeyns.sharepoint.com:/sites/TDSCREATION",
            "sharepoint_site_translation": "christeyns.sharepoint.com:/sites/TDSCREATION",
            "path_sharepoint_folder_main": r"General/{department}/TDS {department}",
            "path_sharepoint_folder_images": r"General/{department}/IMAGES_picto-graph-logo",
        }
    }

elif branch == "PROD":
    sys.path.insert(0, '..\\..\\..\\CHR-UTILS')
    sharepoint_lib = "Documents"
    CONFIG = {
        "departments": {
            "FOOD HYGIENE": {
                "sharepoint_site_main": "christeyns.sharepoint.com:/sites/CorporateFoodHygiene-TDS",
                "sharepoint_site_translation": "christeyns.sharepoint.com:/sites/TDSCorporateFoodHygiene-countrychecks",
                "path_sharepoint_folder_main": "General/TDS FOOD",
                "path_sharepoint_folder_images": "General/IMAGES_picto-graph-logo",
            },
            "TEXTILE CARE": {
                "sharepoint_site_main": "christeyns.sharepoint.com:/sites/CorporateTextileCare-TDS",
                "sharepoint_site_translation": "christeyns.sharepoint.com:/sites/TDSCorporatetextile-countrychecks",
                "path_sharepoint_folder_images": "TDS_TEXTILE/General/IMAGES_picto-graph-logo",
            },
        }
    }

import utils_sharepoint as usharepoint


#### DEFINE PATHS
data_dir = os.getenv("DATASETS")
base_local_path = data_dir + r"\MASTER DATA\MARKETING_PROJECTS\TDS-MANAGEMENT-PORTAL\{department}"


#### NEEDED TO USE TABLE RESOURCES IN LIBRARY
BASE_UTILS_PATH = os.path.abspath(os.path.join(os.path.dirname(__file__), '../../../CHR-UTILS/FLASK-COMPONENTS'))
@app.route('/utils_static/<path:filename>')
def utils_static(filename):
    return send_from_directory(BASE_UTILS_PATH, filename)




@app.route('/')
def home():
    return "Hello, Flask! TEST TDS MANAGEMENT PORTAL"


@app.route('/<department>/TDS PORTAL')
def landing(department):
	actions = [
        {
            "type": "dropdown",
            "id": "syncdatabase",
            "label": "Sync Databases",
            "items": [
                {"label": "Sync SharePoint Folder", "url": url_for('sync_sharepoint_folder', department=department)},
                {"label": "Sync DB Products", "url": url_for('sync_db_products', department=department)}
            ]
        },
        {
            "type": "button",
            "label": "Translate Database",
            "url": url_for('translate', department=department)
        },
        {
            "type": "dropdown",
            "id": "generateTds",
            "label": "Generate TDS",
            "items": [
                {"label": "Generate Prototypes (WaterMark)", "url": url_for('generate_prototype_tds', department=department)},
                {"label": "Generate Final Versions",  "url": url_for('generate_final_tds', department=department)}
            ]
        }
    ]
	
            
	return render_template(
        "landingpage.html",
        title="TDS Management Portal",
        subtitle="Choose an action below:",
        logo="CHR-ICON.png",
        actions=actions,
    )
    

### SYNC DATABASES-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
@app.route('/<department>/sync_sharepoint_folder')
def sync_sharepoint_folder(department): 
	dep_config = None

	if branch == "DEV":
		dep_config = CONFIG["default"]
	elif branch == "PROD":
		dep_config = CONFIG["departments"].get(department.upper())

	if not dep_config:
		abort(404, f"No config found for department: {department}")
    
	sharepoint_site_main = dep_config["sharepoint_site_main"]
	path_sharepoint_folder_main = dep_config["path_sharepoint_folder_images"].format(department=department)
	path_sharepoint_folder_images = dep_config["path_sharepoint_folder_images"].format(department=department)
            
	usharepoint.download_sharepoint_folder(sharepoint_site_main, sharepoint_lib, path_sharepoint_folder_main, base_local_path)   
	usharepoint.download_sharepoint_folder(sharepoint_site_main, sharepoint_lib, path_sharepoint_folder_images, base_local_path+'\IMAGES')  
	return render_template(
		'success.html',
		title="Folder Synced Successfully!",
		message=(
			f"SharePoint folder: {path_sharepoint_folder} - Local folder: {base_local_path}\n"
			f"SharePoint folder: {path_sharepoint_folder_images} - Local folder: {images_path}"
		)
	)
	
	
	
@app.route('/sync_db_products')
def sync_db_products():
    return "Syncing DB Products..."

@app.route('/translate')
def translate():
    return "Translating database..."

@app.route('/generate_prototype_tds')
def generate_prototype_tds():
    return "Generating prototypes..."

@app.route('/generate_final_tds')
def generate_final_tds():
    return "Generating final versions..."

### HOME ->  URL: http://grafana.christeyns.com:3101/TDS_PORTAL_FH
@app.route('/TDS_PORTAL_FH')        
def TDS_PORTAL_FH(): 
	 return render_template('TDS_PORTAL_FH.html')    
	 
	
