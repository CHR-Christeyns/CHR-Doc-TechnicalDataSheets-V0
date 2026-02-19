### IMPORT PACKAGES
import os
import sys
import pandas as pd
from docxtpl import InlineImage
from docx.shared import Mm
sys.path.insert(0,"..\\")
sys.path.insert(0,"C:\\DEV GITHUB ET\\UTILS\\4.0")
import utils_sharepoint as us
import helper_functions_TDS_GENERATION_FINAL
import helper_functions_RENDER_TEMPLATES

database_values = pd.read_excel(".\\database_values.xlsx")
database_values = database_values.astype(str)
database_headers = pd.read_excel(".\\database_headers.xlsx")
database_headers = database_headers.astype(str)

#['MIDA MEMCARE 503', 'MIDA MEMCARE 516', 'MIDA FOAM 169 FR', 'MIDA SAN 327 BF', 'MIDA SAN 311 KZ']
helper_functions_TDS_GENERATION_FINAL.generate_tds_final('FOOD HYGIENE','TDS PORTAL','ES', database_values, database_headers, ['MIDA MEMCARE 503'], us,'christeyns.sharepoint.com:/sites/TDSCREATION',
 'Documents',
 'General/FOOD HYGIENE/TDS FOOD HYGIENE',
 'General/FOOD HYGIENE/IMAGES_picto-graph-logo',
 [])