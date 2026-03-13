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
import helper_functions_TDS_GENERATION_PROTOTYPE
import helper_functions_RENDER_TEMPLATES

database_values = pd.read_excel(".\\database_values.xlsx")
database_values = database_values.astype(str)
database_headers = pd.read_excel(".\\database_headers.xlsx")
database_headers = database_headers.astype(str)

#['MIDA MEMCARE 503', 'MIDA MEMCARE 516', 'MIDA FOAM 169 FR', 'MIDA SAN 327 BF', 'MIDA SAN 311 KZ']
#helper_functions_TDS_GENERATION_FINAL.generate_tds_final('FOOD HYGIENE','TDS PORTAL','ES', database_values, database_headers, ['MIDA MEMCARE 503'], us,'christeyns.sharepoint.com:/sites/TDSCREATION','Documents','General/FOOD HYGIENE/TDS FOOD HYGIENE','General/FOOD HYGIENE/IMAGES_picto-graph-logo',[])


df_en_corp = pd.read_excel(".\\df_en_corp.xlsx")
df_en_corp = df_en_corp.astype(str)
df_headers = pd.read_excel(".\\df_headers.xlsx")
df_headers = df_headers.astype(str)

list = ['MIDA FOAM 165 UD', 'MIDA FOAM 150 AF', 'MIDA FLOW 210 FL', 'TBF 300', 'MIDA ENZY 1003', 'MIDA FLOW 112 NP', 'MIDA FLOW 101 DV', 'MIDA FLOW 127 NA', 'MIDA FLOW 123 KS', 'MIDA FLOW 123 KS update', 'MIDA SAN 327 BF', 'MIDA FLOW 110 CT', 'MIDA FLOW 115 MS', 'MIDA FOAM 169 FR', 'MIDA FLOW 1280 FF']
#helper_functions_TDS_GENERATION_PROTOTYPE.generate_tds_prototype('FOOD HYGIENE','TDS PORTAL', df_en_corp, df_headers, list, us,'christeyns.sharepoint.com:/sites/TDSCREATION','Documents','General/FOOD HYGIENE/TDS FOOD HYGIENE','General/FOOD HYGIENE/IMAGES_picto-graph-logo')

df_en_corp = pd.read_excel(".\\database_values3.xlsx")
df_en_corp = df_en_corp.astype(str)
df_headers = pd.read_excel(".\\database_headers3.xlsx")
df_headers = df_headers.astype(str)

list = ['MIDA FOAM 2993 GJ']
helper_functions_TDS_GENERATION_PROTOTYPE.generate_tds_prototype('FOOD HYGIENE','TDS PORTAL', df_en_corp, df_headers, list, us,'christeyns.sharepoint.com:/sites/TDSCREATION','Documents','General/FOOD HYGIENE/TDS FOOD HYGIENE','General/FOOD HYGIENE/IMAGES_picto-graph-logo')
