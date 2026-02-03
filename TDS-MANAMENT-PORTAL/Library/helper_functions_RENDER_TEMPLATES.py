### IMPORT PACKAGES
import os
import sys
from docxtpl import InlineImage
from docx.shared import Mm


### DEPARTMENT FUNCTIONS
# === FOOD HYGIENE ===
def render_template_TDS_FOOD_HYGIENE(index_1, language, selected_lang, df_selected_products, doc, usharepoint, sharepoint_site, sharepoint_lib, path_sharepoint_folder_images):
	print('Start rendering template')
	print('...')

	content_language = {}	
	content_language['lang'] = language
	
	# Fill in paragraph titles in template
	for index_2 in selected_lang.index :
		content_headers = {}
		for column in selected_lang.columns:    # Each column is a paragraph title in the template
			content_headers[column] = []
			value = selected_lang[column].loc[index_2]
			if value == "":
				continue
			if "|" in value:
				for fields in value.split("|"):
					if fields == "":
						pass
					else:
						content_headers[column].append({"_X0X10x1":fields.lstrip().rstrip()}) #this one is super important - we need to remove trailing newlines and leading whitespaces.  
			if "|" not in value:			   	
				content_headers[column] = value     # Dictionary with paragraph tamplate titles and their actual content
				
	# Fill in paragraphs in template
	content_values = {}
	tables = {}
	for column in df_selected_products.columns:
		value = df_selected_products[column].loc[index_1]
		if value == "":
			content_values[column] = ""
		elif 'table' in column.lower():
			if value == "-":
				tables[f"headers_{column}"] = []
			else:
				headers = []
				lines = []
				for i, field in enumerate(value.split("|")):
					if i == 0:
						pass
					elif i == 1:
						if field:
							headers = eval(field)  # Safely convert the string into a list
					else:
						if field:
							field_list = eval(field)  # Safely convert the string into a list
							lines.append(field_list)
				tables[f"headers_{column}"] = headers
				tables[f"lines_{column}"] = {'l': lines}
						
		else:
			content_values[column] = []
			if "|" in value:
				for fields in value.split("|"):
					if fields == "":
						pass
					else:
						content_values[column].append({"_X0X10x1":fields.lstrip().rstrip()}) #this one is super important - we need to remove trailing newlines and leading whitespaces. 				
				
			if 'A_application_method_PICTOGRAM' in column:
				path_sharepoint_folder_PICTOGRAMS = f"{path_sharepoint_folder_images}/2B_PICTOGRAM/{language}"
				# Get all pictogram filenames in SharePoint folder
				folder_items = usharepoint.connect_to_sharepoint_folder(sharepoint_site, sharepoint_lib, path_sharepoint_folder_PICTOGRAMS)
				PICTO_FROM_EXCEL = [line.strip()for line in value.splitlines()if line.strip()]
				PICTOLIST = [os.path.splitext(item["name"])[0] for item in folder_items["value"] if item["name"].lower().endswith(".png")]

				#PICTOLIST2 = [x[:-4] for x in PICTOLIST1]
				PICTOITEM = [PICTO for PICTO in PICTO_FROM_EXCEL  if(PICTO in PICTOLIST)]
				PICTOEMPTY = [PICTO for PICTO in PICTOLIST if(PICTO not in PICTO_FROM_EXCEL)]
				for PICTO in PICTOEMPTY:
					content_values[PICTO] = ""
				PICTO_IMAGES = []
				for PICTO in PICTOITEM:
					image_name = f"{PICTO}.png"
					image_stream = usharepoint.from_sharepoint_to_bytes(sharepoint_site, sharepoint_lib, path_sharepoint_folder_PICTOGRAMS, image_name)
					PICTO_IMAGES.append(InlineImage(doc, image_stream, width=Mm(25)))
				content_values['PICTO'] = PICTO_IMAGES
						
			if 'A_CONDUCTIVITY_graph' in column:
				path_sharepoint_folder_GRAPHS = f"{path_sharepoint_folder_images}/4C_GRAPH CONDUCTIVITY"
				# Get all graph filenames in SharePoint folder
				folder_items = usharepoint.connect_to_sharepoint_folder(sharepoint_site, sharepoint_lib, path_sharepoint_folder_GRAPHS)
				GRAPHLIST = [os.path.splitext(item["name"])[0] for item in folder_items["value"] if item["name"].lower().endswith(".jpg")]
				GRAPHITEM = [GRAPH for GRAPH in GRAPHLIST if(GRAPH in value)]
				GRAPHEMPTY = [GRAPH for GRAPH in GRAPHLIST if(GRAPH not in value)]
				for GRAPH in GRAPHEMPTY:
					content_values[GRAPH] = ""
				GRAPH_IMAGES = []
				for GRAPH in GRAPHITEM:
					image_name = f"{GRAPH}.jpg"
					image_stream = usharepoint.from_sharepoint_to_bytes(sharepoint_site, sharepoint_lib, path_sharepoint_folder_GRAPHS, image_name)
					GRAPH_IMAGES.append(InlineImage(doc, image_stream, width=Mm(85)))
				content_values['GRAPH'] = GRAPH_IMAGES
												 
			if "|" not in value:
				content_values[column] = value
				
	content_values.update(content_headers)
	content_values.update(tables)
	content_values.update(content_language)
	doc.render(content_values)		
	print('Rendering finished')
	return(doc)


									
def render_template_PIS_FOOD_HYGIENE(index_1, language, selected_lang, df_selected_products, doc, usharepoint, sharepoint_site, sharepoint_lib, path_sharepoint_folder_images):
    print("RENDER TEMPLATES FOR PIS FOOD HYGIENE")

# === FOOD HYGIENE AGRI ===
def render_template_TDS_FOOD_HYGIENE_AGRI(index_1,language,selected_lang,df_selected_products,doc,usharepoint,sharepoint_site, sharepoint_lib,path_sharepoint_folder_images):
	print('Start rendering template')
	print('...')
	
	content_language = {}	
	content_language['lang'] = language

	# Fill in paragraph titles in template
	for index_2 in selected_lang.index :
		content_headers = {}
		for column in selected_lang.columns:    # Each column is a paragraph title in the template
			content_headers[column] = []
			value = selected_lang[column].loc[index_2]
			if value == "":
				continue
			if "|" in value:
				for fields in value.split("|"):
					if fields == "":
						pass
					else:
						content_headers[column].append({"_X0X10x1":fields.lstrip().rstrip()}) #this one is super important - we need to remove trailing newlines and leading whitespaces.  
			if "|" not in value:			   	
				content_headers[column] = value     # Dictionary with paragraph tamplate titles and their actual content
				
	# Fill in paragraphs in template
	content_values = {}
	tables = {}
	for column in df_selected_products.columns:
		value = df_selected_products[column].loc[index_1]
		if value == "":
			content_values[column] = ""
		elif 'table' in column.lower():
			if value == "-":
				tables[f"headers_{column}"] = []
			else:
				headers = []
				lines = []
				for i, field in enumerate(value.split("|")):
					if i == 0:
						pass
					elif i == 1:
						if field:
							headers = eval(field)  # Safely convert the string into a list
					else:
						if field:
							field_list = eval(field)  # Safely convert the string into a list
							lines.append(field_list)
				tables[f"headers_{column}"] = headers
				tables[f"lines_{column}"] = {'l': lines}
						
		else:
			content_values[column] = []
			if "|" in value:
				for fields in value.split("|"):
					if fields == "":
						pass
					else:
						content_values[column].append({"_X0X10x1":fields.lstrip().rstrip()}) #this one is super important - we need to remove trailing newlines and leading whitespaces. 				
				
			if 'A_application_method_PICTOGRAM' in column:
				path_sharepoint_folder_PICTOGRAMS = f"{path_sharepoint_folder_images}/2B_PICTOGRAM/{language}"
				# Get all pictogram filenames in SharePoint folder
				folder_items = usharepoint.connect_to_sharepoint_folder(sharepoint_site, sharepoint_lib, path_sharepoint_folder_PICTOGRAMS)
				PICTO_FROM_EXCEL = [line.strip()for line in value.splitlines()if line.strip()]
				PICTOLIST = [os.path.splitext(item["name"])[0] for item in folder_items["value"] if item["name"].lower().endswith(".png")]

				#PICTOLIST2 = [x[:-4] for x in PICTOLIST1]
				PICTOITEM = [PICTO for PICTO in PICTO_FROM_EXCEL  if(PICTO in PICTOLIST)]
				PICTOEMPTY = [PICTO for PICTO in PICTOLIST if(PICTO not in PICTO_FROM_EXCEL)]
				for PICTO in PICTOEMPTY:
					content_values[PICTO] = ""
				PICTO_IMAGES = []
				for PICTO in PICTOITEM:
					image_name = f"{PICTO}.png"
					image_stream = usharepoint.from_sharepoint_to_bytes(sharepoint_site, sharepoint_lib, path_sharepoint_folder_PICTOGRAMS, image_name)
					PICTO_IMAGES.append(InlineImage(doc, image_stream, width=Mm(25)))
				content_values['PICTO'] = PICTO_IMAGES
						
								 
			if "|" not in value:
				content_values[column] = value
				
	content_values.update(content_headers)
	content_values.update(tables)
	content_values.update(content_language)
	doc.render(content_values)		
	print('Rendering finished')
	return(doc)


def render_template_PIS_FOOD_HYGIENE_AGRI(index_1, language, selected_lang, df_selected_products, doc, usharepoint, sharepoint_site, sharepoint_lib, path_sharepoint_folder_images):
    print("RENDER TEMPLATES FOR PIS FOOD HYGIENE AGRI")
    
    
    
# === PROF. HYGIENE ===
def render_template_TDS_PROF_HYGIENE(index_1, language, selected_lang, df_selected_products, doc, usharepoint, sharepoint_site, sharepoint_lib, path_sharepoint_folder_images):
    print("RENDER TEMPLATES FOR TDS PROF. HYGIENE")

def render_template_PIS_PROF_HYGIENE(index_1, language, selected_lang, df_selected_products, doc, usharepoint, sharepoint_site, sharepoint_lib, path_sharepoint_folder_images):
    print("RENDER TEMPLATES FOR PIS PROF. HYGIENE")


# === TEXTILE CARE ===
def render_template_TDS_TEXTILE_CARE(index_1, language, selected_lang, df_selected_products, doc, usharepoint, sharepoint_site, sharepoint_lib, path_sharepoint_folder_images):
    print("RENDER TEMPLATES FOR TDS TEXTILE CARE")

def render_template_PIS_TEXTILE_CARE(index_1, language, selected_lang, df_selected_products, doc, usharepoint, sharepoint_site, sharepoint_lib, path_sharepoint_folder_images):
    print("RENDER TEMPLATES FOR PIS TEXTILE CARE")


# === LIFE SIENCE ===
def render_template_TDS_LIFE_SIENCE(index_1, language, selected_lang, df_selected_products, doc, usharepoint, sharepoint_site, sharepoint_lib, path_sharepoint_folder_images):
    print("RENDER TEMPLATES FOR TDS LIFE SIENCE")

def render_template_PIS_LIFE_SIENCE(index_1, language, selected_lang, df_selected_products, doc, usharepoint, sharepoint_site, sharepoint_lib, path_sharepoint_folder_images):
    print("RENDER TEMPLATES FOR PIS LIFE SIENCE")
