
### IMPORT PACKAGES
import pythoncom
from openpyxl import load_workbook
import pandas as pd
from docxtpl import DocxTemplate, InlineImage
import markdown2  
from docx.shared import Mm
from win32com import client
import win32api
import win32com.client

import sys
import os
import requests
import inspect
from docx import Document

import warnings
warnings.filterwarnings('ignore')

sys.path.insert(0, 'C:\\Python Scripts\\utils')   
import utils 
import utils_sharepoint
import os
data_dir = os.getenv("DATASETS")

### PATHS
path_1 = data_dir + "/MKT_TDS_SYNC/FOOD HYGIENE"
path_2 = data_dir + "/MKT_TDS_SYNC/FOOD HYGIENE/IMAGES"


### SHAREPOINT CONFIGURATION
#sharepoint_site = "christeyns.sharepoint.com:/sites/TDSCREATION"
sharepoint_site = "christeyns.sharepoint.com:/sites/CorporateFoodHygiene-TDS:"
sharepoint_lib = 'Documents'
path_sharepoint_folder = 'General/TDS FOOD'

### DEFINITIONS
def find(dfname, columname, value):
    found = dfname.loc[dfname[columname].str.lower() == value.lower()]
    return found

class TDSGenerationError(Exception):
    def __init__(self, message, failed_product, generated_files):
        super().__init__(message)
        self.failed_product = failed_product
        self.generated_files = generated_files

def apply_subscripts(doc_path, replacements):
    """Finds and replaces specific text with subscript formatting while preserving the original style."""
    
    doc = Document(doc_path)

    def process_text(paragraph):
        for search_text in replacements.keys():
            if search_text in paragraph.text:
                new_runs = []
                for run in paragraph.runs:
                    if search_text in run.text:
                        parts = run.text.split(search_text)
                        for i, part in enumerate(parts):
                            # Keep normal text with original formatting
                            if part:
                                new_run = paragraph.add_run(part)
                                new_run.bold = run.bold
                                new_run.italic = run.italic
                                new_run.font.size = run.font.size
                                new_run.font.name = run.font.name
                                new_runs.append(new_run)

                            # Insert formatted subscript text
                            if i < len(parts) - 1:
                                base, sub = search_text[:-1], search_text[-1]  # Split "O2" into "O" and "2"
                                
                                # Keep base with original formatting
                                base_run = paragraph.add_run(base)
                                base_run.bold = run.bold
                                base_run.italic = run.italic
                                base_run.font.size = run.font.size
                                base_run.font.name = run.font.name
                                new_runs.append(base_run)

                                # Apply subscript to number
                                sub_run = paragraph.add_run(sub)
                                sub_run.bold = run.bold
                                sub_run.italic = run.italic
                                sub_run.font.size = run.font.size
                                sub_run.font.name = run.font.name
                                sub_run.font.subscript = True  # Apply subscript
                                new_runs.append(sub_run)

                # Clear existing runs and add the newly formatted ones
                paragraph.clear()
                for new_run in new_runs:
                    paragraph._element.append(new_run._element)

    # Process normal paragraphs
    for para in doc.paragraphs:
        process_text(para)

    # Process tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    process_text(para)

    # Save the modified document
    doc.save(doc_path)
    print(f"Updated document saved: {doc_path}")


def close_all_word_documents():
    pythoncom.CoInitialize()
    try:
        word_app = win32com.client.Dispatch("Word.Application")
        for doc in list(word_app.Documents):
            try:
                doc.Close(False)  # False = don't save changes
            except Exception as e:
                print(f"Error closing document: {e}")
        word_app.Quit()
        print("All Word documents closed and Word application quit.")
    except Exception as e:
        print(f"Error accessing Word: {e}")

### GENERATION SCRIPT
def generate_tds_prototype(database_values,database_headers,selected_products):
	close_all_word_documents
	language = 'EN-corp'
					
	# Get titles from selected language
	selected_lang = find(database_headers, 'B_Language_country', language)
	selected_lang = selected_lang.applymap(lambda x: x.upper() if isinstance(x, str) else x)

	# Loop over all products in seleced_products
	generated_files = []
	for product in selected_products:
		try:
			df_selected_products = find(database_values, 'A_Product_Name', product)

			for index_1 in df_selected_products.index:		
				print('\nTDS Creation: ',df_selected_products['A_Product_Name'][index_1]) 
				
				# Get Filename
				file_name = df_selected_products['A_filename'].loc[index_1]+"-WM.docx"
				
				# Get correct template
				template_name = df_selected_products['A_Template'].loc[index_1]+"-WM.docx"
				print('- Template: ',template_name)
				path_template = path_1 + '/word templates - JINJA/' + template_name
				doc = DocxTemplate(path_template)
				
				# Get language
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
							for i, field in enumerate(value.split("|")):   ##each row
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
							PICTOLIST = os.listdir(path_2+ "/2B_PICTOGRAM"+"/" + language)
							PICTOLIST = [x[:-4] for x in PICTOLIST]
							PICTOITEM = [PICTO for PICTO in PICTOLIST if(PICTO in value)]
							PICTOEMPTY = [PICTO for PICTO in PICTOLIST if(PICTO not in value)]
							for PICTO in PICTOEMPTY:
								content_values[PICTO] = ""
							PICTO_IMAGES = [InlineImage(doc, os.path.join(path_2, '2B_PICTOGRAM',language,str(PICTO) + ".png"), width=Mm(28))for PICTO in PICTOITEM]
							content_values['PICTO'] = PICTO_IMAGES
						
						if 'A_CONDUCTIVITY_graph' in column:
							GRAPHLIST = os.listdir(path_2+"/4C_GRAPH CONDUCTIVITY")
							GRAPHLIST = [x[:-4] for x in GRAPHLIST]
							GRAPHITEM = [GRAPH for GRAPH in GRAPHLIST if(GRAPH in value)]
							GRAPHEMPTY = [GRAPH for GRAPH in GRAPHLIST if(GRAPH not in value)]
							for GRAPH in GRAPHEMPTY:
								content_values[GRAPH] = ""
							GRAPH_IMAGES = [InlineImage(doc, os.path.join(path_2, '4C_GRAPH CONDUCTIVITY',str(GRAPH) + ".jpg"), width=Mm(85))for GRAPH in GRAPHITEM]
							content_values['GRAPH'] = GRAPH_IMAGES
							
						# ~ if 'A_extra_logo_pictogram' in column:
							# ~ LOGOLIST = os.listdir(path_2+"/12_LOGO")
							# ~ LOGOLIST = [x[:-4] for x in LOGOLIST]
							# ~ LOGOITEM = [LOGO for LOGO in LOGOLIST if(LOGO in value)]
							# ~ LOGOEMPTY = [LOGO for LOGO in LOGOLIST if(LOGO not in value)]
							# ~ for LOGO in LOGOEMPTY:
								# ~ content_values[LOGO] = ""
							# ~ LOGO_IMAGES = [InlineImage(doc, os.path.join(path_2, '12_LOGO',str(LOGO) + ".jpg"), width=Mm(25))for LOGO in LOGOITEM]
							# ~ content_values['LOGO'] = LOGO_IMAGES
							
								 
						if "|" not in value:
							content_values[column] = value
							
				content_values.update(content_headers)
				content_values.update(tables)
				content_values.update(content_language)
				doc.render(content_values)
					
				#Save file on server
				path_word = path_1 + '/TDS - WORD/' + file_name
				path_word_ = path_word
				doc.save(path_word)
				utils_sharepoint.to_sharepoint(path_1 + '/TDS - WORD/',sharepoint_site,sharepoint_lib, path_sharepoint_folder + '/STEP 3_en-corp-WM/word',[file_name])
				
				#Replace subscripts
				replacements = {"CO2": "CO₂","O2": "O₂","H2O": "H₂O","m2": "m²"}
				apply_subscripts(path_word, replacements)
				
				#Export to pdf
				file_name_pdf = file_name.replace(".docx", ".pdf")
				path_pdf = path_1 + '/TDS - PDF/' + file_name_pdf
				path_pdf_ = path_pdf
				try:
					pythoncom.CoInitialize()
					wdToPDF = win32com.client.DispatchEx("Word.Application")
					wdToPDF.Visible = False  # Run in the background
					wdFormatPDF = 17  # PDF format
					path_word = os.path.normpath(path_word)
					path_pdf = os.path.normpath(path_pdf)
					pdfCreate = wdToPDF.Documents.Open(path_word)
					pdfCreate.SaveAs(path_pdf, wdFormatPDF)
					pdfCreate.Close()
					print('Done')
					
					utils_sharepoint.to_sharepoint(path_1 + '/TDS - PDF/',sharepoint_site,sharepoint_lib, path_sharepoint_folder + '/STEP 3_en-corp-WM/pdf',[file_name_pdf])
				finally:
					# Make sure Word is properly closed
					if 'wdToPDF' in locals():
						try:
							wdToPDF.Quit()
						except Exception as e:
							print(f"Error while quitting Word: {e}")

			
			generated_files.append({"product": product,"pdf": os.path.basename(path_pdf_),"word": os.path.basename(path_word_)})
			print(generated_files)
		
		except Exception as e:
			raise TDSGenerationError(str(e), failed_product=product, generated_files=generated_files)
	print('-> That is all for the pdf generation')
	return(generated_files)
		
		

		
		
		
		
		
		
		
		
		
