### IMPORT PACKAGES
import os
import shutil
import subprocess
import docx
import pandas as pd
import re
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

#### DEFINITIONS
def copy_word_files(source_path,target_path):
    # CREATE DESTINATION FOLDER IF NOT EXISTS
	os.makedirs(target_path, exist_ok=True)

    # LOOP AND COPY WORD FILES
	for root, dirs, files in os.walk(source_path):
		for file in files:
			if file.lower().endswith(('.doc', '.docx'))and "en" in file.lower():
				src_file = os.path.join(root, file)
				dst_file = os.path.join(target_path, file)
                
                # Handle duplicate filenames by renaming
				if os.path.exists(dst_file):
					base, ext = os.path.splitext(file)
					count = 1
					while os.path.exists(dst_file):
						dst_file = os.path.join(target_path, f"{base}_{count}{ext}")
						count += 1
                
				shutil.copy2(src_file, dst_file)
    
	print("✅ All Word files copied successfully.")



def get_all_text(doc):

    # Collect normal paragraphs (excluding those inside text boxes)
    paragraphs = []
    for p in doc.paragraphs:
        # Skip if this paragraph is inside a text box
        if p._element.xpath("ancestor::w:txbxContent"):
            continue
        text = p.text.replace("\t", "").strip()
        if text:
            paragraphs.append(text)

    # Collect text from text boxes / shapes
    shape_texts = []
    for textbox in doc.element.findall(".//w:txbxContent", namespaces=doc.element.nsmap):
        texts_in_box = []
        for p in textbox.findall(".//w:p", namespaces=doc.element.nsmap):
            texts = [t.text for t in p.findall(".//w:t", namespaces=doc.element.nsmap) if t.text]
            if texts:
                texts_in_box.append("".join(texts))

        if texts_in_box:
            full_text = "\n".join(texts_in_box).strip()
            # Skip unwanted text boxes (case-insensitive match)
            if "application" in full_text.lower() and "french" in full_text.lower():
                continue
            # Or more generally, if you just want to exclude any textbox
            # containing the word "application" (in any language):
            # if "application" in full_text.lower():
            #     continue
            shape_texts.append(full_text)

    # Combine and remove duplicates while preserving order
    seen = set()
    all_text = []
    for t in shape_texts + paragraphs:
        if t not in seen:
            all_text.append(t)
            seen.add(t)

    return all_text
    
#### DEFINE DEPARTMENT
department = "LIFE SIENCE"

#### DEFINE FIXED PATHS
data_dir = os.getenv("DATASETS")
base_folder = data_dir + f'\MASTER DATA\MARKETING_PROJECTS\TDS-MANAGEMENT-PORTAL\{department}\GENERATE_EXCEL_DATABASE'
word_files_local_path = base_folder + '\WORD FILES - CURRENT TDS'
raw_sharepoint_local_path = base_folder + '\RAW SHAREPOINT - CURRENT TDS'

#### DEFINE BRANCH
subprocess.run(["git", "config", "--global", "--add", "safe.directory", "*"], check=True) #everyone can pull from every directory
branch = subprocess.check_output( ["git", "rev-parse", "--abbrev-ref", "HEAD"], universal_newlines=True).strip()
print(branch)

#### LOOP AND COPY CURRENT WORD FILES IN ONE FOLDER
# --- RUN ONCE THEN COMMENT OUT ---
#copy_word_files(raw_sharepoint_local_path,word_files_local_path)

#### LOOP OVER ALL FILES IN THE WORD FILES FOLDER
parts = ["FEATURES & BENEFITS", "PROPERTIES", "COMPOSITION", "APPLICATION","SAFETY AND PRECAUTIONS FOR USE ","REFERENCES","ALLEGATION"]  # <- define your parts here
db_products_list = []  # collect rows here

#### LOOP OVER ALL FILES IN THE WORD FILES FOLDER
for root, dirs, files in os.walk(word_files_local_path):
    for file in files:
        if not file.lower().endswith(('.docx', '.doc')):
            continue

        file_path = os.path.join(root, file)
        print(f"Processing file: {file_path}")

        doc = Document(file_path)
        result = get_all_text(doc)

        # --- Normalize all lines (strip + upper + remove extra spaces) ---
        normalized_result = [re.sub(r'\s+', ' ', line.strip()).upper() for line in result]

        # --- Build section index (exact match only) ---
        indexer = {}
        counts = {}  # to track duplicates like APPLICATION_2
        for i, line in enumerate(normalized_result):
            for part in parts:
                normalized_part = re.sub(r'\s+', ' ', part.strip()).upper()
                if line == normalized_part:  # exact match only!
                    if part in counts:
                        counts[part] += 1
                        indexer[f"{part}_{counts[part]}"] = i
                    else:
                        counts[part] = 1
                        indexer[part] = i
                    break  # stop checking other parts for this line

        if not indexer:
            print(f"⚠️ No recognized sections in {file}")
            continue

        # --- Sort by appearance ---
        data = pd.DataFrame.from_dict(indexer, orient='index', columns=['index']).sort_values('index')

        # --- Extract basic info ---
        product_name = result[0] if len(result) > 0 else ""
        product_desc = result[1] if len(result) > 1 else ""
        product_appl = result[2] if len(result) > 2 else ""

        row = {
            'A_FILE_NAME': file,
            'A_PRODUCT_NAME': product_name,
            'A_PRODUCT_DESCRIPTION': product_desc,
            'A_PRODUCT_APPLICATION': product_appl
        }

        # --- Extract section text ---
        for i, part in enumerate(data.index):
            start = data.loc[part, 'index'] + 1
            end = data['index'].iloc[i + 1] if i + 1 < len(data) else len(result)
            lines = [f"| {line}" for line in result[start:end] if line.strip()]
            row[part] = "\n".join(lines)

        db_products_list.append(row)

# Combine into DataFrame
db_products = pd.DataFrame(db_products_list)


# Save Excel file

excel_path = os.path.join(base_folder, "db_products.xlsx")
db_products.to_excel(excel_path, index=False)

print(f"✅ Excel file saved at: {excel_path}")

x=y


for root, dirs, files in os.walk(word_files_local_path):
    for file in files:
        if not file.lower().endswith(('.docx', '.doc')):
            continue  # skip non-Word files

        file_path = os.path.join(root, file)
        print(f"Processing file: {file_path}")

        # Open document
        doc = docx.Document(file_path)
        result = [p.text for p in doc.paragraphs]
        print(result)
        result = [p.text.replace("\t", "").strip() for p in doc.paragraphs]
        result = list(filter(None, result))  # remove empties
        print(result)

        # Build section index
        indexer = {part: result.index(part) for part in parts if part in result}
        if not indexer:
            print(f"⚠️ No recognized sections in {file}")
            continue

        data = pd.DataFrame.from_dict(indexer, orient='index', columns=['index']).sort_values('index')

        # Extract basic info safely
        product_name = result[0]
        product_desc = result[1]
        product_appl = result[2]

        # Build row dict
        row = {'A_FILE_NAME': file, 'A_PRODUCT_NAME': product_name, 'A_PRODUCT_DESCRIPTION': product_desc,'A_PRODUCT_APPLICATION': product_appl}

        # Extract text between each section
        for i, part in enumerate(data.index):
            start = data.loc[part, 'index'] + 1
            end = data['index'].iloc[i + 1] if i + 1 < len(data) else len(result)
            lines = [f"- {line}" for line in result[start:end] if line]
            row[part] = "\n".join(lines)

        # Add to list
        db_products_list.append(row)

# Combine all rows into one DataFrame
db_products = pd.DataFrame(db_products_list)

# Save Excel file

excel_path = os.path.join(base_folder, "db_products.xlsx")
db_products.to_excel(excel_path, index=False)

print(f"✅ Excel file saved at: {excel_path}")



# ~ import docx
# ~ import glob, os
# ~ import pandas as pd

# ~ parts = {"Application","Properties","Use instructions","Composition according EC-directive","Physico-chemical properties","Environment","Safety and transport","Storage","Packaging"}
# ~ db_products = pd.DataFrame() 


# ~ # scans all files.

# ~ for file in glob.glob("*.docx"):
    # ~ print("opening file: "+file)
    # ~ doc = docx.Document(file)
    # ~ result = [p.text for p in doc.paragraphs]
    # ~ #print(result)
    # ~ indexer = {}

    # ~ for part in parts:
        # ~ if part in result:
            # ~ indexer[part] = result.index(part)
        # ~ else:
            # ~ pass

    # ~ data = pd.DataFrame.from_dict(indexer, orient='index')
    # ~ data = data.rename(columns={0:'index'})
    # ~ data = data.sort_values('index', ascending=True)

    # ~ for x in range(len(data)-1):
        # ~ write_out = str()
        # ~ db_products.loc[result[1],'Product Description'] = result[2]
        # ~ if x < len(data)-1:
            # ~ result_list = result[data['index'][x]+1:data['index'][x+1]-1]
            # ~ for line in result_list:
                # ~ if line is not '':
                    # ~ write_out = write_out+'- '+line+' \n'
                # ~ else:
                    # ~ pass
            # ~ db_products.loc[result[1],result[data['index'][x]]] = str(write_out)

        # ~ elif x == len(data)-1:
            # ~ result_list = result[data['index'][x]+1:result.index(result[-1])]

            # ~ for line in result_list:
                # ~ if line is not '':
                    # ~ write_out = write_out+'- '+line+' \n'
                # ~ else:
                    # ~ pass
        
            # ~ db_products.loc[result[1],result[data['index'][x]]] = str(write_out)
            

# ~ db_products.to_excel('db_products.xls')   
        
        
        
    
# ~ #Import packages

# ~ import docx
# ~ import pandas as pd

# ~ df=pd.DataFrame()

# ~ path_to_file='C:\\Users\\marjolein.saelens\\Christeyns\\RD - DI - General\\Projecten\\RD - DT - 12 - Populating a Word Document\\Cole & Wilson\\TDS-en (old)\\CW TDS GREEN´R Stain Wash Power .docx'
# ~ doc = docx.Document(path_to_file)
# ~ for para in doc.paragraphs:
	# ~ print(para.text)
	# ~ text=pd.Series([para.text])
	# ~ df = pd.concat([df, text], axis=1)
# ~ print(df)

	
# ~ File_name = 'C:\\Users\\marjolein.saelens\\Christeyns\\RD - DI - General\\Projecten\\RD - DT - 12 - Populating a Word Document\\Cole & Wilson\\TDS-en (old)\\DATABAS_C&W.xlsx'
# ~ writer = pd.ExcelWriter(File_name, engine='xlsxwriter')
# ~ for row in df:
	# ~ df.to_excel(writer, sheet_name='en', startrow=1, startcol=1,index=False, header=False)
	# ~ book = writer.book
	# ~ sheet = writer.sheets['en']
# ~ writer.save()

    
    
    
    
    
# ~ import docx
# ~ import glob, os
# ~ import pandas as pd
# ~ import openpyxl
# ~ from openpyxl import load_workbook

# ~ #Different languages: EN - corporate, EN - UK, EE, ES, DK, PT , PL , FR - BE, NL - BE

# ~ openpyxl.Workbook().save('db_products_food_biocides.xlsx')

# ~ parts_EN_corporate = {'DESCRIPTION & APPLICATION ','DESCRIPTION ET APPLICATION',"DESCRIPTION AND APPLICATION","DESCRIPTION & APPLICATION ",'DESCRIPTION & APPLICATION','DESCRIPTION AND APPLICATION ', "PRODUCT DESCRIPTION",'COMPATIBILITY WITH MATERIALS',"INSTRUCTIONS OF USE",'USE INSTRUCTIONS','CORROSIVITY AND COMPATIBILITY WITH MATERIALS',"MATERIAL COMPATIBILITY",'MATERIALS COMPATIBILITY',"MATERIAL COMPATIBILITY ","ENVIRONMENT",'ENVIRONMENT ',"SAFETY",'SAFETY ','SAFETY AND RECOMMENDATIONS','STABILITY AND STORAGE', "STORAGE","PACKAGING"}
# ~ parts_EN_UK = {'DESCRIPTION & APPLICATION',"DESCRIPTION AND APPLICATION","DESCRIPTION & APPLICATION ","PRODUCT DESCRIPTION","INSTRUCTIONS OF USE","USE INSTRUCTIONS","USE INSTRUCTION PRODUCT","MATERIAL COMPATIBILITY","MATERIALS COMPATIBILITY","ENVIRONMENT","SAFETY","STORAGE","PACKAGING"}
# ~ parts_NL_BE = { 'BESCHRIJVING & TOEPASSINGEN',"BESCHRIJVING & TOEPASSING",'BESCHRIJVING &TOEPASSING','BESCHRIJVING & APPLICATIE ','BESCHRIJVING & TOEPASSING ','GEBRUIKSINSTRUCTIES','GEBRUIKSAANWIJZINGEN',"GEBRUIKSAANWIJZING",'MATERIAALCOMPABILITEIT',"MATERIAALCOMPATIBILITEIT","MILIEU","VEILIGHEID","OPSLAG","VERPAKKING"}
# ~ parts_FR_BE	= {'DESCRIPTION & APPLICATION ','DESCRIPTION ET APPLICATION',"DESCRIPTION & APPLICATION",'DESCRIPTION & APPLICATIONS',"MODE D’EMPLOI",'INSTRUCTION D’UTILISATION','INSTRUCTIONS D’UTILISATION',"RESISTANCE DES MATERIAUX",'COMPATIBILITE MATERIAU','COMPATIBILITE MATERIAUX','COMPATIBILITE DES MATERIAUX',"ENVIRONNEMENT",'ENVIRONMENNEMENT',"SECURITE","STOCKAGE",'PACKAGING', "EMBALLAGE",'CONDITIONNEMENT',}
# ~ parts_PL = {'OPIS PRODUKTU','OPIS I ZASTOSOWANIE','INSTRUKCJA STOSOWANIA','ZGODNOŚĆ MATERIAŁÓW','KOMPATYBILNOŚĆ MATERIAŁOWA','KOROZYJNOŚĆ I KOMPATYBILNOŚĆ Z MATERIAŁAMI','ZGODNOŚĆ MATERIAŁU','INSTRUKCJE STOSOWANIA','ŚRODOWISKO','BEZPIECZEŃSTWO','MAGAZYNOWANIE','PRZECGOWYNAWIE','PRZECHOWYWANIE','OPAKOWANIE','OPAKOWANIE'} 
# ~ parts_PT =  ['DESCRIÇÃO E APLICAÇÃO',' DESCRIÇÃO & APLICAÇÃO','DESCRIÇÃO E APLICAÇÃO ',"DESCRIÇÃO & APLICAÇÃO",'Descrição e Aplicação','DESCRIÇÃO & APLICAÇÃO ',' INSTRUÇÕES DE USO','Instruções de utilização',"INSTRUÇÕES DE USO",' COMPATIBILIDADE DE MATERIAIS','ZGODNOŚĆ MATERIAŁU','ZGODNOŚĆ MATERIAŁU','Compatibilidade de materiais',"COMPATIBILIDADE DE MATERIAIS",'COMPATIBILIDADE DE MATERIAS',' AMBIENTE',"AMBIENTE",'Ambiente',"SEGURANÇA",' SEGURANÇA','Segurança e transporte','EMBALAGEM','embalagem',' ACONDICIONAMENTO',' ARMAZENAGEM',"ARMAZENAGEM",'Armazenamento',"ACONDICIONAMENTO",'Acondicionamento','ESTABILIDADE E ARMAZENAGEM',' ARMAZENAGEM',' EMBALAGEM',]
# ~ parts_EE = {"CHARAKTERISTIKA  ",'CHARAKTERISTIKA ','CHARAKTERISTIKA',"POKYNY PRO POUŽITÍ","MATERIÁLOVÁ SNÁŠENLIVOST ",'MATERIÁLOVÁ SNÁŠENLOVOST','MATERIÁLOVÁ SNÁŠENLIVOST',"ŽIVOTNÍ PROSTŘEDÍ ",'ŽIVOTNÍ PROSTŘEDÍ',"BEZPEČNOST","SKLADOVÁNÍ A EXPIRACE ",'SKLADOVÁNÍ A EXPIRACE',"BALENÍ ",'BALENÍ',}
# ~ parts_ES = {'DESCRIPCIÓN Y APLICACIONES ',"DESCRIPCIÓN Y APLICACIONES","INSTRUCCIONES DE USO","COMPATIBILIDAD CON MATERIALES","INFORMACIÓN MEDIOAMBIENTAL",'MEDIO AMBIENTE',"SEGURIDAD Y RECOMENDACIONES",'SEGURIDAD Y RECOMENDACIONES','SEGURIDAD','ALAMACENAMIENTO Y ESTABILIDAD',"ESTABILIDAD Y ALMACENAMIENTO","FORMATOS",'ENVASES DISPONIBLES','PACKAGING'}
# ~ parts_DK =	{" BESKRIVELSE OG ANVENDELSE",'BESKRIVELSE OG ANVENDELSE'," BRUGSVEJLEDNING",'BRUGSVEJLEDNING'," MATERIALEKOMPATIBILITET",'MATERIÁLOVÁ SNÁŠENLOVOST',' MATERIALE KOMPATIBILITET OG KORROSIONSFORHOLD','MATERIALEKOMPATIBILITET',' MATERIALE KOMPATIBILITET OG KORROSION','STABILITET OG OPBEVARING'," MATERIALE KOMPATIBILITET",' MATERIALE KARAKTERISTIKA','MILJØ'," MILJØ",'SIKKERHED'," SIKKERHED"," STABILITET OG OPBEVARING",'OPBEVARING'," OPBEVARING",'EMBALLAGE'," EMBALLAGE",' FÖRPACKNINGAR',' FÖRPACKNING',}
# ~ parts_SE ={' BESKRIVNING OCH ANVÄNDNINGSOMRÅDE',' BESKRIVNING & ANVÄNDNING',' BESKRIVINING OCH ANVÄNDNING',' BESKRIVNING OCH ANVÄNDNINGSÄNDAMÅL',"BESKRIVNING OCH ANVÄNDNING","BRUKSANVISNING","MATERIALKOMPATIBILITET", ' KOMPATIBLA MATERIAL',"MILJÖ","SÄKERHET","LAGRING","FÖRPACKNING"," BESKRIVNING OCH ANVÄNDNING"," BRUKSANVISNING"," MATERIALKOMPATIBILITET",'STABILITET OG OPBEVARING'," MILJÖ"," SÄKERHET"," LAGRING",' FÖRVARING'," FÖRPACKNING",' FÖRPACKNINGAR'}
# ~ parts_NL_NL = {'BESCHRIJVING & TOEPASSINGEN','PRODUCTBESCHRIJVING','PRODUCTOMSCHRIJVING','PRODUCT BESCHRIJVING','PRODUCT OMSCHRIJVING','OMSCHRIJVING EN  TOEPASSING ','OMSCHRIJVING EN TOEPASSING ','OMSCHRIJVING & TOEPASSING','BESCHRIJVING & TEOPASSING ','BESCHRIJVING EN TOEPASSING ','BESCHRIJVING EN TOEPASSING','OMSCHRIJVING EN TOEPASSING','BESCHRIJVING  TOEPASSING',"BESCHRIJVING & TOEPASSING",'BESCHRIJVING &TOEPASSING','BESCHRIJVING & APPLICATIE ','BESCHRIJVING & TOEPASSING ','GEBRUIKSINSTRUCTIES','GEBRUIKSAANWIJZING ','GEBRUIKSAANWIJZINGEN','GEBRUIKSAANWIJZING VOEDINGSINDUSTRIE',"GEBRUIKSAANWIJZING",'CORROSIVITEIT EN COMPATIBILITEIT MET MATERIALEN','MATERIALS COMPATIBILITEIT','MATERIAAL COMPATIBILITEIT','MATERIAL COMPATIBILITEIT', "MATERIAALCOMPATIBILITEIT","MILIEU",'VEILIGHEID ',"VEILIGHEID",'VEILIGHEID EN AANBEVELINGEN','STABILITEIT EN OPSLAG','VEILIGHEID EN OPSLAG',"OPSLAG",'STOCKAGE',"VERPAKKING",'PACKAGING'}
# ~ parts_IT = {' DESCRIZIONE E APPLICAZIONE','DESCRIZIONE E APPLICAZIONE ','DESCRIZIONE E APPLICAZIONE',' MODALITÀ D’IMPIEGO','MODALITÀ D’IMPIEGO','MODALITA’ DI IMPIEGO',"MODALITÀ   IMPIEGO","MODALITÀ DI IMPIEGO", ' SICUREZZA E RACCOMANDAZIONI','SICUREZZA E RACCOMANDAZIONI',' CORROSIVITÀ E COMPATIBILITÀ CON I MATERIALI','CORROSIVITÀ E COMPATIBILITÀ CON I MATERIALI',"CORROSIVITÀ E COMPATIBILITÀ CON I MATERIALI	AMBIENTE",'STABILITA’ E STOCCAGGIO',' AMBIENTE','AMBIENTE',  "SICUREZZA E RACCOMANDAZIONI",' STABILITÀ E STOCCAGGIO', "STABILITÀ E STOCCAGGIO",'CONFEZIONE', ' CONFEZIONI',"CONFEZIONI"}
# ~ parts_FI = {' KUVAUS JA KÄYTTÖTARKOITUS',"KUVAUS JA KÄYTTÖTARKOITUS",' KÄYTTÖOHJEET',"KÄYTTÖOHJEET",' MATERIALE KOMPATIBILITET OG KORROSIONSFORHOLD',' SOVELTUVUUS ERI MAITERAALEILLE',' SOVELTUVUUS ERI MATERIAALEILLE',"SOVELTUVUUS ERI MATERIAALEILLE",' YMPÄRISTÖ',"YMPÄRISTÖ",' TURVALLISUUS',"TURVALLISUUS",' SÄILYTYS',"SÄILYTYS",' PAKKAUS',"PAKKAUS"}
# ~ parts_FR_FR	= {'DESCRIPTION ET APPLICATION', 'DOMAINES D’UTILISATION',' DESCRIPTION & APPLICATION',"DESCRIPTION & APPLICATION",'DESCRIPTION & APPLICATION ','DESCRIPTION & APPLICATIONS',' INSTRUCTIONS D’UTILISATION',' MODE D’EMPLOI',"MODE D’EMPLOI",'INSTRUCTIONS D’UTILISATION','RESISTANCE DES MATERIAUX & ENVIRONNEMENT','COMPATIBILITÉ AVEC LES MATÉRIAUX','RESISTANCE DES MATERAIUX ','COMPATIBILTE DES MATERIAUX',' COMPATIBILTE DES MATERIAUX',' RESISTANCE DES MATERIAUX',' COMPATIBILITE MATERIAUX','RESISTANCE DES MATERAIUX','COMPATIBILITÉ DES MATERIAUX',"RESISTANCE DES MATERIAUX",'COMPATIBILITE MATERIAU','RÉSISTANCE DES MATÉRIAUX', 'COMPATIBILITE MATERIAUX','COMPATIBILITÉ DES MATÉRIAUX','COMPATIBILITE DES MATERIAUX',"ENVIRONNEMENT",' ENVIRONNEMENT','ENVIRONMENNEMENT',' ENVIRONMENT',' SECURITE','SÉCURITÉ',' SECURITE',"SECURITE","STOCKAGE",' SÉCURITÉ ET STOCKAGE','SÉCURITÉ ET STOCKAGE','SÉCURITÉ & STOCKAGE',' SÉCURITÉ & STOCKAGE','SECURITE & STOCKAGE',' SECURITE & STOCKAGE',' STOCKAGE','SECURITE & STOCKAGE','PACKAGING', "EMBALLAGE",' EMBALLAGE','CONDITIONNEMENT',' PACKAGING'}


# ~ db_products_food = pd.DataFrame()

# ~ biocides = pd.read_csv('biocides.csv')
# ~ lst_biocides=list(biocides['Product'].drop_duplicates())
# ~ print(lst_biocides)
# ~ #lst_detergents=['MIDA FLOW 142 CL','MIDA FLOW 144 ZC']

# ~ lst_lang=['EN_corporate', 'EN_UK', 'EE', 'ES', 'DK', 'PT' , 'PL' , 'FR_BE', 'NL_BE',"SE","NL_NL","IT",'FI','FR_FR']

# ~ for product in lst_biocides:
	# ~ db_products_food = pd.DataFrame()
	# ~ for lang in lst_lang:
		# ~ print(lang)
		# ~ print(product)
		# ~ db_products = pd.DataFrame()
		# ~ for file in glob.glob(os.path.join(lang+"/*")):
			# ~ File=str(file)
			# ~ File=File.upper()
			# ~ if File.find(product) != -1:
				# ~ print("Opening file: "+file)
				# ~ doc = docx.Document(file)
				# ~ result = [p.text for p in doc.paragraphs]
				# ~ result = [s.replace("\t", "") for s in result]
				# ~ print("result:",result)
				# ~ result = list(filter(None, result))
				# ~ indexer = {}
				# ~ parts=globals()['parts_'+lang]
				# ~ for part in parts:
					# ~ #print("part:",part)
					# ~ if part in result:
						# ~ indexer[part] = result.index(part)
					# ~ else:
						# ~ #db_products[part]='-'	
						# ~ pass					
	
				# ~ data = pd.DataFrame.from_dict(indexer, orient='index')
				# ~ data = data.rename(columns={0:'index'})
				# ~ #print(data)
				# ~ data = data.sort_values('index', ascending=True)
    
# ~ # writes paragraph info to an excel table which can be used as a database.

				# ~ for x in range(len(data)):
					# ~ write_out = str()
					# ~ db_products.loc[result[1],'Product'] = product					
					# ~ db_products.loc[result[1],'Language'] = lang
					# ~ db_products.loc[result[1],'Product Description'] = result[2]

					# ~ if x < len(data)-1:
						# ~ result_list = result[data['index'][x]+1:data['index'][x+1]]
						# ~ for line in result_list:
							# ~ if line != '':
								# ~ write_out = write_out+'- '+line+' \n'
							# ~ else:
								# ~ pass
						# ~ db_products.loc[result[1],result[data['index'][x]]] = str(write_out)


					# ~ else:
						# ~ result_list = result[data['index'][x]+1:result.index(result[-1])]

						# ~ for line in result_list:
							# ~ if line != '':
								# ~ write_out = write_out+'- '+line+' \n'
							# ~ else:
								# ~ pass
        
						# ~ db_products.loc[result[1],result[data['index'][x]]] = str(write_out)
						
				# ~ #parts1=['Product','Language', 'Product Description']
				# ~ #parts1.extend(parts)	
				# ~ #db_products=db_products[parts1]
				# ~ print(db_products.columns)
				# ~ db_products.columns = [ 'Product','Language', 'Product Description',"DESCRIPTION AND APPLICATION","INSTRUCTIONS OF USE","MATERIAL COMPATIBILITY","ENVIRONMENT","SAFETY","STORAGE","PACKAGING"]

		# ~ db_products_food=db_products_food.append(db_products)
		# ~ print('New language')

	# ~ book=load_workbook('db_products_food_biocides.xlsx')
	# ~ writer=pd.ExcelWriter('db_products_food_biocides.xlsx',engine = 'openpyxl')
	# ~ writer.book=book
	# ~ db_products_food.to_excel(writer, sheet_name=product,index =False)
	# ~ print('New sheet')
	# ~ writer.save()

# ~ import docx
# ~ import glob, os
# ~ import pandas as pd

# ~ parts = {"DESCRIPTION AND APPLICATION ","INSTRUCTIONS OF USE","PRODUCT CHARACTERISTICS","MATERIAL COMPATIBILITY","ENVIRONMENT","SAFETY","STORAGE","PACKAGING"}
# ~ db_products_food = pd.DataFrame() 


# ~ # scans all files.

# ~ for file in glob.glob("*.docx"):
    # ~ print("opening file: "+file)
    # ~ doc = docx.Document(file)
    # ~ result = [p.text for p in doc.paragraphs]
    # ~ indexer = {}

    # ~ for part in parts:
        # ~ if part in result:
            # ~ indexer[part] = result.index(part)
        # ~ else:
            # ~ pass

    # ~ data = pd.DataFrame.from_dict(indexer, orient='index')
    # ~ data = data.rename(columns={0:'index'})
    # ~ data = data.sort_values('index', ascending=True)
    
# ~ # writes paragraph info to an excel table which can be used as a database.

    # ~ for x in range(len(data)-1):
        # ~ write_out = str()
        # ~ db_products_food.loc[result[1],'Product Description'] = result[2]
        # ~ if x < len(data)-1:
            # ~ result_list = result[data['index'][x]+1:data['index'][x+1]-1]
            # ~ for line in result_list:
                # ~ if line is not '':
                    # ~ write_out = write_out+'- '+line+' \n'
                # ~ else:
                    # ~ pass
            # ~ db_products_food.loc[result[1],result[data['index'][x]]] = str(write_out)

        # ~ elif x == len(data)-1:
            # ~ result_list = result[data['index'][x]+1:result.index(result[-1])]

            # ~ for line in result_list:
                # ~ if line is not '':
                    # ~ write_out = write_out+'- '+line+' \n'
                # ~ else:
                    # ~ pass
        
            # ~ db_products_food.loc[result[1],result[data['index'][x]]] = str(write_out)
           
            

# ~ db_products_food.to_excel('db_products_food.xls')   
        
        
        

    
    

