### IMPORT PACKAGES
import pandas as pd
from docxtpl import DocxTemplate, InlineImage
import pythoncom
import win32com.client
import time
import sys
import os

import helper_functions_RENDER_TEMPLATES as render_template

### BASIC SETUP
data_dir = os.getenv("DATASETS")

render_template_map = {
    "FOOD HYGIENE": {
        "TDS PORTAL": render_template.render_template_TDS_FOOD_HYGIENE,
        "PIS PORTAL": render_template.render_template_PIS_FOOD_HYGIENE,
    },

    "FOOD HYGIENE AGRI": {
        "TDS PORTAL": render_template.render_template_TDS_FOOD_HYGIENE_AGRI,
        "PIS PORTAL": render_template.render_template_PIS_FOOD_HYGIENE_AGRI,
    },

    "PROF. HYGIENE": {
        "TDS PORTAL": render_template.render_template_TDS_PROF_HYGIENE,
        "PIS PORTAL": render_template.render_template_PIS_PROF_HYGIENE,
    },

    "TEXTILE CARE": {
        "TDS PORTAL": render_template.render_template_TDS_TEXTILE_CARE,
        "PIS PORTAL": render_template.render_template_PIS_TEXTILE_CARE,
    },

    "LIFE SIENCE": {
        "TDS PORTAL": render_template.render_template_TDS_LIFE_SIENCE,
        "PIS PORTAL": render_template.render_template_PIS_LIFE_SIENCE,
    },
}


### USED DEFINITIONS
def find(dfname, columname, value):
    found = dfname.loc[dfname[columname].str.lower() == value.lower()]
    return found


def apply_subscripts_and_superscripts(doc):
    """Finds and replaces specific text with subscript or superscript formatting while preserving the original style."""
    replacements = {
        "CO2": "CO₂",  # subscript
        "O2": "O₂",
        "H2O": "H₂O",
        "m2": "m²"  # superscript
    }

    def process_text(paragraph):
        for search_text, replacement in replacements.items():
            if search_text in paragraph.text:
                new_runs = []
                for run in paragraph.runs:
                    if search_text in run.text:
                        parts = run.text.split(search_text)
                        for i, part in enumerate(parts):
                            # Keep normal text
                            if part:
                                new_run = paragraph.add_run(part)
                                new_run.bold = run.bold
                                new_run.italic = run.italic
                                new_run.font.size = run.font.size
                                new_run.font.name = run.font.name
                                new_runs.append(new_run)

                            # Insert formatted replacement
                            if i < len(parts) - 1:
                                for char in replacement:
                                    new_run = paragraph.add_run(char)
                                    new_run.bold = run.bold
                                    new_run.italic = run.italic
                                    new_run.font.size = run.font.size
                                    new_run.font.name = run.font.name
                                    # Apply subscript only if replacement char is subscript
                                    if char in "₀₁₂₃₄₅₆₇₈₉":
                                        new_run.font.subscript = True
                                    # Apply superscript only if replacement char is superscript
                                    elif char in "⁰¹²³⁴⁵⁶⁷⁸⁹":
                                        new_run.font.superscript = True
                                    new_runs.append(new_run)

                # Clear old runs and append new ones
                paragraph.clear()
                for new_run in new_runs:
                    paragraph._element.append(new_run._element)

    # Process paragraphs
    for para in doc.paragraphs:
        process_text(para)

    # Process tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    process_text(para)

    return doc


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


class TDSGenerationError(Exception):
    def __init__(self, message, failed_product, generated_files):
        super().__init__(message)
        self.failed_product = failed_product
        self.generated_files = generated_files


### GENERATION SCRIPT
def generate_tds_prototype(department, portal, database_values, database_headers, selected_products, usharepoint,
                           sharepoint_site, sharepoint_lib, path_sharepoint_folder_main, path_sharepoint_folder_images):
    ### CONFIGURE PATHS
    path_1 = data_dir + "/MASTER DATA/MARKETING_PROJECTS/TDS-MANAGEMENT-PORTAL/" + department

    ### START SET UP
    close_all_word_documents
    language = 'EN-corp'

    # Get titles from selected language
    selected_lang = find(database_headers, 'B_Language_country', language)
    selected_lang = selected_lang.applymap(lambda x: x.upper() if isinstance(x, str) else x)

    # Loop over all products in seleced_products
    generated_files = []
    for product in selected_products:
        try:
            print('\nTDS Creation: ', product)
            df_selected_products = find(database_values, 'A_Product_Name', product)

            for index_1 in df_selected_products.index:
                # Get Filename
                file_name = df_selected_products['A_filename'].loc[index_1] + "-WM.docx"

                # Get correct template
                template_name = df_selected_products['A_Template'].loc[index_1] + "-WM.docx"
                print('Template: ', template_name)
                path_template = path_1 + '/word templates - JINJA/' + template_name
                doc = DocxTemplate(path_template)

                # Render template with correct department helper function
                func = render_template_map.get(department, {}).get(portal)

                print(index_1)
                print(language)
                print(selected_lang)
                print(df_selected_products)
                print(doc)
                print(usharepoint)
                print(sharepoint_site)
                print(sharepoint_lib)
                print(path_sharepoint_folder_images)
                doc = func(index_1, language, selected_lang, df_selected_products, doc, usharepoint, sharepoint_site,
                           sharepoint_lib, path_sharepoint_folder_images)

                # Save word file on server
                doc = apply_subscripts_and_superscripts(doc)
                path_word = path_1 + '/TDS - WORD/' + file_name
                path_word_ = path_word
                doc.save(path_word)
                print('Word file saved: ', os.path.basename(path_word_))

                # Export to pdf on server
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
                path_word = os.path.abspath(path_word)
                path_pdf = os.path.abspath(path_pdf)
                pdfCreate = wdToPDF.Documents.Open(path_word)
                pdfCreate.SaveAs(path_pdf, wdFormatPDF)
                pdfCreate.Close()

            finally:
                # Make sure Word is properly closed
                if 'wdToPDF' in locals():
                    try:
                        wdToPDF.Quit()
                    except Exception as e:
                        print(f"Error while quitting Word: {e}")
            print('PDF file saved: ', os.path.basename(path_pdf_))

            # Save word and pdf on sharepoint
            usharepoint.to_sharepoint(path_1 + '/TDS - WORD/', sharepoint_site, sharepoint_lib,
                                      path_sharepoint_folder_main + '/STEP 3_en-corp-WM/word', [file_name])
            usharepoint.to_sharepoint(path_1 + '/TDS - PDF/', sharepoint_site, sharepoint_lib,
                                      path_sharepoint_folder_main + '/STEP 3_en-corp-WM/pdf', [file_name_pdf])

            generated_files.append(
                {"product": product, "pdf": os.path.basename(path_pdf_), "word": os.path.basename(path_word_)})

        except Exception as e:
            raise TDSGenerationError(str(e), failed_product=product, generated_files=generated_files)


    print('-> That is all for the TDS generation')
    return (generated_files)
