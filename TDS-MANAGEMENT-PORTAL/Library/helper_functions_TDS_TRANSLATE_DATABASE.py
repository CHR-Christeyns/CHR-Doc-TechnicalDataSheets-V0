### IMPORT PACKAGES
from openpyxl import load_workbook, Workbook
try:
    from openpyxl.worksheet.formula import ArrayFormula
except ImportError:
    ArrayFormula = None
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.utils import column_index_from_string
from openpyxl.styles import NamedStyle, Alignment, Protection, Font
from openpyxl.formatting.rule import Rule
from openpyxl.worksheet.protection import SheetProtection

from flask import Flask, render_template, request, jsonify, redirect, flash, url_for, send_from_directory
from copy import copy
from copy import deepcopy
import transliterate
import pandas as pd
import io
import re
import requests
import json
import html

import sys
import os

import warnings

warnings.filterwarnings('ignore')


### DEFINITIONS
def create_word_map(df_headers, sheet_name):  # !
    # Split columns only if they exist
    if 'B_composition_appearance_colour_density' in df_headers.columns:
        df_headers[['B_composition', 'B_appearance', 'B_colour', 'B_density']] = df_headers[
            'B_composition_appearance_colour_density'].str.split(' / ', expand=True)

    if 'B_shelf_life_months' in df_headers.columns:
        df_headers[['B_shelf_life', 'B_months']] = df_headers['B_shelf_life_months'].str.split(' / ', expand=True)

    cols_to_drop = [c for c in ('B_Language_country', 'B_translation_status', 'B_owner') if c in df_headers.columns]
    row_en = df_headers[df_headers['B_Language_country'] == 'EN-corp'].iloc[0].drop(cols_to_drop)
    row_target = df_headers[df_headers['B_Language_country'] == sheet_name].iloc[0].drop(cols_to_drop)
    word_map = {
        k: v
        for k, v in zip(row_en, row_target)
        if str(k).strip().lower() not in ('', 'nan', 'none')
        and str(v).strip().lower() not in ('', 'nan', 'none')
    }
    return (word_map)


def create_sheet(wb, source_ws, sheet_name):  # !
    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
    else:
        ws = wb.create_sheet(title=sheet_name)
        # --- Copy column widths ---
        for col_letter, dim in source_ws.column_dimensions.items():
            ws.column_dimensions[col_letter].width = dim.width

        # --- Copy first two rows with formatting ---
        for row in range(1, 3):
            for col in range(1, source_ws.max_column + 1):
                src_cell = source_ws.cell(row=row, column=col)
                tgt_cell = ws.cell(row=row, column=col, value=src_cell.value)

                if src_cell.has_style:
                    tgt_cell.font = copy(src_cell.font)
                    tgt_cell.border = copy(src_cell.border)
                    tgt_cell.fill = copy(src_cell.fill)
                    tgt_cell.number_format = src_cell.number_format
                    tgt_cell.protection = copy(src_cell.protection)
                    tgt_cell.alignment = copy(src_cell.alignment)

        # Add conditional formatting rule for status column
        for cf_range, cf_obj in source_ws.conditional_formatting._cf_rules.items():
            for rule in cf_obj:
                # Apply the same rule to the entire column C in the new sheet
                ws.conditional_formatting.add(f"C3:C500", rule)

        ws.auto_filter.ref = source_ws.auto_filter.ref
        # Freeze top two rows
        ws.freeze_panes = "B3"
    return ws


def cyrillic_to_latin(text):
    # 'sr' is the Serbian language code for transliterate
    return transliterate.translit(text, 'sr', reversed=True)


def google_translate(text_to_translate, targetlang):
    if targetlang == "pt":
        targetlang = "pt-PT"
    if targetlang == "sr":
        targetlang = "sr-Latn"
        force_sr_latin = True
    if targetlang == "ba":
        targetlang = "bs"

    os.environ["GOOGLE_APPLICATION_CREDENTIALS"] = "C:\\google translate\\intrepid-hour-308213-6e1d3b5595ba.json"
    from google.cloud import translate_v2 as translate
    translate_client = translate.Client()

    text_to_translate = str(text_to_translate)
    translation = translate_client.translate(text_to_translate, target_language=targetlang)

    # Decode HTML entities
    translated = html.unescape(translation['translatedText'])
    translated = re.sub(r'(?<!^)\|', '\n|', translated)
    translated = re.sub(r'\n{2,}', '\n', translated)

    # if force_sr_latin:
    #	translated = cyrillic_to_latin(translated)

    return translated


def DEEPL_translate_table(cell_value, targetlang):
    force_sr_latin = False
    targetlang_clean = str(targetlang).strip().lower()
    if targetlang_clean == "pt":
        targetlang = "PT-PT"
    elif targetlang_clean == "en":
        targetlang = "EN-GB"
    elif targetlang_clean == "no":
        targetlang = "NB"
    elif targetlang_clean == "ba":
        targetlang = "BS"
    elif targetlang_clean == "sr":
        targetlang = "SR"
        force_sr_latin = True
    else:
        targetlang = str(targetlang).strip().upper()
    lines = str(cell_value).splitlines()
    translated_lines = []
    for line in lines:
        items = re.findall(r"'(.*?)'", line)
        if items and line.strip().startswith("|"):
            translated_items = [DEEPL_translate(item, targetlang) if item.strip() != "-" else "-" for item in items]
            translated_lines.append("|[" + ", ".join(f"'{t}'" for t in translated_items) + "]")
        else:
            translated_lines.append(line)
    return "\n".join(translated_lines)


def DEEPL_translate(text_to_translate, targetlang):
    force_sr_latin = False
    targetlang_clean = str(targetlang).strip().lower()
    if targetlang_clean == "pt":
        targetlang = "PT-PT"
    elif targetlang_clean == "en":
        targetlang = "EN-GB"
    elif targetlang_clean == "no":
        targetlang = "NB"
    elif targetlang_clean == "ba":
        targetlang = "BS"
    elif targetlang_clean == "sr":
        targetlang = "SR"
        force_sr_latin = True
    else:
        targetlang = str(targetlang).strip().upper()

    r = requests.post(
        url='https://api.deepl.com/v2/translate',
        headers={'Authorization': 'DeepL-Auth-Key 9c454642-2dd2-bc67-90c5-c33f1c7eddda'},
        data={'target_lang': targetlang, 'text': str(text_to_translate)}
    )
    if r.status_code != 200:
        raise TranslationError(f"DeepL API error ({r.status_code}) for target_lang='{targetlang}': {r.text}")

    r_object_to_json = json.loads(r.text)
    translation = r_object_to_json["translations"][0]["text"]
    translated = re.sub(r'(?<!^)\|', '\n|', translation)
    translated = re.sub(r'\n{2,}', '\n', translated)

    if force_sr_latin:
        translated = cyrillic_to_latin(translated)

    return translated

def find_first_empty_row(sheet, start=3):  # !
    for row in range(start, sheet.max_row + 2):
        if all(cell.value is None for cell in sheet[row]):
            return row
    return sheet.max_row + 1

def google_translate_table(cell_value, targetlang):
    if targetlang == "pt":
        targetlang = "pt-PT"
    if targetlang == "sr":
        targetlang = "sr-Latn"
    if targetlang == "ba":
        targetlang = "bs"
    lines = str(cell_value).splitlines()
    translated_lines = []
    for line in lines:
        items = re.findall(r"'(.*?)'", line)
        if items and line.strip().startswith("|"):
            translated_items = [google_translate(item, targetlang) if item.strip() != "-" else "-" for item in items]
            translated_lines.append("|[" + ", ".join(f"'{t}'" for t in translated_items) + "]")
        else:
            translated_lines.append(line)
    return "\n".join(translated_lines)


def rows_to_translate(source_ws, target_ws, selected_products, existing_products, conflict_resolution):  # !
    products_to_translate = set()
    index_products_to_translate = []
    for row_idx in range(1, source_ws.max_row + 1):
        cell_value = source_ws.cell(row=row_idx, column=1).value  # col A has the product name
        if cell_value in selected_products:
            if conflict_resolution == "skip" and cell_value in existing_products:
                continue
            elif conflict_resolution == "overwrite" and cell_value in existing_products:
                # Remove existing row(s)
                for row in range(3, target_ws.max_row + 1):
                    if target_ws.cell(row=row, column=1).value == cell_value:
                        target_ws.delete_rows(row)
                        break  # only delete the first match
            index_products_to_translate.append(row_idx)
            products_to_translate.add(cell_value)
    return (products_to_translate, index_products_to_translate)


def copy_row_values(source_ws, target_ws, source_row, target_row):
    for col in range(1, source_ws.max_column + 1):
        val = source_ws.cell(row=source_row, column=col).value
        target_cell = target_ws.cell(row=target_row, column=col)
        if ArrayFormula is not None and isinstance(val, ArrayFormula):
            target_cell.value = ArrayFormula(ref=target_cell.coordinate, text=val.text)
        else:
            target_cell.value = val


def replace_from_map(text, word_map):
    for k, v in word_map.items():
        text = text.replace(k, v)
    return text


class TranslationError(Exception):
    def __init__(self, message):
        super().__init__(message)


class AfileError(Exception):
    def __init__(self, message):
        super().__init__(message)


TOP_WRAP = Alignment(vertical='top', wrap_text=True)
CALIBRI_10 = Font(name='Calibri', size=10)


def translate_database_in_MAIN(source_wb, source_ws, target_ws, index_products_to_translate_source, copied_products,
                               targetlang, word_map, sheet_name, translator, columns_to_translate,
                               is_last_language=False):
    try:
        # Find where to start writing in the target sheet
        start_row_target = find_first_empty_row(target_ws)

        # Copy each selected row (VALUES ONLY)
        target_rows = []
        for i, source_row in enumerate(index_products_to_translate_source):
            target_row = start_row_target + i
            copy_row_values(source_ws, target_ws, source_row, target_row)
            target_rows.append(target_row)

        # Manually replace untranslated words directly in the Excel cells and change status
        for row in target_rows:
            product_name = target_ws.cell(row=row, column=1).value
            if product_name in copied_products:
                status_cell = target_ws.cell(row=row,
                                             column=3)  # Adjust column number if 'Status' is in a different column
                status_cell.value = '5-ongoing'

                for cell in target_ws[row]:
                    if isinstance(cell.value, str):
                        text = replace_from_map(cell.value, word_map)
                        cell.value = re.sub(r"en-corp", sheet_name, text, flags=re.IGNORECASE)

        # Change status of EN-corp if last language
        if is_last_language:
            print('last language - change status in en-corp sheet')
            for source_row in index_products_to_translate_source:
                current_status = source_ws.cell(row=source_row, column=3).value
                if current_status != "7-published":
                    source_ws.cell(row=source_row, column=3).value = "6-ok"

        # Translate the content of the specified columns via deepl or google translate
        for col in columns_to_translate:
            for row in target_rows:  # Assuming row 1 has headers
                product_name = target_ws.cell(row=row, column=1).value
                if product_name in copied_products:
                    cell = target_ws[f"{col}{row}"]
                    if cell.value:  # Ensure the cell is not empty
                        try:
                            text = str(cell.value)
                            if translator == "google":
                                if "['" in text and "']" in text:
                                    cell.value = google_translate_table(text, targetlang)
                                else:
                                    cell.value = google_translate(cell.value, targetlang)
                            elif translator == "deepl":
                                if "['" in text and "']" in text:
                                    cell.value = DEEPL_translate_table(text, targetlang)
                                else:
                                    cell.value = DEEPL_translate(cell.value, targetlang)
                            else:
                                raise TranslationError(f"Unknown translator '{translator}'")
                        except Exception as e:
                            print(f"Translation failed for {cell.coordinate}: {e}")
                            raise TranslationError(f"Translation failed for cell {cell.coordinate} (language: {sheet_name}, translator: {translator}): {e}")

        # Apply column formatting
        for col in range(1, target_ws.max_column + 1):
            for row in target_rows:
                cell = target_ws.cell(row=row, column=col)
                cell.alignment = TOP_WRAP
                cell.font = CALIBRI_10

        dv = DataValidation(type="list",
                            formula1='"0-to do,1-product content filled,2-R&D content validation,3-countries check EN,4-ready to translate,5-ongoing,6-ok,7-published,N/A"',
                            showDropDown=False)
        target_ws.add_data_validation(dv)
        for row in target_rows:
            dv.add(target_ws.cell(row=row, column=3))
        if is_last_language:
            source_ws.add_data_validation(dv)
            for row in index_products_to_translate_source:
                dv.add(source_ws.cell(row=row, column=3))

        updated_file_stream = io.BytesIO()
        source_wb.save(updated_file_stream)
        updated_file_stream.seek(0)
        return (updated_file_stream)
    except Exception as e:
        raise TranslationError(str(e))


def Copy_to_A_file(target_wb, source_ws, target_ws, index_products_to_add, products_to_add, editable_cols,
                   is_last_language, password, sheet_name):
    try:
        # Find where to start writing in the target sheet
        start_row_target = find_first_empty_row(target_ws)

        # Copy each selected row (VALUES ONLY)
        target_rows = []
        for i, source_row in enumerate(index_products_to_add):
            target_row = start_row_target + i
            copy_row_values(source_ws, target_ws, source_row, target_row)
            target_rows.append(target_row)

        # Apply column formatting
        for col in range(1, target_ws.max_column + 1):
            for row in target_rows:
                cell = target_ws.cell(row=row, column=col)
                cell.alignment = TOP_WRAP
                cell.font = CALIBRI_10

        dv = DataValidation(type="list",
                            formula1='"0-to do,1-product content filled,2-R&D content validation,3-countries check EN,4-ready to translate,5-ongoing,6-ok,7-published,N/A"',
                            showDropDown=False)
        target_ws.add_data_validation(dv)
        for row in target_rows:
            dv.add(target_ws.cell(row=row, column=3))
        if is_last_language:
            source_ws.add_data_validation(dv)
            for row in index_products_to_add:
                dv.add(source_ws.cell(row=row, column=3))

        # Protect columns
        if sheet_name == "EN-corp":
            pass
        else:
            editable_cols = editable_cols + ["C"]
            for col_letter in editable_cols:
                col_idx = column_index_from_string(col_letter)
                for row in target_rows:
                    target_ws.cell(row=row, column=col_idx).protection = Protection(locked=False)

        target_ws.protection = SheetProtection(
            sheet=True,
            password=password,
            formatCells=False,
            formatColumns=False,
            formatRows=False,
            insertColumns=True,
            insertRows=True,
            deleteColumns=True,
            deleteRows=True,
            sort=True,
            pivotTables=True,
            autoFilter=False
        )

        updated_file_stream_A = io.BytesIO()
        target_wb.save(updated_file_stream_A)
        updated_file_stream_A.seek(0)
        return (updated_file_stream_A)
    except Exception as e:
        raise AfileError(str(e))


def Copy_to_A_file_2(sheet_lst, source_wb, target_wb, selected_products):
    sheet_lst.append('EN-corp')
    for sheet_name in sheet_lst:
        source_ws = source_wb[sheet_name]
        if sheet_name not in target_wb.sheetnames:
            target_ws = target_wb.create_sheet(title=sheet_name)
            target_ws.freeze_panes = target_ws['B3']
            for row_idx in range(1, source_ws.max_row + 1):
                copy_row_with_formatting(source_ws, target_ws, row_idx, row_idx)
        else:
            target_ws = target_wb[sheet_name]
            # Only sync specific rows
            sync_rows_by_item_number(source_ws, target_ws, selected_products, key_col_idx=1)

            for row in target_ws.iter_rows(min_row=1, max_row=target_ws.max_row,
                                           min_col=1, max_col=target_ws.max_column):
                for cell in row:
                    cell.alignment = Alignment(vertical='top', wrap_text=True)

    # Locking logic
    PASSWORD = "130685"
    editable_cols = ["C", "I", "J", "K", "M", "P", "R", "T", "V", "X", "Y", "Z", "AB", "AC", "AD", "AE", "AG", "AF"]
    editable_col_indexes = [column_index_from_string(col) for col in editable_cols]

    for sheet in target_wb.worksheets:
        if sheet.title == "EN-corp":
            sheet.protection.set_password(PASSWORD)
            sheet.protection.sheet = True
            sheet.protection.enable()
        else:
            for row in sheet.iter_rows():
                for cell in row:
                    cell.protection = Protection(locked=True)

            for row in sheet.iter_rows(min_row=3, max_row=sheet.max_row):  # skip header
                status_cell = row[2].value
                if status_cell == "5-ongoing":
                    for col_idx in editable_col_indexes:
                        if col_idx <= len(row):
                            row[col_idx - 1].protection = Protection(locked=False)
            sheet.protection.set_password(PASSWORD)
            sheet.protection.sheet = True
            sheet.protection.enable()

        dv = DataValidation(type="list",
                            formula1='"0-to do,1-product content filled,2-R&D content validation,3-countries check EN,4-ready to translate,5-ongoing,6-ok,7-published,N/A"',
                            showDropDown=False)
        cell_range = f"C3:C{sheet.max_row}"
        dv.add(CellRange(cell_range))
        sheet.add_data_validation(dv)

    # Save the modified Excel file
    updated_file_stream = io.BytesIO()
    target_wb.save(updated_file_stream)
    updated_file_stream.seek(0)
    return (updated_file_stream)


def translate_database_in_MAIN_old(source_wb, source_ws, target_ws, index_products_to_translate_source, copied_products,
                                   targetlang, word_map, text_map, sheet_name, translator):
    print(targetlang)
    # Find where to start writing in the target sheet
    start_row_target = find_first_empty_row(target_ws)
    index_products_to_translate_target = []

    # Copy each selected row
    for i, source_row_idx in enumerate(index_products_to_translate_source):
        target_row_idx = start_row_target + i
        copy_row_with_formatting(source_ws, target_ws, source_row_idx, target_row_idx)
        index_products_to_translate_target.append(target_row_idx)

    # Manually replace untranslated words directly in the Excel cells and change status
    for row_idx in index_products_to_translate_target:
        product_name = target_ws.cell(row=row_idx, column=1).value
        if product_name in copied_products:
            status_cell = target_ws.cell(row=row_idx,
                                         column=3)  # Adjust column number if 'Status' is in a different column
            status_cell.value = '5-ongoing'

            for cell in target_ws[row_idx]:
                if cell.value and isinstance(cell.value, str):
                    for text, translation in text_map.items():  # Loop through text_map
                        if text in cell.value:  # Check if the word exists in the cell text
                            cell.value = cell.value.replace(text, translation)
                    for word, translation in word_map.items():  # Loop through word_map
                        print(word)
                        print(translation)
                        if word in cell.value:  # Check if the word exists in the cell text
                            cell.value = cell.value.replace(word, translation)
                            print('ERRORRRRRRRR')

            for cell in target_ws[row_idx]:
                if cell.value and isinstance(cell.value, str):
                    if "en-corp" in cell.value:  # Check if the word exists in the cell text
                        print(sheet_name)
                        cell.value = cell.value.replace("en-corp", sheet_name)
                        print('ERRORRRRRRRR')

    # Change Filename

    # Translate the content of the specified columns via deepl or google translate
    columns_to_translate = ["I", "J", "K", "M", "P", "R", "T", "V", "X", "Y", "Z", "AB", "AC",
                            "AD"]  # Change based on your needs
    print(targetlang)
    for col in columns_to_translate:
        if col == "M":
            print('MMMMMMMMMMMMMMMMMMMMMMMMMMMMMM')
        for row in index_products_to_translate_target:  # Assuming row 1 has headers
            product_name = target_ws.cell(row=row, column=1).value
            if product_name in copied_products:
                cell = target_ws[f"{col}{row}"]
                if cell.value:  # Ensure the cell is not empty
                    try:
                        if translator == "google":
                            print(cell.value)
                            text = str(cell.value)
                            if "['" in text and "']" in text:
                                print('MMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMMM')
                                cell.value = google_translate_table(text, targetlang)
                            else:
                                cell.value = google_translate(cell.value, targetlang)
                            print(cell.value)
                        elif translator == "deepl":
                            print(targetlang)
                            cell.value = DEEPL_translate(cell.value, targetlang)
                        cell.alignment = Alignment(vertical='top', wrap_text=True)
                    except Exception as e:
                        print(f"Translation failed for {cell.coordinate}: {e}")

    dv = DataValidation(type="list",
                        formula1='"0-to do,1-product content filled,2-R&D content validation,3-countries check EN,4-ready to translate,5-ongoing,6-ok,7-published,N/A"',
                        showDropDown=False)
    cell_range = f"C3:C{target_ws.max_row}"
    dv.add(CellRange(cell_range))
    target_ws.add_data_validation(dv)

    updated_file_stream = io.BytesIO()
    source_wb.save(updated_file_stream)
    updated_file_stream.seek(0)
    return (updated_file_stream)


def copy_row_with_formatting(source_ws, target_ws, source_row_idx, target_row_idx):
    for col_idx, source_cell in enumerate(source_ws[source_row_idx], start=1):
        target_cell = target_ws.cell(row=target_row_idx, column=col_idx, value=source_cell.value)

        # Copy formatting
        if source_cell.has_style:
            target_cell.font = copy(source_cell.font)
            target_cell.border = copy(source_cell.border)
            target_cell.fill = copy(source_cell.fill)
            target_cell.number_format = copy(source_cell.number_format)
            target_cell.protection = copy(source_cell.protection)
            target_cell.alignment = copy(source_cell.alignment)

        col_letter = source_cell.column_letter
        if col_letter not in target_ws.column_dimensions:
            target_ws.column_dimensions[col_letter].width = source_ws.column_dimensions[col_letter].width

    for rule in source_ws.conditional_formatting._cf_rules.values():
        cell_range = f"C3:C{target_ws.max_row}"
        for cf_rule in rule:
            try:
                # Deepcopy to avoid reference issues
                copied_rule = deepcopy(cf_rule)
                # Apply to the same range (or modify if needed)
                target_ws.conditional_formatting.add(cell_range, copied_rule)
            except:
                pass


from copy import deepcopy


def copy_conditional_formatting(source_ws, target_ws):
    cf = source_ws.conditional_formatting

    # Case 1: newer openpyxl (ConditionalFormattingList)
    if hasattr(cf, "_cf_rules"):
        # internal dict of cell ranges → list of rules
        for cell_range, rules in cf._cf_rules.items():
            for rule in rules:
                try:
                    copied_rule = deepcopy(rule)
                    target_ws.conditional_formatting.add(cell_range, copied_rule)
                except Exception as e:
                    print(f"Warning copying CF for {cell_range}: {e}")
    else:
        # Fallback: direct iteration
        try:
            for cf_rule in cf:
                target_ws.conditional_formatting.append(deepcopy(cf_rule))
        except Exception as e:
            print(f"Warning copying CF fallback failed: {e}")


def sync_rows_by_item_number(source_ws, target_ws, item_numbers, key_col_idx=1):
    target_row_idx = target_ws.max_row + 1  # Start appending at the bottom
    for row in source_ws.iter_rows(min_row=3, max_row=source_ws.max_row):  # Assuming row 1 is header
        cell_value = row[key_col_idx - 1].value
        if cell_value in item_numbers:
            source_row_idx = row[0].row
            copy_row_with_formatting(source_ws, target_ws, source_row_idx, target_row_idx)
            target_row_idx += 1


def copy_row_values_only2(source_ws, target_ws, source_row_idx, target_row_idx):
    """Copy only values from a source row to a target row (no formatting)."""
    for col_idx, source_cell in enumerate(source_ws[source_row_idx], start=1):
        target_ws.cell(row=target_row_idx, column=col_idx, value=source_cell.value)


def sync_rows_by_item_number_fast2(source_ws, target_ws, item_numbers, key_col_idx=1):
    """Sync only rows whose key column value matches the item_numbers."""
    target_row_idx = target_ws.max_row + 1
    for row in source_ws.iter_rows(min_row=3, max_row=source_ws.max_row):
        if row[key_col_idx - 1].value in item_numbers:
            for col_idx, cell in enumerate(row, start=1):
                target_ws.cell(row=target_row_idx, column=col_idx, value=cell.value)
            target_row_idx += 1

### TRANSLATION SCRIPT
# def translate_one_language(source_ws, target_ws, row, selected_productsexisting_products, word_map):


# sheet_lst = []
# ~ for i, row in selected_languages.iterrows():
# ~ targetlang = row['code']
# ~ sheet_name = row['name']
# ~ sheet_lst.append(sheet_name)
# ~ print('START TRANSLATION: ' ,sheet_name)

# ~ #Get word_map for not translated parts
# ~ columns_to_keep = ['B_Language_country', 'B_factor', 'B_nitrogen_content', 'B_Phosphorus_content', 'B_COD_chemical_oxygen_demand', 'B_storage_temperature', 'B_freezing_point', 'B_composition_appearance_colour_density', 'B_shelf_life_months']
# ~ df_headers = df_headers[columns_to_keep]
# ~ df_headers[['B_composition', 'B_appearance', 'B_colour', 'B_density']] = df_headers['B_composition_appearance_colour_density'].str.split(' / ', expand=True)    #split columns
# ~ df_headers[['B_shelf_life', 'B_months']] = df_headers['B_shelf_life_months'].str.split(' / ', expand=True)
# ~ row_en = df_headers[df_headers['B_Language_country'] == 'EN-corp'].iloc[0]
# ~ row_target = df_headers[df_headers['B_Language_country'] == sheet_name].iloc[0]
# ~ word_map = dict(zip(row_en.drop('B_Language_country'), row_target.drop('B_Language_country')))

# ~ # MAIN_FILE
# ~ # Load the Excel file
# ~ file_stream  = utils_sharepoint.connect_to_sharepoint_file_in_memory(sharepoint_site, sharepoint_lib,path_sharepoint_folder, path_sharepoint_file_MAIN)
# ~ wb = load_workbook(file_stream)
# ~ source_ws = wb[sheet_name_en_corp]
# ~ # Create extra sheet if sheet does not exists
# ~ if sheet_name in wb.sheetnames:
# ~ print(f"Using existing sheet: {sheet_name}")
# ~ target_ws = wb[sheet_name]
# ~ else:
# ~ print(f"Creating new sheet: {sheet_name}")
# ~ target_ws = wb.copy_worksheet(source_ws)
# ~ target_ws.title = sheet_name
# ~ max_row = target_ws.max_row
# ~ if max_row > 2:
# ~ target_ws.delete_rows(3, max_row - 2)


# ~ # Build a set of existing product names in target sheet
# ~ print('Checking for existing products ...')
# ~ existing_products = set()
# ~ for row_idx in range(3, target_ws.max_row + 1):  # skip headers
# ~ val = target_ws.cell(row=row_idx, column=1).value
# ~ if val:
# ~ existing_products.add(val)

# ~ # Check for conflicts
# ~ conflicts = [p for p in selected_products if p in existing_products]
# ~ print(f" -> Conflicts found: {conflicts}")


# ~ if conflicts and not request.form.get("conflict_resolution"):
# ~ print('FIX CONFLICT')
# ~ return render_template("confirm_overwrite.html", conflicts=conflicts, selected_products=selected_products, targetlang=targetlang, sheet_name=sheet_name)

# ~ conflict_resolution = request.form.get("conflict_resolution", "overwrite")   #overwrite is the default

# Find rows to copy (based on product names in your filtered dataframe)
# ~ copied_products = set()
# ~ rows_to_copy = []
# ~ for row_idx in range(1, source_ws.max_row + 1):
# ~ cell_value = source_ws.cell(row=row_idx, column=1).value  # col A has the product name
# ~ if cell_value in selected_products:
# ~ if conflict_resolution == "skip" and cell_value in existing_products:
# ~ continue
# ~ elif conflict_resolution == "overwrite" and cell_value in existing_products:
# ~ # Remove existing row(s)
# ~ for row in range(3, target_ws.max_row + 1):
# ~ if target_ws.cell(row=row, column=1).value == cell_value:
# ~ target_ws.delete_rows(row)
# ~ break  # only delete the first match
# ~ rows_to_copy.append(row_idx)
# ~ copied_products.add(cell_value)

# ~ # Find where to start writing in the target sheet
# ~ start_row_target = find_first_empty_row(target_ws)

# ~ # Copy each selected row
# ~ for i, source_row_idx in enumerate(rows_to_copy):
# ~ copy_row_with_formatting(source_ws, target_ws, source_row_idx, start_row_target + i)

# ~ # Manually replace untranslated words directly in the Excel cells and change status
# ~ for row_idx in range(3, target_ws.max_row + 1):
# ~ product_name = target_ws.cell(row=row_idx, column=1).value
# ~ if product_name in copied_products:
# ~ status_cell = target_ws.cell(row=row_idx, column=3)  # Adjust column number if 'Status' is in a different column
# ~ status_cell.value = '5-ongoing'

# ~ for cell in target_ws[row_idx]:
# ~ if cell.value and isinstance(cell.value, str):
# ~ for word, translation in word_map.items():  # Loop through word_map
# ~ if word in cell.value:  # Check if the word exists in the cell text
# ~ print(cell.value)
# ~ cell.value = cell.value.replace(word, translation)
# ~ print('REPLACED')

# ~ # Translate the content of the specified columns via deepl or google translate
# ~ columns_to_translate = ["I", "J","K", "M","P","R", "T","V", "X","Y", "Z","AB", "AC","AD"]  # Change based on your needs
# ~ for col in columns_to_translate:
# ~ for row in range(3, target_ws.max_row + 1):  # Assuming row 1 has headers
# ~ product_name = target_ws.cell(row=row, column=1).value
# ~ if product_name in copied_products:
# ~ cell = target_ws[f"{col}{row}"]
# ~ if cell.value:  # Ensure the cell is not empty
# ~ try:
# ~ cell.value = DEEPL_translate(cell.value,targetlang)
# ~ except Exception as e:
# ~ print(f"Translation failed for {cell.coordinate}: {e}")

# ~ dv = DataValidation(type="list", formula1='"0-to do,1-product content filled,2-R&D content validation,3-countries check EN,4-ready to translate,5-ongoing,6-ok,7-published,N/A"',showDropDown=False)
# ~ cell_range = f"C3:C{target_ws.max_row}"
# ~ dv.add(CellRange(cell_range))
# ~ target_ws.add_data_validation(dv)

# ~ updated_file_stream = io.BytesIO()
# ~ wb.save(updated_file_stream)
# ~ updated_file_stream.seek(0)
# ~ utils_sharepoint.file_to_sharepoint(sharepoint_site, sharepoint_lib, path_sharepoint_folder, path_sharepoint_file_MAIN, updated_file_stream)


# ~ # Change status en-corp
# ~ file_stream  = utils_sharepoint.connect_to_sharepoint_file_in_memory(sharepoint_site, sharepoint_lib,path_sharepoint_folder, path_sharepoint_file_MAIN)
# ~ wb = load_workbook(file_stream)
# ~ source_ws = wb[sheet_name_en_corp]
# ~ for row_idx in range(3, source_ws.max_row + 1):
# ~ product_name = source_ws.cell(row=row_idx, column=1).value
# ~ if product_name in selected_products:
# ~ status_cell = source_ws.cell(row=row_idx, column=3)  # Adjust column number if 'Status' is in a different column
# ~ status_cell.value = '6-ok'

# ~ dv = DataValidation(type="list", formula1='"0-to do,1-product content filled,2-R&D content validation,3-countries check EN,4-ready to translate,5-ongoing,6-ok,7-published,N/A"',showDropDown=False)
# ~ cell_range = f"C3:C{source_ws.max_row}"
# ~ dv.add(CellRange(cell_range))
# ~ source_ws.add_data_validation(dv)


# ~ # Save the modified Excel file
# ~ updated_file_stream = io.BytesIO()
# ~ wb.save(updated_file_stream)
# ~ updated_file_stream.seek(0)
# ~ utils_sharepoint.file_to_sharepoint(sharepoint_site, sharepoint_lib, path_sharepoint_folder, path_sharepoint_file_MAIN, updated_file_stream)
# ~ print(f"Translating database to {targetlang} for page {sheet_name}...")

# ~ # A_FILE
# ~ sheet_lst.append('EN-corp')
# ~ file_stream  = utils_sharepoint.connect_to_sharepoint_file_in_memory(sharepoint_site, sharepoint_lib,path_sharepoint_folder, path_sharepoint_file_MAIN)
# ~ source_wb = load_workbook(file_stream)
# ~ file_stream  = utils_sharepoint.connect_to_sharepoint_file_in_memory(sharepoint_site, sharepoint_lib,path_sharepoint_folder, path_sharepoint_file_A)
# ~ target_wb = load_workbook(file_stream)
# ~ for sheet_name in sheet_lst:
# ~ print(sheet_name)
# ~ source_ws = source_wb[sheet_name]
# ~ print(target_wb.sheetnames)
# ~ if sheet_name not in target_wb.sheetnames:
# ~ target_ws = target_wb.create_sheet(title=sheet_name)
# ~ for row_idx in range(1, source_ws.max_row + 1):
# ~ copy_row_with_formatting(source_ws, target_ws, row_idx, row_idx)

# ~ else:
# ~ target_ws = target_wb[sheet_name]
# ~ # Only sync specific rows
# ~ sync_rows_by_item_number(source_ws, target_ws, selected_products, key_col_idx=1)


# ~ # Locking logic
# ~ editable_cols = ["I", "J", "K", "M", "P", "R", "T", "V", "X", "Y", "Z", "AB", "AC", "AD"]
# ~ editable_col_indexes = [column_index_from_string(col) for col in editable_cols]

# ~ for sheet in target_wb.worksheets:
# ~ print(sheet)
# ~ if sheet.title == "EN-corp":
# ~ sheet.protection.sheet = True
# ~ sheet.protection.enable()
# ~ print('sheet protected')

# ~ else:
# ~ for row in sheet.iter_rows():
# ~ for cell in row:
# ~ cell.protection = Protection(locked=True)
# ~ print('old lines protected')

# ~ for row in sheet.iter_rows(min_row=3, max_row=sheet.max_row):  # skip header
# ~ status_cell  = row[2].value
# ~ if status_cell == "5-ongoing":
# ~ for col_idx in editable_col_indexes:
# ~ if col_idx <= len(row):
# ~ row[col_idx - 1].protection = Protection(locked=False)
# ~ print('columns protected')

# ~ sheet.protection.sheet = True
# ~ sheet.protection.enable()


# ~ dv = DataValidation(type="list", formula1='"0-to do,1-product content filled,2-R&D content validation,3-countries check EN,4-ready to translate,5-ongoing,6-ok,7-published,N/A"',showDropDown=False)
# ~ cell_range = f"C3:C{sheet.max_row}"
# ~ dv.add(CellRange(cell_range))
# ~ sheet.add_data_validation(dv)
# ~ print('ok')

# ~ # Save the modified Excel file
# ~ print(2)
# ~ updated_file_stream = io.BytesIO()
# ~ print(3)
# ~ target_wb.save(updated_file_stream)
# ~ print(4)
# ~ updated_file_stream.seek(0)
# ~ print(5)
# ~ utils_sharepoint.file_to_sharepoint(sharepoint_site, sharepoint_lib, path_sharepoint_folder, path_sharepoint_file_A, updated_file_stream)
# ~ print(6)
# ~ print(f"Translating database to {targetlang} for page {sheet_name}...")
