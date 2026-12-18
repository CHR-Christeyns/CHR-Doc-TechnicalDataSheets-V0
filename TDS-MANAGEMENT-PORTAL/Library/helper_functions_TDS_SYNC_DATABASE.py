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
from openpyxl.worksheet.protection import SheetProtection
from openpyxl.formatting.rule import Rule
from datetime import datetime


from flask import Flask, render_template, request, jsonify,redirect,flash,url_for,send_from_directory
from copy import copy
from copy import deepcopy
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
def rows_to_sync(source_ws,target_ws, syncable_products):   
	"""
    Returns a dict:
        {product_name: (source_row, target_row)}
    Only includes products that exist in both source and target.
    """
	source_index = {}
	for row_idx in range(2, source_ws.max_row + 1):
		cell_value = source_ws.cell(row=row_idx, column=1).value  # col A has the product name
		if cell_value in syncable_products:
			source_index[str(cell_value)] = row_idx
	target_index = {}
	for row_idx in range(2, target_ws.max_row + 1):
		cell_value = target_ws.cell(row=row_idx, column=1).value  # col A has the product name
		if cell_value in syncable_products:
			target_index[str(cell_value)] = row_idx
	sync_dict = {}
	for product, src_row in source_index.items():
		if product in target_index:
			sync_dict[product] = (src_row, target_index[product])
	return sync_dict

def copy_row_values(source_ws, target_ws, source_row, target_row):
    for col in range(1, source_ws.max_column + 1):
        val = source_ws.cell(row=source_row, column=col).value
        target_cell = target_ws.cell(row=target_row, column=col)
        if ArrayFormula is not None and isinstance(val, ArrayFormula):
            target_cell.value = ArrayFormula(ref=target_cell.coordinate, text=val.text)
        else:
            target_cell.value = val	



class SyncError(Exception):
    def __init__(self, message):
        super().__init__(message)
        
					
TOP_WRAP = Alignment(vertical='top', wrap_text=True)
CALIBRI_10 = Font(name='Calibri', size=10)

def sync_database(source_wb,source_ws,target_wb,target_ws,sync_dict,password,increment_version=True):
	try:	
		today_version_prefix = datetime.today().strftime('%Y%m') 
		for product, (source_row, target_row) in sync_dict.items():
            # --- Copy row values from source to target (VALUES ONLY)
			copy_row_values(source_ws, target_ws, source_row, target_row)

			# --- Handle versioning (only for departments with increment_version=True)
			if increment_version:
				current_version = source_ws.cell(row=source_row, column=6).value
				current_version = str(current_version).strip() if current_version else ""

				if current_version.startswith(today_version_prefix + "v"):
					try:
						current_v = int(current_version.split("v")[-1])
					except ValueError:
						current_v = 0
					new_version = f"{today_version_prefix}v{current_v + 1}"
				else:
					new_version = f"{today_version_prefix}v1"

				# Update version in both source and target
				source_ws.cell(row=source_row, column=6).value = new_version
				target_ws.cell(row=target_row, column=6).value = new_version
			
			# Protect columns
			for col in range(1, source_ws.max_column + 1):
				cell = source_ws.cell(row=source_row, column=col)
				cell.protection = Protection(locked=True)
		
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
			pivotTables=True
		)
		
		# Source workbook
		updated_file_stream_source = io.BytesIO()
		source_wb.save(updated_file_stream_source)
		updated_file_stream_source.seek(0)  # important to reset pointer

		# Target workbook
		updated_file_stream_target = io.BytesIO()
		target_wb.save(updated_file_stream_target)
		updated_file_stream_target.seek(0)

		return updated_file_stream_source, updated_file_stream_target
	except Exception as e:
		raise SyncError(str(e))
	
