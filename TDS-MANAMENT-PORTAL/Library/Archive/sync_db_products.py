def sync_rows_by_item_number(source_ws, target_ws, item_numbers, key_col_idx=1):
		for row in source_ws.iter_rows(min_row=3, max_row=source_ws.max_row):
			source_value = row[key_col_idx - 1].value
			if source_value in item_numbers:
				source_row_idx = row[0].row

				# Try to find matching row in target_ws
				matched = False
				for target_row in target_ws.iter_rows(min_row=3, max_row=target_ws.max_row):
					if target_row[key_col_idx - 1].value == source_value:
						target_row_idx = target_row[0].row
						copy_row_with_formatting(source_ws, target_ws, source_row_idx, target_row_idx)
						matched = True
						break

				# If not found, append at the bottom
				if not matched:
					target_row_idx = target_ws.max_row + 1
					copy_row_with_formatting(source_ws, target_ws, source_row_idx, target_row_idx)
				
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
