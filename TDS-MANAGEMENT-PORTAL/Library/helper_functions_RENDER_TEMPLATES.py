### IMPORT PACKAGES
import os
import sys
from docxtpl import InlineImage
from docx.shared import Mm


def merge_repeated_first_column(document, header_signature):
    """Merge vertically-adjacent cells in column 0 that share identical text,
    for any table whose header row matches header_signature. python-docx's
    cell.merge() keeps every merged cell's paragraphs (so duplicate text
    stacks up) — this strips the duplicates down to a single paragraph."""
    for table in document.tables:
        if not table.rows:
            continue
        header_texts = [c.text.strip() for c in table.rows[0].cells]
        if header_texts[:len(header_signature)] != header_signature:
            continue
        row_idx = 1  # skip header row
        while row_idx < len(table.rows):
            start = row_idx
            text = table.cell(row_idx, 0).text.strip()
            end = row_idx
            while (end + 1 < len(table.rows)
                   and table.cell(end + 1, 0).text.strip() == text
                   and text != ""):
                end += 1
            if end > start:
                merged_cell = table.cell(start, 0)
                for r in range(start + 1, end + 1):
                    merged_cell = merged_cell.merge(table.cell(r, 0))
                # keep only the first paragraph, drop the repeated copies
                for p in merged_cell.paragraphs[1:]:
                    p._element.getparent().remove(p._element)
            row_idx = end + 1


### DEPARTMENT FUNCTIONS
# === FOOD HYGIENE ===
def render_template_TDS_FOOD_HYGIENE(index_1, language, selected_lang, df_selected_products, doc, usharepoint,
                                     sharepoint_site, sharepoint_lib, path_sharepoint_folder_images):
    print('Start rendering template')
    print('...')

    content_language = {}
    content_language['lang'] = language

    # Fill in paragraph titles in template
    for index_2 in selected_lang.index:
        content_headers = {}
        for column in selected_lang.columns:  # Each column is a paragraph title in the template
            content_headers[column] = []
            value = selected_lang[column].loc[index_2]
            if value == "":
                continue
            if "|" in value:
                for fields in value.split("|"):
                    if fields == "":
                        pass
                    else:
                        content_headers[column].append({
                                                           "_X0X10x1": fields.lstrip().rstrip()})  # this one is super important - we need to remove trailing newlines and leading whitespaces.
            if "|" not in value:
                content_headers[column] = value  # Dictionary with paragraph tamplate titles and their actual content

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
                        content_values[column].append({
                                                          "_X0X10x1": fields.lstrip().rstrip()})  # this one is super important - we need to remove trailing newlines and leading whitespaces.

            if 'A_application_method_PICTOGRAM' in column:
                path_sharepoint_folder_PICTOGRAMS = f"{path_sharepoint_folder_images}/2B_PICTOGRAM/{language}"
                # Get all pictogram filenames in SharePoint folder
                folder_items = usharepoint.connect_to_sharepoint_folder(sharepoint_site, sharepoint_lib,
                                                                        path_sharepoint_folder_PICTOGRAMS)
                PICTO_FROM_EXCEL = [line.strip() for line in value.splitlines() if line.strip()]
                PICTOLIST = [os.path.splitext(item["name"])[0] for item in folder_items["value"] if
                             item["name"].lower().endswith(".png")]

                # PICTOLIST2 = [x[:-4] for x in PICTOLIST1]
                PICTOITEM = [PICTO for PICTO in PICTO_FROM_EXCEL if (PICTO in PICTOLIST)]
                PICTOEMPTY = [PICTO for PICTO in PICTOLIST if (PICTO not in PICTO_FROM_EXCEL)]
                for PICTO in PICTOEMPTY:
                    content_values[PICTO] = ""
                PICTO_IMAGES = []
                for PICTO in PICTOITEM:
                    image_name = f"{PICTO}.png"
                    image_stream = usharepoint.from_sharepoint_to_bytes(sharepoint_site, sharepoint_lib,
                                                                        path_sharepoint_folder_PICTOGRAMS, image_name)
                    PICTO_IMAGES.append(InlineImage(doc, image_stream, width=Mm(25)))
                content_values['PICTO'] = PICTO_IMAGES

            if 'A_CONDUCTIVITY_graph' in column:
                path_sharepoint_folder_GRAPHS = f"{path_sharepoint_folder_images}/4C_GRAPH CONDUCTIVITY"
                # Get all graph filenames in SharePoint folder
                folder_items = usharepoint.connect_to_sharepoint_folder(sharepoint_site, sharepoint_lib,
                                                                        path_sharepoint_folder_GRAPHS)
                GRAPHLIST = [os.path.splitext(item["name"])[0] for item in folder_items["value"] if
                             item["name"].lower().endswith(".jpg")]
                GRAPHITEM = [GRAPH for GRAPH in GRAPHLIST if (GRAPH in value)]
                GRAPHEMPTY = [GRAPH for GRAPH in GRAPHLIST if (GRAPH not in value)]
                for GRAPH in GRAPHEMPTY:
                    content_values[GRAPH] = ""
                GRAPH_IMAGES = []
                for GRAPH in GRAPHITEM:
                    image_name = f"{GRAPH}.jpg"
                    image_stream = usharepoint.from_sharepoint_to_bytes(sharepoint_site, sharepoint_lib,
                                                                        path_sharepoint_folder_GRAPHS, image_name)
                    GRAPH_IMAGES.append(InlineImage(doc, image_stream, width=Mm(85)))
                content_values['GRAPH'] = GRAPH_IMAGES

            if "|" not in value:
                content_values[column] = value

    content_values.update(content_headers)
    content_values.update(tables)
    content_values.update(content_language)
    doc.render(content_values)
    for column in df_selected_products.columns:
        if 'table' in column.lower() and tables.get(f"headers_{column}"):
            merge_repeated_first_column(doc.docx, tables[f"headers_{column}"])

    print('Rendering finished')
    return (doc)


def render_template_PIS_FOOD_HYGIENE(index_1, language, selected_lang, df_selected_products, doc, usharepoint,
                                     sharepoint_site, sharepoint_lib, path_sharepoint_folder_images):
    print("RENDER TEMPLATES FOR PIS FOOD HYGIENE")


# === FOOD HYGIENE AGRI ===
def render_template_TDS_FOOD_HYGIENE_AGRI(index_1, language, selected_lang, df_selected_products, doc, usharepoint,
                                          sharepoint_site, sharepoint_lib, path_sharepoint_folder_images):
    print('Start rendering template')
    print('...')

    content_language = {}
    content_language['lang'] = language

    # Fill in paragraph titles in template
    for index_2 in selected_lang.index:
        content_headers = {}
        for column in selected_lang.columns:  # Each column is a paragraph title in the template
            content_headers[column] = []
            value = selected_lang[column].loc[index_2]
            if value == "":
                continue
            if "|" in value:
                for fields in value.split("|"):
                    if fields == "":
                        pass
                    else:
                        content_headers[column].append({
                                                           "_X0X10x1": fields.lstrip().rstrip()})  # this one is super important - we need to remove trailing newlines and leading whitespaces.
            if "|" not in value:
                content_headers[column] = value  # Dictionary with paragraph tamplate titles and their actual content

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
                        content_values[column].append({
                                                          "_X0X10x1": fields.lstrip().rstrip()})  # this one is super important - we need to remove trailing newlines and leading whitespaces.

            if 'A_application_method_PICTOGRAM' in column:
                path_sharepoint_folder_PICTOGRAMS = f"{path_sharepoint_folder_images}/2B_PICTOGRAM/{language}"
                # Get all pictogram filenames in SharePoint folder
                folder_items = usharepoint.connect_to_sharepoint_folder(sharepoint_site, sharepoint_lib,
                                                                        path_sharepoint_folder_PICTOGRAMS)
                PICTO_FROM_EXCEL = [line.strip() for line in value.splitlines() if line.strip()]
                PICTOLIST = [os.path.splitext(item["name"])[0] for item in folder_items["value"] if
                             item["name"].lower().endswith(".png")]

                # PICTOLIST2 = [x[:-4] for x in PICTOLIST1]
                PICTOITEM = [PICTO for PICTO in PICTO_FROM_EXCEL if (PICTO in PICTOLIST)]
                PICTOEMPTY = [PICTO for PICTO in PICTOLIST if (PICTO not in PICTO_FROM_EXCEL)]
                for PICTO in PICTOEMPTY:
                    content_values[PICTO] = ""
                PICTO_IMAGES = []
                for PICTO in PICTOITEM:
                    image_name = f"{PICTO}.png"
                    image_stream = usharepoint.from_sharepoint_to_bytes(sharepoint_site, sharepoint_lib,
                                                                        path_sharepoint_folder_PICTOGRAMS, image_name)
                    PICTO_IMAGES.append(InlineImage(doc, image_stream, width=Mm(25)))
                content_values['PICTO'] = PICTO_IMAGES

            if "|" not in value:
                content_values[column] = value

    content_values.update(content_headers)
    content_values.update(tables)
    content_values.update(content_language)
    doc.render(content_values)
    for column in df_selected_products.columns:
        if 'table' in column.lower() and tables.get(f"headers_{column}"):
            merge_repeated_first_column(doc.docx, tables[f"headers_{column}"])

    print('Rendering finished')
    return (doc)


def render_template_PIS_FOOD_HYGIENE_AGRI(index_1, language, selected_lang, df_selected_products, doc, usharepoint,
                                          sharepoint_site, sharepoint_lib, path_sharepoint_folder_images):
    print("RENDER TEMPLATES FOR PIS FOOD HYGIENE AGRI")


# === PROF. HYGIENE ===
def render_template_TDS_PROF_HYGIENE(index_1, language, selected_lang, df_selected_products, doc, usharepoint,
                                     sharepoint_site, sharepoint_lib, path_sharepoint_folder_images):
    print('Start rendering template (PROF. HYGIENE)')
    print('...')

    content_language = {'lang': language}

    # Section heading columns in section_title (uppercased in rendered TDS)
    ph_heading_columns = {
        "PROPERTIES2", "INSTRUCTIONS2", "COMPOSITION2", "ENVIRONMENT2",
        "CHARACTERISTICS2", "LEGISLATION2", "STORAGE2", "PACKAGING2", "NON_WARRANTY2",
    }

    def _to_loop_items(text):
        if "|" in text:
            return [
                {"_X0X10x1": fields.lstrip().rstrip()}
                for fields in text.split("|")
                if fields.strip() != ""
            ]
        return [
            {"_X0X10x1": line.strip()}
            for line in text.splitlines()
            if line.strip() != ""
        ]

    # Fill in section titles and standard language-level texts (Adress, Legislation, Non_warranty) from section_title sheet
    content_headers = {}
    for index_2 in selected_lang.index:
        content_headers = {}
        for column in selected_lang.columns:
            raw_val = selected_lang[column].loc[index_2]
            value = "" if str(raw_val).strip().lower() in ("", "nan", "none") else str(raw_val)

            col_clean = column.strip()
            col_upper = col_clean.upper()

            # Duplicate LEGISLATION2 / NON_WARRANTY2 columns (read by pandas as .1) or explicit Legislation / Non_warranty columns
            if col_upper in ("LEGISLATION2.1", "LEGISLATION", "LEGISLATION_TEXT"):
                content_headers["Legislation"] = _to_loop_items(value) if value else []
                continue
            if col_upper in ("NON_WARRANTY2.1", "NON_WARRANTY", "NON_WARRANTY_TEXT"):
                content_headers["Non_warranty"] = _to_loop_items(value) if value else []
                continue
            if col_upper in ("ADRESS2", "ADRESS", "ADDRESS", "ADDRESS2"):
                addr_val = "\n".join(p.strip() for p in value.split("|") if p.strip()) if "|" in value else value
                content_headers["Adress"] = addr_val
                content_headers["ADRESS2"] = addr_val
                continue

            if col_upper in ph_heading_columns and value:
                value = value.upper()

            if value == "":
                parsed_val = ""
            elif "|" in value:
                parsed_val = _to_loop_items(value)
            else:
                parsed_val = value
            content_headers[column] = parsed_val
            # Expose both uppercase and lowercase header keys (e.g. COMPOSITION2 and composition2)
            content_headers[column.upper()] = parsed_val
            content_headers[column.lower()] = parsed_val

    if "B_Language_country" in content_headers and "Language" not in content_headers:
        content_headers["Language"] = content_headers["B_Language_country"]

    # Body sections rendered via {%p for item in <Col> %}{{ item._X0X10x1 |e }}{%p endfor %}
    ph_loop_columns = {
        "Highlights", "Properties", "Instructions", "Composition", "Environment",
        "Characteristics", "Storage", "Packaging", "Legislation", "Non_warranty",
    }

    # Initialize default empty placeholders for images
    content_values = {
        "PP": "",
        "EU_ec": "",
        "ICON": "",
    }
    pictures_files_cache = None
    ecolabels_files_cache = None
    icons_files_cache = None

    def _list_image_folder(subfolder_name):
        """List image files in IMAGES_picto-graph-logo/<subfolder_name>, falling back to IMAGES_picto-graph-logo root."""
        subfolder_path = f"{path_sharepoint_folder_images}/{subfolder_name}"
        try:
            folder_items = usharepoint.connect_to_sharepoint_folder(
                sharepoint_site, sharepoint_lib, subfolder_path
            )
            used_folder = subfolder_path
        except Exception:
            folder_items = usharepoint.connect_to_sharepoint_folder(
                sharepoint_site, sharepoint_lib, path_sharepoint_folder_images
            )
            used_folder = path_sharepoint_folder_images
        files_map = {
            os.path.splitext(item["name"])[0]: item["name"]
            for item in folder_items.get("value", [])
            if item["name"].lower().endswith((".png", ".jpg", ".jpeg"))
        }
        return used_folder, files_map

    # Fill in product values in template
    for column in df_selected_products.columns:
        raw_val = df_selected_products[column].loc[index_1]
        value = "" if str(raw_val).strip().lower() in ("", "nan", "none") else str(raw_val)

        if value == "":
            content_values[column] = [] if column in ph_loop_columns else ""
            continue

        if column in ph_loop_columns:
            if "|" in value:
                content_values[column] = [
                    {"_X0X10x1": fields.lstrip().rstrip()}
                    for fields in value.split("|")
                    if fields.strip() != ""
                ]
            else:
                content_values[column] = [
                    {"_X0X10x1": line.strip()}
                    for line in value.splitlines()
                    if line.strip() != ""
                ]
        elif "|" in value:
            content_values[column] = [
                {"_X0X10x1": fields.lstrip().rstrip()}
                for fields in value.split("|")
                if fields.strip() != ""
            ]
        else:
            content_values[column] = value

        # Product Picture (PP-...) from Pictures subfolder (or root IMAGES_picto-graph-logo)
        if "PP" in value and column in ("Product_Picture", "Icon"):
            if pictures_files_cache is None:
                pictures_files_cache = _list_image_folder("Pictures")
            pic_folder, pic_map = pictures_files_cache
            val_clean = value.strip()
            matched_name = pic_map.get(val_clean)
            if not matched_name:
                matches = [code for code in pic_map if code in val_clean]
                if matches:
                    matched_name = pic_map[max(matches, key=len)]
            if matched_name:
                image_stream = usharepoint.from_sharepoint_to_bytes(
                    sharepoint_site, sharepoint_lib, pic_folder, matched_name
                )
                content_values["PP"] = InlineImage(doc, image_stream, height=Mm(32))
            else:
                print(f"Warning: Product picture '{val_clean}' not found in {pic_folder}")

        # Optional non-PP icon in Icon column
        elif column == "Icon" and value.strip().lower() != "no":
            if icons_files_cache is None:
                try:
                    icons_files_cache = _list_image_folder("Icons")
                except Exception:
                    icons_files_cache = (path_sharepoint_folder_images, {})
            icon_folder, icon_map = icons_files_cache
            val_clean = value.strip()
            matched_name = icon_map.get(val_clean)
            if matched_name:
                image_stream = usharepoint.from_sharepoint_to_bytes(
                    sharepoint_site, sharepoint_lib, icon_folder, matched_name
                )
                content_values["ICON"] = InlineImage(doc, image_stream, width=Mm(20))

        # Ecolabel (E_U_...) from Ecolabels subfolder (or root IMAGES_picto-graph-logo)
        if "E_U" in value and column == "Eco-logo":
            if ecolabels_files_cache is None:
                ecolabels_files_cache = _list_image_folder("Ecolabels")
            eco_folder, eco_map = ecolabels_files_cache
            val_clean = value.strip()
            matched_name = eco_map.get(val_clean)
            if not matched_name:
                matches = [code for code in eco_map if code in val_clean]
                if matches:
                    matched_name = eco_map[max(matches, key=len)]
            if matched_name:
                image_stream = usharepoint.from_sharepoint_to_bytes(
                    sharepoint_site, sharepoint_lib, eco_folder, matched_name
                )
                content_values["EU_ec"] = InlineImage(doc, image_stream, width=Mm(30))
            else:
                print(f"Warning: Ecolabel '{val_clean}' not found in {eco_folder}")

    # Provide fallback aliases so existing PH templates work without manual placeholder edits
    alias_map = {
        "A_Product_Name": ["Product_Name"],
        "A_Version": ["Version"],
        "A_Product_description": ["Product_Description", "Product_description"],
        "A_Template": ["Template"],
        "A_Status": ["Status"],
    }
    for new_col, old_cols in alias_map.items():
        if new_col in content_values:
            for old_col in old_cols:
                if old_col not in content_values:
                    content_values[old_col] = content_values[new_col]

    content_values.update(content_headers)
    content_values.update(content_language)
    doc.render(content_values)

    print('Rendering finished')
    return doc


def render_template_PIS_PROF_HYGIENE(index_1, language, selected_lang, df_selected_products, doc, usharepoint,
                                     sharepoint_site, sharepoint_lib, path_sharepoint_folder_images):
    print("RENDER TEMPLATES FOR PIS PROF. HYGIENE")


# === TEXTILE CARE ===
def render_template_TDS_TEXTILE_CARE(index_1, language, selected_lang, df_selected_products, doc, usharepoint,
                                     sharepoint_site, sharepoint_lib, path_sharepoint_folder_images):
    print('Start rendering template (TEXTILE CARE)')
    print('...')

    content_language = {'lang': language}

    # Fill in section titles / disclaimer from section_titles sheet
    content_headers = {}
    for index_2 in selected_lang.index:
        content_headers = {}
        for column in selected_lang.columns:
            raw_val = selected_lang[column].loc[index_2]
            value = "" if str(raw_val).strip().lower() in ("", "nan", "none") else str(raw_val)
            if value == "":
                content_headers[column] = ""
            elif "|" in value:
                content_headers[column] = [
                    {"_X0X10x1": fields.lstrip().rstrip()}
                    for fields in value.split("|")
                    if fields.strip() != ""
                ]
            else:
                content_headers[column] = value

    if "B_Language_country" in content_headers and "Language" not in content_headers:
        content_headers["Language"] = content_headers["B_Language_country"]

    # Initialize default empty placeholders for GHS icons and Ecolabels
    content_values = {f"GHS0{i}": "" for i in range(1, 10)}
    content_values["EU_ec"] = ""
    content_values["NS_ec"] = ""
    ghs_files_cache = None

    path_sharepoint_folder_GHS = f"{path_sharepoint_folder_images}/GHS-symbols"
    path_sharepoint_folder_LABELS = f"{path_sharepoint_folder_images}/Labels"

    # Fill in product values in template
    for column in df_selected_products.columns:
        raw_val = df_selected_products[column].loc[index_1]
        value = "" if str(raw_val).strip().lower() in ("", "nan", "none") else str(raw_val)

        if value == "":
            content_values[column] = ""
            continue

        if "|" in value:
            content_values[column] = [
                {"_X0X10x1": fields.lstrip().rstrip()}
                for fields in value.split("|")
                if fields.strip() != ""
            ]
        else:
            content_values[column] = value

        if "GHS" in value:
            if ghs_files_cache is None:
                folder_items = usharepoint.connect_to_sharepoint_folder(
                    sharepoint_site, sharepoint_lib, path_sharepoint_folder_GHS
                )
                ghs_files_cache = {
                    os.path.splitext(item["name"])[0]: item["name"]
                    for item in folder_items["value"]
                    if item["name"].lower().endswith((".png", ".jpg", ".jpeg"))
                }
            for ghs_code, image_name in ghs_files_cache.items():
                if ghs_code in value:
                    image_stream = usharepoint.from_sharepoint_to_bytes(
                        sharepoint_site, sharepoint_lib, path_sharepoint_folder_GHS, image_name
                    )
                    content_values[ghs_code] = InlineImage(doc, image_stream, width=Mm(20))
                else:
                    content_values[ghs_code] = ""

        if "Eco_Label" in value:
            try:
                image_stream = usharepoint.from_sharepoint_to_bytes(
                    sharepoint_site, sharepoint_lib, path_sharepoint_folder_LABELS, "Eco_Label.png"
                )
            except FileNotFoundError:
                image_stream = usharepoint.from_sharepoint_to_bytes(
                    sharepoint_site, sharepoint_lib, path_sharepoint_folder_images, "Eco_Label.png"
                )
            content_values["EU_ec"] = InlineImage(doc, image_stream, width=Mm(30))

        if "Nordic_Swan" in value:
            try:
                image_stream = usharepoint.from_sharepoint_to_bytes(
                    sharepoint_site, sharepoint_lib, path_sharepoint_folder_LABELS, "Nordic_Swan.png"
                )
            except FileNotFoundError:
                image_stream = usharepoint.from_sharepoint_to_bytes(
                    sharepoint_site, sharepoint_lib, path_sharepoint_folder_images, "Nordic_Swan.png"
                )
            content_values["NS_ec"] = InlineImage(doc, image_stream, width=Mm(30))

    # Provide fallback aliases in case any template still references pre-A_ placeholder names
    alias_map = {
        "A_Product_Name": "Product_Name",
        "A_Version": "Version",
        "A_Product_description": "Product_description",
        "A_Template": "Template",
        "A_Status": "Status",
    }
    for new_col, old_col in alias_map.items():
        if new_col in content_values and old_col not in content_values:
            content_values[old_col] = content_values[new_col]

    content_values.update(content_headers)
    content_values.update(content_language)
    doc.render(content_values)

    print('Rendering finished')
    return doc


def render_template_PIS_TEXTILE_CARE(index_1, language, selected_lang, df_selected_products, doc, usharepoint,
                                     sharepoint_site, sharepoint_lib, path_sharepoint_folder_images):
    print("RENDER TEMPLATES FOR PIS TEXTILE CARE")


# === LIFE SIENCE ===
def render_template_TDS_LIFE_SIENCE(index_1, language, selected_lang, df_selected_products, doc, usharepoint,
                                    sharepoint_site, sharepoint_lib, path_sharepoint_folder_images):
    print("RENDER TEMPLATES FOR TDS LIFE SIENCE")


def render_template_PIS_LIFE_SIENCE(index_1, language, selected_lang, df_selected_products, doc, usharepoint,
                                    sharepoint_site, sharepoint_lib, path_sharepoint_folder_images):
    print("RENDER TEMPLATES FOR PIS LIFE SIENCE")
