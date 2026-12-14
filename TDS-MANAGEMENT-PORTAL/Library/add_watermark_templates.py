import os
from docx import Document
from docx.oxml import parse_xml
from docx.shared import Pt

# ==============================================================================
# CONFIGURATION
# By default, runs in the folder where this script is placed (or current working dir).
# You can also paste an explicit folder path here if you prefer:
# FOLDER_PATH = r"Z:\MASTER DATA\MARKETING_PROJECTS\TDS-MANAGEMENT-PORTAL\PROF. HYGIENE\word templates - JINJA"
# ==============================================================================
FOLDER_PATH = os.path.dirname(os.path.abspath(__file__)) if "__file__" in globals() else os.getcwd()

WATERMARK_TEXT = "CONCEPT - DO NOT COPY OR DISTRIBUTE"
WATERMARK_FONT = "Calibri"
WATERMARK_COLOR = "#c00000"   # Word standard Dark Red
WATERMARK_OPACITY = ".5"      # Semitransparent checked
WATERMARK_ROTATION = "315"    # Diagonal layout

WM_PICT_XML = (
    '<w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:v="urn:schemas-microsoft-com:vml" '
    'xmlns:o="urn:schemas-microsoft-com:office:office">'
    '<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" '
    'path="m@7,l@8,m@5,21600l@6,21600e">'
    '<v:formulas>'
    '<v:f eqn="sum #0 0 10800"/><v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/>'
    '<v:f eqn="sum 0 0 @2"/><v:f eqn="sum 21600 0 @3"/><v:f eqn="if @0 @3 0"/>'
    '<v:f eqn="if @0 21600 @1"/><v:f eqn="if @0 0 @2"/><v:f eqn="if @0 @4 21600"/>'
    '<v:f eqn="mid @5 @6"/><v:f eqn="mid @8 @5"/><v:f eqn="mid @7 @8"/>'
    '<v:f eqn="mid @6 @7"/><v:f eqn="sum @6 0 @5"/>'
    '</v:formulas>'
    '<v:path textpathok="t" o:connecttype="custom" '
    'o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/>'
    '<v:textpath on="t" fitshape="t"/>'
    '<v:handles><v:h position="#0,bottomRight" xrange="6629,14971"/></v:handles>'
    '<o:lock v:ext="edit" text="t" shapetype="t"/>'
    '</v:shapetype>'
    '<v:shape id="PowerPlusWaterMarkObject{idx}" o:spid="_x0000_s{spid}" type="#_x0000_t136" '
    'style="position:absolute;margin-left:0;margin-top:0;width:576.55pt;height:59.6pt;'
    'rotation:{rot};z-index:-251652093;mso-position-horizontal:center;'
    'mso-position-horizontal-relative:margin;mso-position-vertical:center;'
    'mso-position-vertical-relative:margin" '
    'o:allowincell="f" fillcolor="{color}" stroked="f">'
    '<v:fill opacity="{opacity}"/>'
    '<v:textpath style="font-family:&quot;{font}&quot;;font-size:1pt" '
    'string="{text}"/>'
    '</v:shape>'
    '</w:pict>'
)


def add_watermark_to_docx(src_path, dst_path):
    doc = Document(src_path)
    counter = 1
    seen_parts = set()

    for sec_idx, section in enumerate(doc.sections):
        headers_to_update = [section.header]
        if section.different_first_page_header_footer:
            headers_to_update.append(section.first_page_header)
        if doc.settings.odd_and_even_pages_header_footer:
            headers_to_update.append(section.even_page_header)

        for hdr in headers_to_update:
            if sec_idx > 0 and hdr.is_linked_to_previous:
                continue
            hdr.is_linked_to_previous = False
            part_name = hdr.part.partname
            if part_name in seen_parts:
                continue
            seen_parts.add(part_name)

            # Remove any existing Word watermark in this header so re-running doesn't stack duplicates
            for old_wm in hdr._element.xpath('.//*[contains(@id, "PowerPlusWaterMarkObject")]'):
                pict_parent = old_wm.getparent()
                if pict_parent is not None and pict_parent.getparent() is not None:
                    pict_parent.getparent().remove(pict_parent)

            # Ensure full-page A4 header background graphics sit behind the watermark on every page
            for anchor in hdr._element.xpath('.//*[local-name()="anchor"]'):
                ext = anchor.xpath('.//*[local-name()="extent"]')
                if ext and int(ext[0].get("cx", "0")) > 6500000 and int(ext[0].get("cy", "0")) > 9000000:
                    anchor.set("behindDoc", "1")
                    anchor.set("relativeHeight", "251650000")

            if hdr.paragraphs:
                p = hdr.paragraphs[0]
            else:
                p = hdr.add_paragraph()
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)

            r = p.add_run()
            pict = parse_xml(
                WM_PICT_XML.format(
                    idx=186881560 + counter,
                    spid=2040 + counter,
                    rot=WATERMARK_ROTATION,
                    color=WATERMARK_COLOR,
                    opacity=WATERMARK_OPACITY,
                    font=WATERMARK_FONT,
                    text=WATERMARK_TEXT,
                )
            )
            r._r.append(pict)
            counter += 1

    doc.save(dst_path)


def main(folder_path):
    print(f"Scanning templates in: {folder_path}\n")
    created_count = 0

    for filename in sorted(os.listdir(folder_path)):
        if not filename.lower().endswith(".docx"):
            continue
        if filename.startswith("~$"):
            continue
        if filename[:-5].upper().endswith("-WM"):
            continue

        src_path = os.path.join(folder_path, filename)
        wm_filename = f"{filename[:-5]}-WM.docx"
        dst_path = os.path.join(folder_path, wm_filename)

        add_watermark_to_docx(src_path, dst_path)
        created_count += 1
        print(f"Created: {wm_filename}")

    print(f"\nDone! Generated {created_count} watermarked (-WM.docx) templates.")


if __name__ == "__main__":
    main(FOLDER_PATH)
