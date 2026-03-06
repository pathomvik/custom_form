import openpyxl
import pdfkit
import base64
import os
import logging
import requests
from io import BytesIO
from PIL import Image

# ตั้งค่า Logging สำหรับการ Debug และดู Error
logging.basicConfig(level=logging.INFO, format='%(levelname)s: %(message)s')

def get_image_as_base64(image_source, max_width=150):
    """ฟังก์ชันสำหรับอ่านไฟล์ภาพ (ทั้งจาก Local path หรือ URL) มาแปลงขนาดด้วย Pillow และแปลงเป็น Base64 String"""
    try:
        # ตรวจสอบว่าเป็น URL หรือไม่
        if image_source.startswith('http://') or image_source.startswith('https://'):
            response = requests.get(image_source, timeout=10)
            response.raise_for_status()
            image_data = response.content
            # หาชื่อ extension คร่าวๆ จาก URL (ถ้าหาไม่เจอให้มองเป็น png)
            ext = image_source.split('.')[-1].lower() if '.' in image_source.split('/')[-1] else 'png'
            # ตัด parameter ทิ้งถ้ามี (เช่น ?v=1)
            ext = ext.split('?')[0]
        else:
            if not os.path.exists(image_source):
                logging.warning(f"ไม่พบไฟล์รูปภาพที่: {image_source} (จะข้ามการใส่รูป)")
                return ""
            with open(image_source, "rb") as f:
                image_data = f.read()
            ext = os.path.splitext(image_source)[1].lower().replace('.', '')
            
        if ext == 'jpg': ext = 'jpeg'
        if not ext: ext = 'png'
            
        # ใช้ Pillow ในการเปิดและปรับขนาดภาพ
        img = Image.open(BytesIO(image_data))
        
        # ลดขนาดภาพถ้าใหญ่เกินไป (ป้องกันขนาดไฟล์ PDF ใหญ่เกิน)
        if img.width > max_width:
            ratio = max_width / float(img.width)
            new_height = int((float(img.height) * float(ratio)))
            img = img.resize((max_width, new_height), Image.Resampling.LANCZOS)
            
        # บันทึกภาพที่ปรับขนาดแล้วลงในหน่วยความจำ
        buffered = BytesIO()
        save_format = 'JPEG' if ext == 'jpeg' else 'PNG'
        
        # กรณีตั้งใจบันทึกเป็น JPEG แต่ภาพมี Alpha Channel จะต้องแปลงเป็น RGB ก่อน
        if save_format == 'JPEG' and img.mode in ('RGBA', 'P'):
            img = img.convert('RGB')
            
        img.save(buffered, format=save_format)
        encoded_string = base64.b64encode(buffered.getvalue()).decode('utf-8')
        
        return f"data:image/{ext};base64,{encoded_string}"
        
    except Exception as e:
         logging.error(f"ไม่สามารถอ่านหรือแปลงไฟล์รูปภาพ {image_source} ได้: {str(e)}")
         return ""

def _build_row_html(ws, row_cells, row_idx, merged_cells_info, employee_data, border_map):
    """ฟังก์ชัน helper สำหรับแปลง 1 แถวของ Excel เป็น <tr>...</tr> HTML"""

    def get_border_css(side):
        if not side or not side.style:
            return None
        css_style = border_map.get(side.style, '1px solid')
        css_color = '#000000'
        if side.color and getattr(side.color, 'type', None) == 'rgb' and side.color.rgb:
            rgb = str(side.color.rgb)
            if len(rgb) == 8 and rgb != '00000000':
                css_color = f"#{rgb[2:]}"
            elif len(rgb) == 6:
                css_color = f"#{rgb}"
        return f"{css_style} {css_color}"

    tds = []
    for _col_idx, cell in enumerate(row_cells):
        col_idx = _col_idx + 1
        cell_info = merged_cells_info.get((row_idx, col_idx))
        if cell_info == 'skip':
            continue

        td_attrs = []
        if isinstance(cell_info, dict):
            if cell_info['rowspan'] > 1:
                td_attrs.append(f'rowspan="{cell_info["rowspan"]}"')
            if cell_info['colspan'] > 1:
                td_attrs.append(f'colspan="{cell_info["colspan"]}"')

        styles = []
        if cell.font:
            if cell.font.size:
                styles.append(f"font-size: {cell.font.size}pt;")
            if cell.font.bold:
                styles.append("font-weight: bold;")
        if cell.alignment:
            if cell.alignment.horizontal:
                styles.append(f"text-align: {cell.alignment.horizontal};")
            if cell.alignment.vertical:
                valign = cell.alignment.vertical
                if valign == 'center': valign = 'middle'
                styles.append(f"vertical-align: {valign};")
        if cell.fill and cell.fill.patternType == 'solid':
            fg_color = cell.fill.fgColor
            if fg_color and getattr(fg_color, 'type', None) == 'rgb' and fg_color.rgb:
                rgb = str(fg_color.rgb)
                if len(rgb) == 8 and rgb != '00000000':
                    styles.append(f"background-color: #{rgb[2:]};")
                elif len(rgb) == 6:
                    styles.append(f"background-color: #{rgb};")
        if cell.border:
            for side_name, side_val in [('top', cell.border.top), ('bottom', cell.border.bottom),
                                         ('left', cell.border.left), ('right', cell.border.right)]:
                css = get_border_css(side_val)
                if css:
                    styles.append(f"border-{side_name}: {css};")

        if styles:
            td_attrs.append(f'style="{" ".join(styles)}"')

        td_attrs_str = (" " + " ".join(td_attrs)) if td_attrs else ""

        val = str(cell.value) if cell.value is not None else ""
        # แทนที่ตัวแปรพนักงาน
        for key, value in employee_data.items():
            val = val.replace(f"{{{key}}}", str(value))
        val = val.replace('\n', '<br/>')

        tds.append(f"    <td{td_attrs_str}>{val}</td>")

    return "  <tr>\n" + "\n".join(tds) + "\n  </tr>"


def excel_to_html_with_formatting(file_path, sheet_name="FORM_SLIP", employee_data=None):
    """
    อ่านไฟล์ Excel ด้วย openpyxl และสร้าง HTML Table ที่รักษารูปแบบ
    คืนค่าเป็น tuple: (body_html, footer_html)
    - body_html  : HTML ของส่วน body (ก่อน {footer_area_start})
    - footer_html: HTML ของส่วน footer (ระหว่าง {footer_area_start} ถึง {footer_area_end})
    """
    if employee_data is None:
        employee_data = {}

    wb = openpyxl.load_workbook(file_path, data_only=True)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"ไม่พบ Sheet ชื่อ {sheet_name} ในไฟล์ {file_path}")
    ws = wb[sheet_name]

    border_map = {
        'thin': '1px solid', 'medium': '2px solid', 'thick': '3px solid',
        'dashed': '1px dashed', 'dotted': '1px dotted',
        'hair': '1px solid', 'double': '3px double',
    }

    # --- ประมวลผล colgroup สำหรับ body ---
    max_col_used = ws.max_column
    colgroup_parts = ["  <colgroup>"]
    for col_idx in range(1, max_col_used + 1):
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        col_dim = ws.column_dimensions.get(col_letter)
        col_width = col_dim.width if col_dim and col_dim.width else 10
        width_px = int(col_width * 8)
        colgroup_parts.append(f'    <col style="width: {width_px}px;">')
    colgroup_parts.append("  </colgroup>")
    colgroup_html = "\n".join(colgroup_parts)

    # --- เก็บข้อมูลเซลล์ที่ถูกผสาน ---
    merged_cells_info = {}
    for merged_cell_range in ws.merged_cells.ranges:
        min_col, min_row, max_col, max_row = merged_cell_range.bounds
        rowspan = max_row - min_row + 1
        colspan = max_col - min_col + 1
        merged_cells_info[(min_row, min_col)] = {'rowspan': rowspan, 'colspan': colspan}
        for r in range(min_row, max_row + 1):
            for c in range(min_col, max_col + 1):
                if r == min_row and c == min_col:
                    continue
                merged_cells_info[(r, c)] = 'skip'

    # --- ค้นหาแถวที่มี marker {footer_area_start} และ {footer_area_end} ---
    footer_start_row = None
    footer_end_row = None
    for row in ws.iter_rows():
        for cell in row:
            if cell.value and '{footer_area_start}' in str(cell.value):
                footer_start_row = cell.row
            if cell.value and '{footer_area_end}' in str(cell.value):
                footer_end_row = cell.row

    logging.info(f"Footer rows: {footer_start_row} -> {footer_end_row}")

    # --- วนลูปสร้าง HTML แยก body/footer ---
    body_rows = []
    footer_rows = []

    all_rows = list(ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column))
    for _row_idx, row_cells in enumerate(all_rows):
        row_idx = _row_idx + 1

        # ข้ามแถว marker เอง (แถวที่มี {footer_area_start} หรือ {footer_area_end})
        if row_idx == footer_start_row or row_idx == footer_end_row:
            continue

        tr_html = _build_row_html(ws, row_cells, row_idx, merged_cells_info, employee_data, border_map)

        if footer_start_row and footer_end_row and footer_start_row < row_idx < footer_end_row:
            footer_rows.append(tr_html)
        else:
            body_rows.append(tr_html)

    body_html = f'<table class="slip-table">\n{colgroup_html}\n' + "\n".join(body_rows) + "\n</table>"
    footer_html = '<table class="footer-table">\n' + "\n".join(footer_rows) + "\n</table>" if footer_rows else ""

    return body_html, footer_html

def generate_payslip_pdf(template_path, logo_path, employee_data, output_pdf_name):
    """
    ฟังก์ชันสำหรับอ่าน Excel Template, แทนที่ตัวแปร, แปลงเป็น HTML, แล้ว Export เป็น PDF
    รองรับ {footer_area_start} / {footer_area_end} ใน Excel สำหรับ PDF Footer
    """
    import tempfile

    footer_html_file = None
    try:
        logging.info(f"กำลังอ่านไฟล์ Template และจัดรูปแบบ HTML: {template_path}")

        # แทรกรหัส HTML ของ Logo ลงในตัวแปรพนักงาน เพื่อให้แทนที่ได้เลย
        logo_html = ""
        if logo_path:
            logo_base64 = get_image_as_base64(logo_path)
            if logo_base64:
                logo_html = f'<div style="position: relative;"><img src="{logo_base64}" style="position: absolute; top: 0; left: 0; max-width: 70px; height: auto; z-index: -1;" alt="Company Logo" /></div>'
        employee_data['company_logo'] = logo_html

        # 1. แปลงไฟล์ Excel เป็น HTML Table (แยก body และ footer)
        html_table, footer_table_html = excel_to_html_with_formatting(
            file_path=template_path,
            sheet_name="FORM_SLIP",
            employee_data=employee_data
        )

        # 2. สร้าง HTML หลักของสลิป
        common_style = """
            @import url('https://fonts.googleapis.com/css2?family=Sarabun:wght@400;700&display=swap');
            body {
                font-family: 'Sarabun', sans-serif;
                font-size: 14px;
                color: #333;
                margin: 0;
                padding: 0;
            }
            .slip-table {
                width: 100%;
                table-layout: fixed;
                border-collapse: collapse;
            }
            .slip-table td {
                padding: 4px 6px;
                word-wrap: break-word;
                vertical-align: middle;
            }
        """

        html_content = f"""
        <!DOCTYPE html>
        <html lang="th">
        <head>
            <meta charset="UTF-8">
            <title>Payslip - {employee_data.get('employee_name', 'Unknown')}</title>
            <style>
                @page {{
                    size: A5 landscape;
                    margin: 5mm;
                }}
                {common_style}
                .page-container {{
                    position: relative;
                }}
            </style>
        </head>
        <body>
            <div class="page-container">
                {html_table}
            </div>
        </body>
        </html>
        """

        # 3. สร้าง options สำหรับ wkhtmltopdf
        margin_all = '4mm'
        options = {
            'page-size': 'A5',
            'orientation': 'Landscape',
            'margin-top': margin_all,
            'margin-right': margin_all,
            'margin-bottom': margin_all,
            'margin-left': margin_all,
            'encoding': "UTF-8",
            'enable-local-file-access': None,
            'no-outline': None,
            'quiet': ''
        }

        # 4. ถ้ามี footer section ให้สร้างไฟล์ HTML ชั่วคราว แล้วส่งให้ wkhtmltopdf
        if footer_table_html:
            footer_page_html = f"""
            <!DOCTYPE html>
            <html lang="th">
            <head>
                <meta charset="UTF-8">
                <style>
                    {common_style}
                    html, body {{
                        margin: 0;
                        padding: 0;
                    }}
                    body {{
                        position: fixed;
                        bottom: 0;
                        left: 0;
                        width: 100%;
                    }}
                    .footer-table {{
                        width: 100%;
                        border-collapse: collapse;
                    }}
                    .footer-table td {{
                        padding: 2px 6px;
                        word-wrap: break-word;
                        vertical-align: middle;
                    }}
                </style>
            </head>
            <body>
                {footer_table_html}
            </body>
            </html>
            """
            # เขียน footer HTML ลงไฟล์ temp (wkhtmltopdf ต้องการ path ไฟล์)
            footer_html_file = tempfile.NamedTemporaryFile(
                mode='w', suffix='.html', encoding='utf-8', delete=False
            )
            footer_html_file.write(footer_page_html)
            footer_html_file.close()

            options['footer-html'] = footer_html_file.name
            options['footer-spacing'] = '0'  # ไม่มี gap ระหว่าง content กับ footer
            options['margin-bottom'] = '20mm'  # เพิ่ม margin ล่างเพื่อให้ footer ไม่ทับเนื้อหา
            logging.info(f"สร้าง Footer HTML ที่: {footer_html_file.name}")
        else:
            logging.info("ไม่พบ footer section ใน Template")

        logging.info("กำลังสร้างไฟล์ PDF ด้วย wkhtmltopdf...")

        # -------------------------------------------------------------
        # [การกำหนด Configuration สำหรับ wkhtmltopdf บน Windows / Linux]
        # กรณีรันบน Windows แล้วไม่ได้เอา wkhtmltopdf ใส่ใน System PATH
        # ให้ระบุ Path ตรงๆ ลงใน config เช่น:
        # path_wkhtmltopdf = r'C:\Program Files\wkhtmltopdf\bin\wkhtmltopdf.exe'
        # config = pdfkit.configuration(wkhtmltopdf=path_wkhtmltopdf)
        # pdfkit.from_string(html_content, output_pdf_name, options=options, configuration=config)
        # -------------------------------------------------------------

        pdfkit.from_string(html_content, output_pdf_name, options=options)

        logging.info(f"สำเร็จ! บันทึกไฟล์ PDF สลิปเงินเดือนเรียบร้อยไว้ที่: {output_pdf_name}")

    except Exception as e:
        logging.error(f"เกิดข้อผิดพลาดในการสร้างสลิปเงินเดือน: {str(e)}")
    finally:
        # ลบไฟล์ temp footer HTML หลังใช้งานเสร็จ
        if footer_html_file and os.path.exists(footer_html_file.name):
            os.unlink(footer_html_file.name)


if __name__ == "__main__":
    # -------------------------------------------------------------------
    # โค้ดตัวอย่างการเรียกใช้งาน (Mock Data & Test)
    # -------------------------------------------------------------------
    
    # 1. จำลอง Dictionary ข้อมูลพนักงาน (ตัวแปรตรงกับใน Excel {{...}})
    mock_employee = {
        "company_name": "บริษัท อินโนเวชั่น ซอฟต์ จำกัด",
        "employee_code": "INV-00123",
        "employee_name": "นายสมชาย ใจดี",
        "position": "Senior Software Engineer",
        "department": "Engineering",
        "base_salary": "85,000.00",
        "allowance": "5,000.00",
        "tax_deduction": "4,200.00",
        "social_security": "750.00",
        "total_salary": "85,050.00",
        "total_deduction_tax": "4,950.00",
        "expense_01": "800.00",
        "expense_02": "100.00",
        "morning": "500.00",
        "pay_date": "04 Feb 2026",
        "company_address": "อาคาร A ห้องเลขที่ 99 ชั้นที่ 9 เลขที่ 99 ตําบลในเมือง อําเภอเมืองพิษณุโลก จังหวัดพิษณุโลก 65000"
    }
    
    # กำหนดเส้นทางไฟล์
    test_template_path = r"d:\Code\custom_form\secret 20260204_form2.xlsx"
    # ตัวอย่างสามารถใส่ URL ข้ามมาจากเน็ตได้เลย, หรือจะเป็น local picture แบบ "logo.png" ก็ได้
    # test_logo_path = "https://www.python.org/static/img/python-logo.png" 
    test_logo_path = r"D:\Code\custom_form\Gemini_HR.png"
    output_pdf_path = "payslip_INV-00123.pdf"
    
    # [สร้างไฟล์ Excel Template Mocking หลอกๆ เพื่อให้เทสโค้ดผ่านโดยไม่ Error หากไม่มีไฟล์นี้]
    if not os.path.exists(test_template_path):
        logging.info(f"ไม่พบไฟล์ {test_template_path} ทำการสร้าง Dummy Template...")
        # สร้าง Dummy โครงสร้าง Layout สลิปแบบง่ายๆ เป็น List สำหรับ openpyxl
        df_mock_data = [
            ["", "{company_logo}", "{company_name}", ""],
            ["รหัสพนักงาน:", "{employee_code}", "ชื่อ-นามสกุล:", "{employee_name}"],
            ["ตำแหน่ง:", "{position}", "แผนก:", "{department}"],
            ["", "", "", ""],
            ["รายรับ", "", "รายการหัก", ""],
            ["เงินเดือนพื้นฐาน:", "{base_salary}", "หักภาษี ณ ที่จ่าย:", "{tax_deduction}"],
            ["เบี้ยเลี้ยง:", "{allowance}", "หักประกันสังคม:", "{social_security}"],
            ["", "", "", ""],
            ["", "", "รับสุทธิ:", "{net_salary}"]
        ]
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "FORM_SLIP"
        for row_data in df_mock_data:
            ws.append(row_data)
            
        # สร้าง Dummy ของการผสานเซลล์ (ทดลองรวม A1 กับ B1)
        ws.merge_cells('A1:B1')
        ws.column_dimensions['A'].width = 15
        ws.column_dimensions['B'].width = 20
        ws.column_dimensions['C'].width = 15
        ws.column_dimensions['D'].width = 25
        
        wb.save(test_template_path)
            
    # เรียกใช้ฟังก์ชันหลัก
    generate_payslip_pdf(
        template_path=test_template_path,
        logo_path=test_logo_path,
        employee_data=mock_employee,
        output_pdf_name=output_pdf_path
    )
