from pathlib import Path
from datetime import date
import os
import zipfile
import re

from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, KeepTogether

from database import get_connection

OUTPUT_DIR = Path(__file__).resolve().parent / "output"
OUTPUT_DIR.mkdir(exist_ok=True)
TODAY = date.today().strftime("%d.%m.%Y")


def get_equipment():
    with get_connection() as db:
        return db.execute("""SELECT e.equipment_id,e.equipment_name,e.inventory_number,e.manufacturer,
            e.purchase_date,s.status_name,c.cabinet_number,emp.full_name AS responsible_name,
            e.problem_description
            FROM equipment_units e
            LEFT JOIN statuses s ON s.status_id=e.status_id
            LEFT JOIN cabinets c ON c.cabinet_id=e.cabinet_id
            LEFT JOIN employees emp ON emp.employee_id=e.responsible_employee_id
            ORDER BY e.equipment_id""").fetchall()


def get_repairs():
    with get_connection() as db:
        return db.execute("""SELECT r.repair_id,e.equipment_name,e.inventory_number,r.received_date,
            r.completed_date,r.problem_description,s.status_name,r.repair_cost,
            emp.full_name AS technician_name
            FROM repair_records r
            LEFT JOIN equipment_units e ON e.equipment_id=r.equipment_id
            LEFT JOIN statuses s ON s.status_id=r.status_id
            LEFT JOIN employees emp ON emp.employee_id=r.technician_id
            ORDER BY r.repair_id""").fetchall()


def get_cabinets():
    with get_connection() as db:
        return db.execute("""SELECT c.cabinet_id,c.cabinet_number,
            emp.full_name AS responsible_name,COUNT(e.equipment_id) AS equipment_count
            FROM cabinets c
            LEFT JOIN employees emp ON emp.employee_id=c.responsible_employee_id
            LEFT JOIN equipment_units e ON e.cabinet_id=c.cabinet_id
            GROUP BY c.cabinet_id,emp.full_name
            ORDER BY c.cabinet_number""").fetchall()


def val(value):
    return str(value) if value not in (None, "") else "—"


def safe_filename(value):
    value = re.sub(r"[^0-9A-Za-zА-Яа-яЁё._ -]+", "_", str(value or "Запись"))
    return re.sub(r"\s+", "_", value).strip("_.")[:90] or "Запись"


def setup_doc(doc):
    section = doc.sections[0]
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)
    section.left_margin = Cm(3)
    section.right_margin = Cm(1.5)
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.paragraph_format.line_spacing = 1.15
    normal.paragraph_format.space_after = Pt(3)


def centered(doc, text, size=14, bold=False):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.bold = bold
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    return p


def signature_line(doc, role):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(f"{role}:  ____________________   /____________________/   (условная подпись)")
    r.font.name = "Times New Roman"
    r.font.size = Pt(10)


def add_doc_table(doc, rows):
    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for cell, text in zip(table.rows[0].cells, ("Показатель", "Значение")):
        cell.text = text
        for run in cell.paragraphs[0].runs:
            run.bold = True
            run.font.name = "Times New Roman"
            run.font.size = Pt(11)
    for label, value in rows:
        cells = table.add_row().cells
        cells[0].text = str(label)
        cells[1].text = val(value)
        for cell in cells:
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(11)
    return table


def pdf_font():
    windows = os.environ.get("WINDIR", "C:/Windows")
    candidates = [
        os.path.join(windows, "Fonts", "times.ttf"),
        os.path.join(windows, "Fonts", "arial.ttf"),
        "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf",
        "/usr/share/fonts/truetype/liberation2/LiberationSerif-Regular.ttf",
    ]
    for path in candidates:
        if os.path.exists(path):
            try:
                pdfmetrics.registerFont(TTFont("ReportFont", path))
                return "ReportFont"
            except Exception:
                pass
    return "Helvetica"


def paragraph(text, style):
    text = val(text).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace("\n", "<br/>")
    return Paragraph(text, style)


def make_defect_pdf(path, repairs=None, single=None):
    font = pdf_font()
    styles = getSampleStyleSheet()
    body = ParagraphStyle("DefectBody", parent=styles["BodyText"], fontName=font, fontSize=8, leading=10)
    small = ParagraphStyle("DefectSmall", parent=body, fontSize=7, leading=8)
    title = ParagraphStyle("DefectTitle", parent=body, fontSize=12, leading=15, alignment=TA_CENTER)
    right = ParagraphStyle("DefectRight", parent=body, alignment=TA_RIGHT)
    doc = SimpleDocTemplate(str(path), pagesize=A4, rightMargin=13*mm, leftMargin=13*mm,
                            topMargin=12*mm, bottomMargin=12*mm)
    story = [
        paragraph("УТВЕРЖДАЮ<br/>Руководитель организации<br/>________________ /________________/<br/>«____» __________ 20___ г.", right),
        Spacer(1, 5*mm),
        paragraph("ДЕФЕКТНАЯ ВЕДОМОСТЬ", title),
        paragraph("на неисправное компьютерное оборудование", ParagraphStyle("Sub", parent=body, alignment=TA_CENTER)),
        Spacer(1, 3*mm),
    ]
    if single:
        r = single
        details = [
            [paragraph("Место составления", body), paragraph("Учебное заведение", body), paragraph("Дата", body), paragraph(TODAY, body)],
            [paragraph("Оборудование", body), paragraph(val(r.get("equipment_name")), body), paragraph("Инвентарный №", body), paragraph(val(r.get("inventory_number")), body)],
            [paragraph("Статус", body), paragraph(val(r.get("status_name")), body), paragraph("Кабинет / техник", body), paragraph(val(r.get("technician_name")), body)],
        ]
        story.append(Table(details, colWidths=[30*mm, 55*mm, 30*mm, 65*mm]))
        story.append(Spacer(1, 3*mm))
        table_rows = [[paragraph("№", small), paragraph("Выявленная неисправность", small), paragraph("Дата поступления", small), paragraph("Дата завершения", small), paragraph("Стоимость, руб.", small)]]
        table_rows.append([paragraph("1", small), paragraph(r.get("problem_description"), small), paragraph(r.get("received_date"), small), paragraph(r.get("completed_date"), small), paragraph(r.get("repair_cost"), small)])
    else:
        repairs = repairs or []
        details = [[paragraph("Место составления", body), paragraph("Учебное заведение", body), paragraph("Дата", body), paragraph(TODAY, body)]]
        story.append(Table(details, colWidths=[30*mm, 85*mm, 20*mm, 45*mm]))
        story.append(Spacer(1, 3*mm))
        table_rows = [[paragraph("№", small), paragraph("Оборудование / инв. №", small), paragraph("Характеристика выявленного дефекта", small), paragraph("Статус / исполнитель", small), paragraph("Срок / стоимость", small)]]
        for i, r in enumerate(repairs, 1):
            table_rows.append([
                paragraph(i, small),
                paragraph(f"{r.get('equipment_name')}<br/>Инв. № {r.get('inventory_number')}", small),
                paragraph(r.get("problem_description"), small),
                paragraph(f"{r.get('status_name')}<br/>{r.get('technician_name')}", small),
                paragraph(f"{r.get('completed_date') or 'Не завершён'}<br/>{r.get('repair_cost')} руб.", small),
            ])
    table = Table(table_rows, colWidths=[9*mm, 39*mm, 62*mm, 38*mm, 32*mm], repeatRows=1)
    table.setStyle(TableStyle([
        ("GRID", (0,0), (-1,-1), .55, colors.black),
        ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#E8E8E8")),
        ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
        ("ALIGN", (0,0), (0,-1), "CENTER"),
        ("LEFTPADDING", (0,0), (-1,-1), 4), ("RIGHTPADDING", (0,0), (-1,-1), 4),
        ("TOPPADDING", (0,0), (-1,-1), 6), ("BOTTOMPADDING", (0,0), (-1,-1), 6),
    ]))
    story.extend([table, Spacer(1, 5*mm)])
    if single:
        conclusion = single.get("problem_description") or "Требуется проверка технического состояния оборудования."
    else:
        conclusion = f"По результатам осмотра зафиксировано записей: {len(repairs or [])}. Решение о ремонте принимается ответственными лицами."
    story.extend([
        paragraph(f"Заключение комиссии: {conclusion}", body),
        Spacer(1, 5*mm),
        paragraph("Председатель комиссии: ____________________ /____________________/ (условная подпись)", body),
        paragraph("Члены комиссии: _________________________ /____________________/ (условная подпись)", body),
        paragraph("                         _________________________ /____________________/ (условная подпись)", body),
        Spacer(1, 3*mm),
        paragraph("Поля для подписей оставлены для заполнения уполномоченными лицами.", small),
    ])
    doc.build(story)
    return path


def equipment_inventory_xlsx(path=None, records=None):
    records = get_equipment() if records is None else records
    wb = Workbook()
    ws = wb.active
    ws.title = "Инвентаризация"
    ws.merge_cells("A1:I1")
    ws["A1"] = "Инвентаризационная ведомость"
    ws["A1"].font = Font(name="Times New Roman", size=18, bold=True, color="667447")
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 34
    ws.merge_cells("A2:I2")
    ws["A2"] = f"Учёт компьютерной техники учебного заведения    Дата: {TODAY}"
    ws["A2"].font = Font(name="Times New Roman", size=10, italic=True, color="667447")
    headers = ["№", "Инвентарный номер", "Наименование", "Производитель", "Дата покупки", "Кабинет", "Статус", "Ответственный", "Описание неисправности"]
    ws.append(headers)
    for n, r in enumerate(records, 1):
        ws.append([n, val(r.get("inventory_number")), val(r.get("equipment_name")), val(r.get("manufacturer")),
                   val(r.get("purchase_date")), val(r.get("cabinet_number")), val(r.get("status_name")),
                   val(r.get("responsible_name")), val(r.get("problem_description"))])
    green = "DCE6C5"
    pale = "F1F4E9"
    edge = Side(style="thin", color="D5DCC7")
    for cell in ws[3]:
        cell.font = Font(name="Times New Roman", size=9, bold=True, color="4D5838")
        cell.fill = PatternFill("solid", fgColor=green)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=Side(style="medium", color="AAB58C"))
    ws.row_dimensions[3].height = 34
    for row in ws.iter_rows(min_row=4):
        for cell in row:
            cell.font = Font(name="Times New Roman", size=9, color="333333")
            cell.fill = PatternFill("solid", fgColor=(pale if cell.row % 2 == 0 else "FFFFFF"))
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            cell.border = Border(bottom=edge)
        ws.row_dimensions[row[0].row].height = 28
    widths = [6, 20, 25, 20, 15, 12, 17, 26, 34]
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:I{ws.max_row}"
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:3"
    if path is None:
        path = OUTPUT_DIR / "Инвентаризационная_ведомость.xlsx"
    wb.save(path)
    return path


def equipment_act_docx(path=None, record=None, records=None):
    doc = Document()
    setup_doc(doc)
    centered(doc, "УЧЁТ КОМПЬЮТЕРНОЙ ТЕХНИКИ УЧЕБНОГО ЗАВЕДЕНИЯ", 12, True)
    doc.add_paragraph("")
    centered(doc, "АКТ ПРИЁМКИ КОМПЬЮТЕРНОЙ ТЕХНИКИ", 15, True)
    centered(doc, f"№ ________ от «____» __________ 20___ г.", 11)
    doc.add_paragraph("Комиссия произвела приёмку компьютерной техники и проверила комплектность и внешнее состояние.")
    rows = []
    if record:
        rows = [record]
    else:
        rows = records if records is not None else get_equipment()
    for index, r in enumerate(rows, 1):
        doc.add_heading(f"Оборудование № {index}", level=2)
        add_doc_table(doc, [
            ("Наименование", r.get("equipment_name")), ("Инвентарный номер", r.get("inventory_number")),
            ("Производитель", r.get("manufacturer")), ("Дата приобретения", r.get("purchase_date")),
            ("Кабинет", r.get("cabinet_number")), ("Статус", r.get("status_name")),
            ("Ответственный", r.get("responsible_name")), ("Описание неисправности", r.get("problem_description")),
        ])
    doc.add_paragraph("Заключение: техника принята к учёту. Замечания указаны в соответствующих полях.")
    doc.add_paragraph(f"Дата формирования: {TODAY}")
    signature_line(doc, "Представитель комиссии")
    signature_line(doc, "Материально ответственное лицо")
    doc.add_paragraph("Подписи в документе не проставлены автоматически и предназначены для заполнения ответственными лицами.")
    if path is None:
        path = OUTPUT_DIR / "Акт_приёмки_техники.docx"
    doc.save(path)
    return path


def record_fields(entity, record):
    if entity == "equipment":
        return "Карточка единицы техники", [
            ("ID", record["equipment_id"]), ("Наименование", record["equipment_name"]),
            ("Инвентарный номер", record["inventory_number"]), ("Производитель", record["manufacturer"]),
            ("Дата покупки", record["purchase_date"]), ("Статус", record["status_name"]),
            ("Кабинет", record["cabinet_number"]), ("Ответственный", record["responsible_name"]),
            ("Описание проблемы", record["problem_description"]),
        ]
    if entity == "cabinet":
        return "Карточка кабинета", [("ID", record["cabinet_id"]), ("Номер кабинета", record["cabinet_number"]),
            ("Ответственный", record["responsible_name"]), ("Количество единиц техники", record["equipment_count"])]
    return "Карточка ремонта", [("ID", record["repair_id"]), ("Техника", record["equipment_name"]),
        ("Инвентарный номер", record["inventory_number"]), ("Дата поступления", record["received_date"]),
        ("Дата завершения", record["completed_date"]), ("Описание проблемы", record["problem_description"]),
        ("Статус", record["status_name"]), ("Техник", record["technician_name"]), ("Стоимость, руб.", record["repair_cost"])]


def create_record_report(entity, item_id, kind):
    if kind not in ("docx", "xlsx", "pdf"):
        raise ValueError("Неизвестный формат")
    loaders = {"equipment": (get_equipment, "equipment_id"), "cabinet": (get_cabinets, "cabinet_id"), "repair": (get_repairs, "repair_id")}
    if entity not in loaders:
        raise ValueError("Неизвестный тип записи")
    loader, id_field = loaders[entity]
    record = next((row for row in loader() if int(row[id_field]) == item_id), None)
    if record is None:
        raise LookupError("Запись не найдена")
    title, fields = record_fields(entity, record)
    if entity == "equipment":
        base = f"Техника_{safe_filename(record['equipment_name'])}_{safe_filename(record['inventory_number'])}"
    elif entity == "cabinet":
        base = f"Кабинет_{safe_filename(record['cabinet_number'])}"
    else:
        base = f"Ремонт_№{item_id}_{safe_filename(record['equipment_name'])}"
    output = OUTPUT_DIR / f"{base}.{kind}"
    if kind == "docx":
        doc = Document(); setup_doc(doc); centered(doc, title.upper(), 15, True)
        centered(doc, f"Учёт компьютерной техники учебного заведения · {TODAY}", 10)
        add_doc_table(doc, fields)
        signature_line(doc, "Ответственное лицо")
        doc.save(output)
    elif kind == "xlsx":
        wb = Workbook(); ws = wb.active; ws.title = "Карточка"
        ws.append([title, ""]); ws.merge_cells("A1:B1")
        ws.append(["Показатель", "Значение"])
        for label, value in fields: ws.append([label, val(value)])
        for cell in ws[1] + ws[2]:
            cell.font = Font(name="Times New Roman", size=12, bold=True, color="4D5838")
            cell.fill = PatternFill("solid", fgColor="DCE6C5")
        for row in ws.iter_rows():
            for cell in row: cell.alignment = Alignment(vertical="top", wrap_text=True)
        ws.column_dimensions["A"].width = 32; ws.column_dimensions["B"].width = 58
        ws.sheet_view.showGridLines = False
        wb.save(output)
    else:
        if entity == "repair":
            make_defect_pdf(output, single=record)
        else:
            font = pdf_font(); styles = getSampleStyleSheet()
            body = ParagraphStyle("Card", parent=styles["BodyText"], fontName=font, fontSize=10, leading=14)
            data = [[paragraph("Показатель", body), paragraph("Значение", body)]]
            data += [[paragraph(k, body), paragraph(v, body)] for k, v in fields]
            table = Table(data, colWidths=[55*mm, 120*mm])
            table.setStyle(TableStyle([("GRID",(0,0),(-1,-1),.5,colors.black),("BACKGROUND",(0,0),(-1,0),colors.HexColor("#DCE6C5")),("VALIGN",(0,0),(-1,-1),"TOP")]))
            SimpleDocTemplate(str(output), pagesize=A4).build([paragraph(title.upper(), ParagraphStyle("T", parent=body, alignment=TA_CENTER, fontSize=14)), Spacer(1,8*mm), table])
    return output


def create_docx():
    return equipment_act_docx()


def create_xlsx():
    return equipment_inventory_xlsx()


def create_pdf():
    return make_defect_pdf(OUTPUT_DIR / "Дефектная_ведомость.pdf", repairs=get_repairs())


def create_all_archive():
    files = [create_docx(), create_xlsx(), create_pdf()]
    archive_path = OUTPUT_DIR / "Комплект_документов_по_учёту_техники.zip"
    with zipfile.ZipFile(archive_path, "w", zipfile.ZIP_DEFLATED) as archive:
        for file_path in files:
            archive.write(file_path, arcname=file_path.name)
    return archive_path
