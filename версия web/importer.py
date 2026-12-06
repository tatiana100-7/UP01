from openpyxl import load_workbook
from database import get_connection

def import_from_excel(filename):
    """Столбцы: название, инв. номер, производитель, дата покупки,
    ID статуса, ID кабинета, ID ответственного, ID техника."""
    workbook=load_workbook(filename,data_only=True)
    sheet=workbook.active
    count=0
    with get_connection() as db:
        for number,row in enumerate(sheet.iter_rows(min_row=2,values_only=True),start=2):
            if not row or not row[0]: continue
            if len(row)<8: raise ValueError(f'В строке {number} должно быть 8 столбцов.')
            cursor=db.execute("""INSERT INTO equipment_units
                (equipment_name,inventory_number,manufacturer,purchase_date,status_id,cabinet_id,responsible_employee_id,technician_id)
                VALUES (%s,%s,%s,%s,%s,%s,%s,%s) ON CONFLICT (inventory_number) DO NOTHING""",tuple(row[:8]))
            count += cursor.rowcount
    workbook.close()
    return count
