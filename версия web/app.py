from pathlib import Path
import os
from flask import Flask, render_template, request, redirect, url_for, flash, send_file
from dotenv import load_dotenv
from werkzeug.utils import secure_filename
from database import get_connection
from reports import create_docx, create_xlsx, create_pdf, create_record_report, create_all_archive
from importer import import_from_excel

BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")
app = Flask(__name__)
app.secret_key = os.getenv("FLASK_SECRET_KEY", "change-this-secret-key")
app.config["MAX_CONTENT_LENGTH"] = 8 * 1024 * 1024
UPLOAD_DIR = BASE_DIR / "uploads"
UPLOAD_DIR.mkdir(exist_ok=True)


def ensure_equipment_problem_column():
    # Добавляет поле описания поломки в существующую таблицу, если его ещё нет.
    with get_connection() as db:
        db.execute("ALTER TABLE equipment_units ADD COLUMN IF NOT EXISTS problem_description TEXT")

def page_data():
    with get_connection() as db:
        stats = db.execute("""
            SELECT (SELECT COUNT(*) FROM equipment_units) AS equipment_count,
                   (SELECT COUNT(*) FROM cabinets) AS cabinet_count,
                   (SELECT COUNT(*) FROM repair_records) AS repair_count,
                   (SELECT COUNT(*) FROM repair_records r JOIN statuses s ON s.status_id=r.status_id
                    WHERE s.status_group='Ремонт' AND s.status_name ILIKE '%выполн%') AS completed_repairs
        """).fetchone()
    return stats

@app.route('/')
def index():
    try:
        stats = page_data()
        with get_connection() as db:
            recent = db.execute("""
                SELECT e.equipment_name, e.inventory_number, s.status_name, c.cabinet_number
                FROM equipment_units e LEFT JOIN statuses s ON s.status_id=e.status_id
                LEFT JOIN cabinets c ON c.cabinet_id=e.cabinet_id
                ORDER BY e.equipment_id DESC LIMIT 6
            """).fetchall()
        return render_template('index.html', stats=stats, recent=recent)
    except Exception as exc:
        return render_template('error.html', message=str(exc)), 500

@app.route('/catalog')
def catalog():
    return render_template('catalog.html', stats=page_data())

@app.route('/equipment')
def equipment():
    ensure_equipment_problem_column()
    q = request.args.get('q', '').strip()
    status_id = request.args.get('status', '').strip()
    cabinet_id = request.args.get('cabinet', '').strip()
    sql = """SELECT e.*, s.status_name, c.cabinet_number, emp.full_name AS responsible_name,
                   tech.full_name AS technician_name
            FROM equipment_units e LEFT JOIN statuses s ON s.status_id=e.status_id
            LEFT JOIN cabinets c ON c.cabinet_id=e.cabinet_id
            LEFT JOIN employees emp ON emp.employee_id=e.responsible_employee_id
            LEFT JOIN employees tech ON tech.employee_id=e.technician_id
            WHERE (%s = '' OR e.equipment_name ILIKE %s OR e.inventory_number ILIKE %s
                   OR COALESCE(e.manufacturer,'') ILIKE %s OR COALESCE(c.cabinet_number,'') ILIKE %s
                   OR COALESCE(e.problem_description,'') ILIKE %s)
              AND (%s = '' OR e.status_id::text = %s)
              AND (%s = '' OR e.cabinet_id::text = %s)
            ORDER BY e.equipment_id"""
    pattern = f'%{q}%'
    with get_connection() as db:
        rows = db.execute(sql, (q, pattern, pattern, pattern, pattern, pattern, status_id, status_id, cabinet_id, cabinet_id)).fetchall()
        statuses = db.execute("SELECT status_id,status_name FROM statuses WHERE status_group='Техника' ORDER BY status_name").fetchall()
        cabinets_list = db.execute("SELECT cabinet_id,cabinet_number FROM cabinets ORDER BY cabinet_number").fetchall()
    return render_template('equipment.html', rows=rows, q=q, selected_status=status_id,
                           selected_cabinet=cabinet_id, statuses=statuses, cabinets=cabinets_list)

def form_options():
    with get_connection() as db:
        return {
            'statuses': db.execute("SELECT status_id,status_name FROM statuses WHERE status_group='Техника' ORDER BY status_name").fetchall(),
            'cabinets': db.execute("SELECT cabinet_id,cabinet_number FROM cabinets ORDER BY cabinet_number").fetchall(),
            'employees': db.execute("SELECT employee_id,full_name FROM employees ORDER BY full_name").fetchall()
        }

def equipment_form_data():
    return {
        'equipment_name': request.form.get('equipment_name','').strip(),
        'inventory_number': request.form.get('inventory_number','').strip(),
        'manufacturer': request.form.get('manufacturer','').strip() or None,
        'purchase_date': request.form.get('purchase_date') or None,
        'status_id': request.form.get('status_id') or None,
        'cabinet_id': request.form.get('cabinet_id') or None,
        'responsible_employee_id': request.form.get('responsible_employee_id') or None,
        'technician_id': request.form.get('technician_id') or None,
        'problem_description': request.form.get('problem_description', '').strip() or None,
    }

@app.route('/equipment/add', methods=['GET','POST'])
def add_equipment():
    ensure_equipment_problem_column()
    if request.method == 'POST':
        data=equipment_form_data()
        if not data['equipment_name'] or not data['inventory_number'] or not data['status_id']:
            flash('Заполните название, инвентарный номер и статус.', 'error')
        else:
            with get_connection() as db:
                db.execute("""INSERT INTO equipment_units
                    (equipment_name,inventory_number,manufacturer,purchase_date,status_id,cabinet_id,responsible_employee_id,technician_id,problem_description)
                    VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)""", tuple(data.values()))
            flash('Техника добавлена.', 'success'); return redirect(url_for('equipment'))
    return render_template('equipment_form.html', title='Добавить технику', item=None, **form_options())

@app.route('/equipment/<int:item_id>/edit', methods=['GET','POST'])
def edit_equipment(item_id):
    ensure_equipment_problem_column()
    with get_connection() as db:
        item=db.execute('SELECT * FROM equipment_units WHERE equipment_id=%s',(item_id,)).fetchone()
    if not item: flash('Запись не найдена.','error'); return redirect(url_for('equipment'))
    if request.method == 'POST':
        data=equipment_form_data()
        if not data['equipment_name'] or not data['inventory_number'] or not data['status_id']:
            flash('Заполните обязательные поля.','error')
        else:
            with get_connection() as db:
                db.execute("""UPDATE equipment_units SET equipment_name=%s,inventory_number=%s,manufacturer=%s,
                    purchase_date=%s,status_id=%s,cabinet_id=%s,responsible_employee_id=%s,technician_id=%s,problem_description=%s
                    WHERE equipment_id=%s""", (*data.values(),item_id))
            flash('Изменения сохранены.','success'); return redirect(url_for('equipment'))
    return render_template('equipment_form.html', title='Изменить технику', item=item, **form_options())

@app.post('/equipment/<int:item_id>/delete')
def delete_equipment(item_id):
    try:
        with get_connection() as db: db.execute('DELETE FROM equipment_units WHERE equipment_id=%s',(item_id,))
        flash('Запись удалена.','success')
    except Exception:
        flash('Не удалось удалить: возможно, для этой техники уже есть записи о ремонте.','error')
    return redirect(url_for('equipment'))

@app.route('/cabinets')
def cabinets():
    q = request.args.get('q', '').strip()
    pattern = f'%{q}%'
    with get_connection() as db:
        rows=db.execute("""SELECT c.cabinet_id,c.cabinet_number,e.full_name AS responsible_name,
            COUNT(u.equipment_id) AS equipment_count FROM cabinets c
            LEFT JOIN employees e ON e.employee_id=c.responsible_employee_id
            LEFT JOIN equipment_units u ON u.cabinet_id=c.cabinet_id
            WHERE (%s = '' OR c.cabinet_number ILIKE %s OR COALESCE(e.full_name,'') ILIKE %s)
            GROUP BY c.cabinet_id,e.full_name ORDER BY c.cabinet_number""", (q, pattern, pattern)).fetchall()
    return render_template('cabinets.html', rows=rows, q=q)


def cabinet_form_options():
    with get_connection() as db:
        return db.execute('SELECT employee_id, full_name FROM employees ORDER BY full_name').fetchall()


@app.route('/cabinets/add', methods=['GET', 'POST'])
def add_cabinet():
    if request.method == 'POST':
        number = request.form.get('cabinet_number', '').strip()
        responsible_id = request.form.get('responsible_employee_id') or None
        if not number:
            flash('Укажите номер кабинета.', 'error')
        else:
            try:
                with get_connection() as db:
                    db.execute(
                        'INSERT INTO cabinets (cabinet_number, responsible_employee_id) VALUES (%s, %s)',
                        (number, responsible_id)
                    )
                flash('Кабинет добавлен.', 'success')
                return redirect(url_for('cabinets'))
            except Exception as exc:
                if 'unique' in str(exc).lower() or 'duplicate' in str(exc).lower():
                    flash('Кабинет с таким номером уже существует.', 'error')
                else:
                    flash(f'Не удалось добавить кабинет: {exc}', 'error')
    return render_template('cabinet_form.html', title='Добавить кабинет', item=None,
                           employees=cabinet_form_options())


@app.route('/cabinets/<int:item_id>/edit', methods=['GET', 'POST'])
def edit_cabinet(item_id):
    with get_connection() as db:
        item = db.execute('SELECT * FROM cabinets WHERE cabinet_id=%s', (item_id,)).fetchone()
    if not item:
        flash('Кабинет не найден.', 'error')
        return redirect(url_for('cabinets'))

    if request.method == 'POST':
        number = request.form.get('cabinet_number', '').strip()
        responsible_id = request.form.get('responsible_employee_id') or None
        if not number:
            flash('Укажите номер кабинета.', 'error')
        else:
            try:
                with get_connection() as db:
                    db.execute('''UPDATE cabinets
                                  SET cabinet_number=%s, responsible_employee_id=%s
                                  WHERE cabinet_id=%s''', (number, responsible_id, item_id))
                flash('Изменения кабинета сохранены.', 'success')
                return redirect(url_for('cabinets'))
            except Exception as exc:
                if 'unique' in str(exc).lower() or 'duplicate' in str(exc).lower():
                    flash('Кабинет с таким номером уже существует.', 'error')
                else:
                    flash(f'Не удалось сохранить изменения: {exc}', 'error')

    return render_template('cabinet_form.html', title='Изменить кабинет', item=item,
                           employees=cabinet_form_options())

@app.route('/repairs')
def repairs():
    q = request.args.get('q', '').strip()
    status_id = request.args.get('status', '').strip()
    pattern = f'%{q}%'
    with get_connection() as db:
        rows=db.execute("""SELECT r.*,e.equipment_name,e.inventory_number,s.status_name,emp.full_name AS technician_name
            FROM repair_records r LEFT JOIN equipment_units e ON e.equipment_id=r.equipment_id
            LEFT JOIN statuses s ON s.status_id=r.status_id
            LEFT JOIN employees emp ON emp.employee_id=r.technician_id
            WHERE (%s = '' OR COALESCE(e.equipment_name,'') ILIKE %s OR COALESCE(e.inventory_number,'') ILIKE %s
                   OR COALESCE(r.problem_description,'') ILIKE %s OR COALESCE(emp.full_name,'') ILIKE %s)
              AND (%s = '' OR r.status_id::text = %s)
            ORDER BY r.repair_id DESC""", (q, pattern, pattern, pattern, pattern, status_id, status_id)).fetchall()
        equipment_rows=db.execute('SELECT equipment_id,equipment_name,inventory_number FROM equipment_units ORDER BY equipment_name').fetchall()
        statuses=db.execute("SELECT status_id,status_name FROM statuses WHERE status_group='Ремонт' ORDER BY status_name").fetchall()
        employees=db.execute('SELECT employee_id,full_name FROM employees ORDER BY full_name').fetchall()
    return render_template('repairs.html', rows=rows, equipment=equipment_rows, statuses=statuses,
                           employees=employees, q=q, selected_status=status_id)

@app.post('/repairs/add')
def add_repair():
    fields=[request.form.get('equipment_id'),request.form.get('received_date'),request.form.get('problem_description','').strip(),request.form.get('status_id'),request.form.get('technician_id') or None,request.form.get('repair_cost') or '0',request.form.get('completed_date') or None]
    if not fields[0] or not fields[1] or not fields[3]:
        flash('Укажите технику, дату поступления и статус ремонта.','error')
    else:
        with get_connection() as db:
            db.execute("""INSERT INTO repair_records(equipment_id,received_date,problem_description,status_id,technician_id,repair_cost,completed_date)
                VALUES (%s,%s,%s,%s,%s,%s,%s)""", fields)
        flash('Запись о ремонте добавлена.','success')
    return redirect(url_for('repairs'))

@app.post('/repairs/<int:repair_id>/delete')
def delete_repair(repair_id):
    with get_connection() as db: db.execute('DELETE FROM repair_records WHERE repair_id=%s',(repair_id,))
    flash('Запись о ремонте удалена.','success'); return redirect(url_for('repairs'))

@app.route('/reports')
def reports():
    return render_template('reports.html')


@app.get('/reports/all')
def download_all_reports():
    path = create_all_archive()
    return send_file(path, as_attachment=True, download_name=path.name)


@app.get('/reports/<kind>')
def download_report(kind):
    creators = {'docx': create_docx, 'xlsx': create_xlsx, 'pdf': create_pdf}
    if kind not in creators:
        return 'Формат не найден', 404
    path = creators[kind]()
    return send_file(path, as_attachment=True, download_name=path.name)


@app.get('/reports/record/<entity>/<int:item_id>/<kind>')
def download_record_report(entity, item_id, kind):
    try:
        path = create_record_report(entity, item_id, kind)
    except LookupError:
        return 'Запись не найдена', 404
    except ValueError:
        return 'Неверный формат или тип записи', 404
    return send_file(path, as_attachment=True, download_name=path.name)

@app.route('/import', methods=['GET','POST'])
def import_excel():
    if request.method=='POST':
        file=request.files.get('file')
        if not file or not file.filename:
            flash('Выберите Excel-файл.','error')
        elif Path(file.filename).suffix.lower() not in ('.xlsx','.xlsm'):
            flash('Поддерживаются файлы .xlsx и .xlsm.','error')
        else:
            safe_name=secure_filename(file.filename)
            path=UPLOAD_DIR / safe_name
            file.save(path)
            try:
                count=import_from_excel(path)
                flash(f'Импорт завершён. Добавлено записей: {count}.','success')
            except Exception as exc: flash(f'Ошибка импорта: {exc}','error')
            finally: path.unlink(missing_ok=True)
    return render_template('import.html')

@app.errorhandler(413)
def too_large(_): return 'Файл слишком большой. Максимальный размер — 8 МБ.',413

if __name__ == '__main__':
    app.run(host='127.0.0.1', port=5000, debug=True)

#python main.py