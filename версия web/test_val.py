# pytest "версия web/test_val.py" -v
# pytest test_val.py -v
from reports import val


# позитивные тесты (нормальные значения) 

def test_val_обычная_строка():
    assert val("Исправна") == "Исправна"


def test_val_число():
    assert val(42) == "42"


def test_val_ноль():
    assert val(0) == "0"


def test_val_дробное_число():
    assert val(1200.5) == "1200.5"


def test_val_дата():
    from datetime import date
    assert val(date(2026, 12, 4)) == "2026-12-04"


def test_val_True():
    assert val(True) == "True"


def test_val_False():
    assert val(False) == "False"


# негативные тесты (пустые и проблемные значения) 

def test_val_None_возвращает_тире():
    assert val(None) == "—"


def test_val_пустая_строка_возвращает_тире():
    assert val("") == "—"


def test_val_тире_это_длинное_а_не_короткое():
    # Проверяем, что это именно длинное тире (—), а не дефис (-)
    result = val(None)
    assert result != "-"
    assert result == "—"


def test_val_пробелы_не_считаются_пустыми():
    # Строка из пробелов — это не пусто
    assert val("   ") == "   "
    assert val("   ") != "—"


def test_val_ноль_не_становится_тире():
    # 0 — это валидное значение, не должно превратиться в тире
    assert val(0) != "—"


def test_val_False_не_становится_тире():
    # False — это валидное значение
    assert val(False) != "—"

