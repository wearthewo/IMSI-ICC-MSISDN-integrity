import pytest
import openpyxl


@pytest.fixture
def clean_xlsx(tmp_path):
    path = tmp_path / "clean.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "SIM Data"
    ws.append(["IMSI", "ICCID", "MSISDN", "CustomerName"])
    rows = [
        ("310150123456789", "89883030000123456781", "15551234567", "Alice"),
        ("310150123456790", "89883030000123456782", "15551234568", "Nikos"),
    ]
    for r in rows:
        ws.append(list(r))
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=2):
        for cell in row:
            cell.number_format = "@"
    wb.save(path)
    return str(path)


@pytest.fixture
def corrupted_xlsx(tmp_path):
    path = tmp_path / "corrupted.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "SIM Data"
    ws.append(["IMSI", "ICCID", "MSISDN", "CustomerName"])
    # correct, text-formatted - should stay clean
    ws.append(["310150123456789", "89883030000123456781", "15551234567", "Alice"])
    # ICCID entered as a huge number - classic precision-loss corruption
    ws.append(["310150123456790", 8988303000012345679, "15551234568", "Nikos"])
    # IMSI too short, stored as a number
    ws.append([310150123456, "89883030000123456782", "15551234569", "Maria"])
    # ICCID too short / wrong prefix
    ws.append(["310150123456791", "12345678901234567", "15551234570", "Petros"])
    wb.save(path)
    return str(path)
