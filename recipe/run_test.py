from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook

from ExcelCSVParseHelper import insert_data_to_excel, parse_range
from LockFileSemaphore import FileLock


with TemporaryDirectory() as directory:
    workbook_path = Path(directory) / "report.xlsx"
    lock_path = workbook_path.with_suffix(".lock")
    workbook = Workbook()
    sheet = workbook.active.title
    workbook.save(workbook_path)
    workbook.close()

    with FileLock(lock_path):
        try:
            with FileLock(lock_path, timeout=0, retry_interval=0):
                raise AssertionError("A second writer acquired the workbook lock")
        except TimeoutError:
            pass
        insert_data_to_excel(str(workbook_path), {"A1": 47}, sheet_arg=sheet)

    with FileLock(lock_path, timeout=0):
        assert parse_range(str(workbook_path), sheet, 1, 1, 1, 1) == [47]

print("Verified the workbook update, lock contention, and readback after release.")
