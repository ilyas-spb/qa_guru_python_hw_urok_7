from zipfile import ZipFile
import csv
from pypdf import PdfReader
from openpyxl import load_workbook






def test_pdf_file(create_archive):
    with ZipFile(create_archive) as zf, zf.open("test_doc.pdf") as f:
        reader = PdfReader(f)
        text_in_pdf_page_1 = reader.pages[0].extract_text()
        text_in_pdf_lastpage = reader.pages[-1].extract_text()
        number_of_pages = len(reader.pages)


    assert "First" in text_in_pdf_page_1
    assert "Third" in text_in_pdf_lastpage
    assert number_of_pages == 3


def test_csv_file(create_archive):
    with ZipFile(create_archive) as zf, zf.open("test_data.csv") as csv_file:
            content = csv_file.read().decode('utf-8-sig')
            csvreader = list(csv.reader(content.splitlines()))
            first_row = csvreader[0]
            second_row = csvreader[1]
            row_count = len(csvreader)

            assert first_row[0] == 'Name'
            assert second_row[0] == 'Ivan'
            assert row_count == 4


def test_xlsx_file(create_archive):
    with ZipFile(create_archive) as zf, zf.open("test_table.xlsx") as xlsx_file:
        workbook = load_workbook(xlsx_file)
        sheet = workbook.active
        value = sheet.cell(1, 1).value
        first_row = [cell.value for cell in sheet[1]]

        assert sheet.title == "Sheet"
        assert any(first_row)
        assert value == "Name"