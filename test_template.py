import re

from openpyxl import load_workbook

from generate_template import FIELD_HEADERS, build_workbook


def test_masterdata_headers():
    wb = build_workbook()
    ws = wb["MasterData"]
    headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
    assert headers == FIELD_HEADERS


def test_masterdata_table_registered():
    wb = build_workbook()
    ws = wb["MasterData"]
    assert "MasterData" in ws.tables


def test_entry_timestamp_is_last_column():
    assert FIELD_HEADERS[-1] == "EntryTimestamp"


def test_instructions_sheet_present():
    wb = build_workbook()
    assert "Instructions" in wb.sheetnames


def test_roundtrip_save_load(tmp_path):
    wb = build_workbook()
    path = tmp_path / "template.xlsx"
    wb.save(path)
    reloaded = load_workbook(path)
    assert reloaded["MasterData"]["A1"].value == "Region"


def test_bas_module_defines_submit_record():
    text = open("DataEntryForm.bas", encoding="utf-8").read()
    assert re.search(r"Public Sub SubmitRecord", text)
    assert "ListRows.Add" in text


def test_frm_wires_submit_button_to_submitrecord():
    text = open("frmDataEntry.frm", encoding="utf-8").read()
    assert "btnSubmit_Click" in text
    assert "SubmitRecord" in text
