# Excel UserForm Data Entry

Form-based data entry for an Excel table: no typing directly into cells. A UserForm
collects one record at a time (dropdowns for the fixed-choice fields, free text for
name/notes), validates required fields, and appends it to the `MasterData` table with
an automatic timestamp.

## Files

- `generate_template.py` — builds `data_entry_template.xlsx`: the `MasterData` table
  (Region, Status, Name, ContactMethod, Notes, EntryTimestamp) plus an Instructions sheet.
- `DataEntryForm.bas` — VBA module with `SubmitRecord`, which validates input and writes
  a new row to the first empty row of `MasterData`, timestamping it.
- `frmDataEntry.frm` — UserForm code-behind (dropdowns for Region/Status/ContactMethod,
  text fields for Name/Notes, Add Record / Close buttons). Control layout is listed in
  the comments at the top of the file since a raw `.frm` can't be imported standalone
  into a `.xlsx`-based project; wiring it up in the VBA IDE takes a couple of minutes.
- `test_template.py` — pytest covering the generated table structure and the VBA source.

## Setup

```bash
pip install openpyxl
python generate_template.py   # writes data_entry_template.xlsx
```

Then in Excel: `Alt+F11` → `File > Import File...` → `DataEntryForm.bas`, insert a
UserForm named `frmDataEntry` with the controls listed in `frmDataEntry.frm`, paste in
that file's code, save as `.xlsm`, and add a button calling
`DataEntryForm.ShowDataEntryForm`.

## Tests

```bash
pip install pytest openpyxl
pytest
```
