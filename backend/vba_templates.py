"""Deterministic VBA template library.

Each template renders a guaranteed-valid VBA macro from a small set of typed
parameters. Templates are the accuracy backbone of the generator: they never
depend on a model, so their output is always syntactically correct. The
natural-language path falls back to the closest template when no API key is
available, and every template's output is verified by the validator in tests.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Callable, Dict, List


@dataclass
class Param:
    name: str
    label: str
    default: str
    help: str = ""


@dataclass
class Template:
    key: str
    title: str
    description: str
    application: str  # "Excel" | "Word" | "Access" | "Any"
    keywords: List[str]
    params: List[Param]
    render: Callable[[Dict[str, str]], str]

    def to_dict(self) -> dict:
        return {
            "key": self.key,
            "title": self.title,
            "description": self.description,
            "application": self.application,
            "keywords": self.keywords,
            "params": [
                {"name": p.name, "label": p.label, "default": p.default, "help": p.help}
                for p in self.params
            ],
        }


def _sanitize_ident(value: str, fallback: str) -> str:
    """Return a safe VBA identifier (letters, digits, underscore; not starting
    with a digit)."""
    value = (value or "").strip()
    value = re.sub(r"[^A-Za-z0-9_]", "", value)
    if not value or value[0].isdigit():
        value = fallback
    return value


def _vba_string(value: str) -> str:
    """Escape a Python string for safe embedding inside a VBA "..." literal."""
    return '"' + (value or "").replace('"', '""') + '"'


def _get(params: Dict[str, str], name: str, default: str) -> str:
    val = params.get(name)
    if val is None or str(val).strip() == "":
        return default
    return str(val)


# --------------------------------------------------------------------------- #
# Renderers
# --------------------------------------------------------------------------- #
def _r_loop_range(p):
    sub = _sanitize_ident(_get(p, "sub_name", "LoopRange"), "LoopRange")
    rng = _get(p, "range_addr", "A1:A100")
    sheet = _get(p, "sheet", "Sheet1")
    return f"""Option Explicit

Sub {sub}()
    Dim ws As Worksheet
    Dim cell As Range
    Set ws = ThisWorkbook.Worksheets({_vba_string(sheet)})

    For Each cell In ws.Range({_vba_string(rng)})
        If Not IsEmpty(cell.Value) Then
            ' TODO: replace with your logic
            Debug.Print cell.Address, cell.Value
        End If
    Next cell
End Sub
"""


def _r_last_row(p):
    sub = _sanitize_ident(_get(p, "sub_name", "GetLastRow"), "GetLastRow")
    col = _get(p, "column", "A")
    sheet = _get(p, "sheet", "Sheet1")
    return f"""Option Explicit

Sub {sub}()
    Dim ws As Worksheet
    Dim lastRow As Long
    Set ws = ThisWorkbook.Worksheets({_vba_string(sheet)})

    lastRow = ws.Cells(ws.Rows.Count, {_vba_string(col)}).End(xlUp).Row
    MsgBox "Last used row in column {col}: " & lastRow
End Sub
"""


def _r_delete_blank_rows(p):
    sub = _sanitize_ident(_get(p, "sub_name", "DeleteBlankRows"), "DeleteBlankRows")
    col = _get(p, "column", "A")
    sheet = _get(p, "sheet", "Sheet1")
    return f"""Option Explicit

Sub {sub}()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Set ws = ThisWorkbook.Worksheets({_vba_string(sheet)})

    lastRow = ws.Cells(ws.Rows.Count, {_vba_string(col)}).End(xlUp).Row

    Application.ScreenUpdating = False
    For i = lastRow To 1 Step -1
        If Application.WorksheetFunction.CountA(ws.Rows(i)) = 0 Then
            ws.Rows(i).Delete
        End If
    Next i
    Application.ScreenUpdating = True
End Sub
"""


def _r_remove_duplicates(p):
    sub = _sanitize_ident(_get(p, "sub_name", "RemoveDuplicates"), "RemoveDuplicates")
    rng = _get(p, "range_addr", "A1:C100")
    sheet = _get(p, "sheet", "Sheet1")
    has_header = _get(p, "has_header", "True")
    header = "xlYes" if str(has_header).lower() in ("true", "1", "yes") else "xlNo"
    return f"""Option Explicit

Sub {sub}()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets({_vba_string(sheet)})

    ws.Range({_vba_string(rng)}).RemoveDuplicates Columns:=1, Header:={header}
End Sub
"""


def _r_autofilter(p):
    sub = _sanitize_ident(_get(p, "sub_name", "FilterData"), "FilterData")
    rng = _get(p, "range_addr", "A1:D100")
    field_no = _sanitize_ident(_get(p, "field", "1"), "1")
    criteria = _get(p, "criteria", "Yes")
    sheet = _get(p, "sheet", "Sheet1")
    return f"""Option Explicit

Sub {sub}()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets({_vba_string(sheet)})

    ws.Range({_vba_string(rng)}).AutoFilter _
        Field:={field_no}, _
        Criteria1:={_vba_string(criteria)}
End Sub
"""


def _r_sort_range(p):
    sub = _sanitize_ident(_get(p, "sub_name", "SortData"), "SortData")
    rng = _get(p, "range_addr", "A1:D100")
    key_col = _get(p, "key_column", "A1")
    order = _get(p, "order", "Ascending")
    xl_order = "xlDescending" if str(order).lower().startswith("desc") else "xlAscending"
    sheet = _get(p, "sheet", "Sheet1")
    return f"""Option Explicit

Sub {sub}()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets({_vba_string(sheet)})

    With ws.Sort
        .SortFields.Clear
        .SortFields.Add Key:=ws.Range({_vba_string(key_col)}), _
            SortOn:=xlSortOnValues, Order:={xl_order}, DataOption:=xlSortNormal
        .SetRange ws.Range({_vba_string(rng)})
        .Header = xlYes
        .Apply
    End With
End Sub
"""


def _r_copy_sheet(p):
    sub = _sanitize_ident(_get(p, "sub_name", "CopySheet"), "CopySheet")
    source = _get(p, "source_sheet", "Sheet1")
    new_name = _get(p, "new_name", "Copy")
    return f"""Option Explicit

Sub {sub}()
    Dim src As Worksheet
    Set src = ThisWorkbook.Worksheets({_vba_string(source)})

    src.Copy After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
    ActiveSheet.Name = {_vba_string(new_name)}
End Sub
"""


def _r_save_as_pdf(p):
    sub = _sanitize_ident(_get(p, "sub_name", "ExportPdf"), "ExportPdf")
    sheet = _get(p, "sheet", "Sheet1")
    path = _get(p, "path", "C:\\Reports\\Report.pdf")
    return f"""Option Explicit

Sub {sub}()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets({_vba_string(sheet)})

    ws.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:={_vba_string(path)}, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=False
End Sub
"""


def _r_open_workbook(p):
    sub = _sanitize_ident(_get(p, "sub_name", "OpenWorkbook"), "OpenWorkbook")
    path = _get(p, "path", "C:\\Data\\Book1.xlsx")
    return f"""Option Explicit

Sub {sub}()
    Dim wb As Workbook
    Set wb = Workbooks.Open({_vba_string(path)})

    ' TODO: work with wb here
    ' wb.Close SaveChanges:=False
End Sub
"""


def _r_function_template(p):
    fn = _sanitize_ident(_get(p, "fn_name", "MyFunction"), "MyFunction")
    arg = _sanitize_ident(_get(p, "arg_name", "value"), "value")
    return f"""Option Explicit

Public Function {fn}(ByVal {arg} As Variant) As Variant
    ' TODO: implement. Example doubles a numeric input.
    If IsNumeric({arg}) Then
        {fn} = {arg} * 2
    Else
        {fn} = CVErr(xlErrValue)
    End If
End Function
"""


def _r_error_handler(p):
    sub = _sanitize_ident(_get(p, "sub_name", "SafeProcedure"), "SafeProcedure")
    return f"""Option Explicit

Sub {sub}()
    On Error GoTo ErrHandler

    ' TODO: place code that might raise an error here

    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbExclamation
End Sub
"""


def _r_msgbox(p):
    sub = _sanitize_ident(_get(p, "sub_name", "ShowMessage"), "ShowMessage")
    prompt = _get(p, "message", "Hello, world!")
    title = _get(p, "title", "Message")
    return f"""Option Explicit

Sub {sub}()
    MsgBox {_vba_string(prompt)}, vbInformation, {_vba_string(title)}
End Sub
"""


def _r_word_replace(p):
    sub = _sanitize_ident(_get(p, "sub_name", "ReplaceText"), "ReplaceText")
    find = _get(p, "find_text", "old")
    repl = _get(p, "replace_text", "new")
    return f"""Option Explicit

Sub {sub}()
    With ActiveDocument.Content.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .Text = {_vba_string(find)}
        .Replacement.Text = {_vba_string(repl)}
        .Execute Replace:=wdReplaceAll
    End With
End Sub
"""


# --------------------------------------------------------------------------- #
# Registry
# --------------------------------------------------------------------------- #
TEMPLATES: List[Template] = [
    Template(
        "loop_range", "Loop over a range",
        "Iterate every cell in a range and act on non-empty values.",
        "Excel", ["loop", "iterate", "range", "for each", "cells"],
        [
            Param("sub_name", "Macro name", "LoopRange"),
            Param("sheet", "Worksheet name", "Sheet1"),
            Param("range_addr", "Range address", "A1:A100"),
        ],
        _r_loop_range,
    ),
    Template(
        "last_row", "Find the last used row",
        "Determine the last non-empty row in a column.",
        "Excel", ["last row", "used range", "end", "count rows"],
        [
            Param("sub_name", "Macro name", "GetLastRow"),
            Param("sheet", "Worksheet name", "Sheet1"),
            Param("column", "Column letter", "A"),
        ],
        _r_last_row,
    ),
    Template(
        "delete_blank_rows", "Delete blank rows",
        "Remove fully empty rows within the used range.",
        "Excel", ["delete", "blank", "empty", "rows", "clean"],
        [
            Param("sub_name", "Macro name", "DeleteBlankRows"),
            Param("sheet", "Worksheet name", "Sheet1"),
            Param("column", "Anchor column", "A"),
        ],
        _r_delete_blank_rows,
    ),
    Template(
        "remove_duplicates", "Remove duplicate rows",
        "Strip duplicate rows from a range.",
        "Excel", ["duplicate", "dedupe", "unique", "remove"],
        [
            Param("sub_name", "Macro name", "RemoveDuplicates"),
            Param("sheet", "Worksheet name", "Sheet1"),
            Param("range_addr", "Range address", "A1:C100"),
            Param("has_header", "Has header row (True/False)", "True"),
        ],
        _r_remove_duplicates,
    ),
    Template(
        "autofilter", "Filter data",
        "Apply an AutoFilter to a range on one field.",
        "Excel", ["filter", "autofilter", "criteria", "search"],
        [
            Param("sub_name", "Macro name", "FilterData"),
            Param("sheet", "Worksheet name", "Sheet1"),
            Param("range_addr", "Range address", "A1:D100"),
            Param("field", "Field number (1-based)", "1"),
            Param("criteria", "Criteria value", "Yes"),
        ],
        _r_autofilter,
    ),
    Template(
        "sort_range", "Sort a range",
        "Sort a range by a key column, ascending or descending.",
        "Excel", ["sort", "order", "arrange"],
        [
            Param("sub_name", "Macro name", "SortData"),
            Param("sheet", "Worksheet name", "Sheet1"),
            Param("range_addr", "Range address", "A1:D100"),
            Param("key_column", "Sort key cell", "A1"),
            Param("order", "Order (Ascending/Descending)", "Ascending"),
        ],
        _r_sort_range,
    ),
    Template(
        "copy_sheet", "Copy a worksheet",
        "Duplicate a worksheet and rename the copy.",
        "Excel", ["copy", "duplicate", "sheet", "worksheet"],
        [
            Param("sub_name", "Macro name", "CopySheet"),
            Param("source_sheet", "Source worksheet", "Sheet1"),
            Param("new_name", "New sheet name", "Copy"),
        ],
        _r_copy_sheet,
    ),
    Template(
        "save_as_pdf", "Export sheet to PDF",
        "Export a worksheet as a PDF file.",
        "Excel", ["pdf", "export", "save as", "print"],
        [
            Param("sub_name", "Macro name", "ExportPdf"),
            Param("sheet", "Worksheet name", "Sheet1"),
            Param("path", "Output file path", "C:\\Reports\\Report.pdf"),
        ],
        _r_save_as_pdf,
    ),
    Template(
        "open_workbook", "Open a workbook",
        "Open another workbook by path.",
        "Excel", ["open", "workbook", "file"],
        [
            Param("sub_name", "Macro name", "OpenWorkbook"),
            Param("path", "Workbook path", "C:\\Data\\Book1.xlsx"),
        ],
        _r_open_workbook,
    ),
    Template(
        "udf", "Custom function (UDF)",
        "A user-defined function skeleton usable from a cell.",
        "Excel", ["function", "udf", "formula", "custom"],
        [
            Param("fn_name", "Function name", "MyFunction"),
            Param("arg_name", "Argument name", "value"),
        ],
        _r_function_template,
    ),
    Template(
        "error_handler", "Procedure with error handling",
        "A Sub scaffolded with On Error GoTo error handling.",
        "Any", ["error", "handling", "on error", "try", "catch"],
        [Param("sub_name", "Macro name", "SafeProcedure")],
        _r_error_handler,
    ),
    Template(
        "msgbox", "Show a message box",
        "Display a MsgBox with a title and icon.",
        "Any", ["message", "msgbox", "popup", "alert", "dialog"],
        [
            Param("sub_name", "Macro name", "ShowMessage"),
            Param("message", "Message text", "Hello, world!"),
            Param("title", "Dialog title", "Message"),
        ],
        _r_msgbox,
    ),
    Template(
        "word_replace", "Find and replace (Word)",
        "Replace all occurrences of text in the active Word document.",
        "Word", ["find", "replace", "word", "document", "text"],
        [
            Param("sub_name", "Macro name", "ReplaceText"),
            Param("find_text", "Find", "old"),
            Param("replace_text", "Replace with", "new"),
        ],
        _r_word_replace,
    ),
]

_BY_KEY: Dict[str, Template] = {t.key: t for t in TEMPLATES}


def get_template(key: str) -> Template | None:
    return _BY_KEY.get(key)


def render_template(key: str, params: Dict[str, str]) -> str:
    tpl = _BY_KEY.get(key)
    if tpl is None:
        raise KeyError(f"Unknown template: {key}")
    return tpl.render(params or {})


def best_match(text: str, application: str | None = None) -> Template | None:
    """Return the template whose keywords best match a free-text description.
    Used as the fallback when the LLM path is unavailable."""
    text_l = (text or "").lower()
    if not text_l.strip():
        return None
    best, best_score = None, 0
    for tpl in TEMPLATES:
        if application and application != "Any" and tpl.application not in (application, "Any"):
            continue
        score = 0
        for kw in tpl.keywords:
            if kw in text_l:
                score += 2 if " " in kw else 1
        # title words
        for word in tpl.title.lower().split():
            if len(word) > 3 and word in text_l:
                score += 1
        if score > best_score:
            best, best_score = tpl, score
    return best if best_score > 0 else None


if __name__ == "__main__":
    from vba_validator import validate_vba

    for tpl in TEMPLATES:
        code = tpl.render({p.name: p.default for p in tpl.params})
        res = validate_vba(code)
        status = "OK " if res.ok else "FAIL"
        print(f"[{status}] {tpl.key}")
        if not res.ok:
            for issue in res.errors:
                print("   ", issue.to_dict())
