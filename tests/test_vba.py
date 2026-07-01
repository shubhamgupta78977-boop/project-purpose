"""Tests for the VBA validator and template library.

Run with:  python -m pytest tests/  (or: python tests/test_vba.py)
"""

import os
import sys

sys.path.insert(
    0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "backend")
)

from vba_validator import validate_vba  # noqa: E402
import vba_templates as tpl  # noqa: E402


# --------------------------------------------------------------------------- #
# Validator: accepts valid code
# --------------------------------------------------------------------------- #
def test_valid_sub_passes():
    code = """Option Explicit
Sub Foo()
    Dim i As Long
    For i = 1 To 3
        Debug.Print i
    Next i
End Sub
"""
    assert validate_vba(code).ok


def test_nested_blocks_pass():
    code = """Option Explicit
Sub Nested()
    Dim i As Long
    For i = 1 To 10
        If i Mod 2 = 0 Then
            With ActiveSheet
                .Cells(i, 1).Value = i
            End With
        Else
            Debug.Print i
        End If
    Next i
End Sub
"""
    assert validate_vba(code).ok


def test_single_line_if_not_treated_as_block():
    code = """Option Explicit
Sub OneLine()
    Dim x As Long
    x = 5
    If x > 0 Then x = x - 1
End Sub
"""
    assert validate_vba(code).ok


def test_function_with_modifiers():
    code = """Option Explicit
Public Function Double2(ByVal v As Double) As Double
    Double2 = v * 2
End Function
"""
    assert validate_vba(code).ok


def test_select_case_and_do_loop():
    code = """Option Explicit
Sub Choices()
    Dim n As Long
    n = 0
    Do While n < 3
        Select Case n
            Case 0
                Debug.Print "zero"
            Case Else
                Debug.Print n
        End Select
        n = n + 1
    Loop
End Sub
"""
    assert validate_vba(code).ok


# --------------------------------------------------------------------------- #
# Validator: rejects broken code
# --------------------------------------------------------------------------- #
def test_missing_end_sub_fails():
    res = validate_vba("Option Explicit\nSub Broken()\n    Dim i As Long\n")
    assert not res.ok
    assert any("never closed" in i.message for i in res.errors)


def test_stray_end_if_fails():
    res = validate_vba("Option Explicit\nSub Broken()\n    End If\nEnd Sub\n")
    assert not res.ok


def test_mismatched_block_fails():
    code = """Option Explicit
Sub Broken()
    For i = 1 To 3
    Next i
    End If
End Sub
"""
    assert not validate_vba(code).ok


def test_unterminated_string_fails():
    res = validate_vba('Option Explicit\nSub Broken()\n    MsgBox "hello\nEnd Sub\n')
    assert not res.ok
    assert any("Unterminated string" in i.message for i in res.errors)


def test_empty_source_fails():
    assert not validate_vba("").ok
    assert not validate_vba("   \n  ").ok


def test_missing_option_explicit_is_warning_not_error():
    res = validate_vba("Sub Foo()\nEnd Sub\n")
    assert res.ok  # still compiles
    assert any(i.severity == "warning" for i in res.issues)


def test_string_with_apostrophe_not_treated_as_comment():
    code = """Option Explicit
Sub Foo()
    Dim s As String
    s = "it's fine"
    If Len(s) > 0 Then
        Debug.Print s
    End If
End Sub
"""
    assert validate_vba(code).ok


def test_line_continuation_handled():
    code = """Option Explicit
Sub Foo()
    Dim x As Long
    x = 1 + _
        2 + _
        3
End Sub
"""
    assert validate_vba(code).ok


# --------------------------------------------------------------------------- #
# Templates: every template renders valid VBA
# --------------------------------------------------------------------------- #
def test_all_templates_render_valid_vba():
    for template in tpl.TEMPLATES:
        code = template.render({p.name: p.default for p in template.params})
        res = validate_vba(code)
        assert res.ok, f"Template {template.key} produced invalid VBA: {res.to_dict()}"


def test_templates_sanitize_identifiers():
    # A malicious / messy macro name must not break the output.
    code = tpl.render_template("msgbox", {"sub_name": "123 bad-name!", "message": 'He said "hi"'})
    assert validate_vba(code).ok
    assert "Sub 123" not in code  # leading digit sanitized away


def test_template_escapes_quotes_in_strings():
    code = tpl.render_template("msgbox", {"message": 'quote " inside'})
    assert validate_vba(code).ok
    assert '""' in code  # quote doubled per VBA escaping


def test_best_match_finds_relevant_template():
    match = tpl.best_match("I want to delete all the blank empty rows", "Excel")
    assert match is not None
    assert match.key == "delete_blank_rows"


def test_best_match_returns_none_for_gibberish():
    assert tpl.best_match("qwerty zxcvb asdfg", "Excel") is None


if __name__ == "__main__":
    # Minimal runner so tests work without pytest installed.
    funcs = [v for k, v in sorted(globals().items()) if k.startswith("test_") and callable(v)]
    failed = 0
    for fn in funcs:
        try:
            fn()
            print(f"PASS  {fn.__name__}")
        except AssertionError as e:
            failed += 1
            print(f"FAIL  {fn.__name__}: {e}")
    print(f"\n{len(funcs) - failed}/{len(funcs)} passed")
    sys.exit(1 if failed else 0)
