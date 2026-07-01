"""VBA syntax validator.

A lightweight structural validator for VBA source. It does not fully parse
VBA, but it catches the mistakes that most often make generated code fail to
compile: unbalanced block statements, stray block terminators, unterminated
string literals, and line-continuation errors. Every piece of code the
generator emits is run through this so callers get accurate, compilable output.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import List, Optional


@dataclass
class ValidationIssue:
    line: int
    severity: str  # "error" | "warning"
    message: str

    def to_dict(self) -> dict:
        return {"line": self.line, "severity": self.severity, "message": self.message}


@dataclass
class ValidationResult:
    ok: bool
    issues: List[ValidationIssue] = field(default_factory=list)

    @property
    def errors(self) -> List[ValidationIssue]:
        return [i for i in self.issues if i.severity == "error"]

    @property
    def warnings(self) -> List[ValidationIssue]:
        return [i for i in self.issues if i.severity == "warning"]

    def to_dict(self) -> dict:
        return {"ok": self.ok, "issues": [i.to_dict() for i in self.issues]}


# Block openers mapped to the token(s) that legitimately close them.
# Each opener pushes onto a stack; each closer must match the top of the stack.
_OPENERS = {
    "sub": "sub",
    "function": "function",
    "property": "property",
    "if": "if",  # only multiline If ... Then blocks are pushed (see logic below)
    "for": "for",
    "do": "do",
    "while": "while",
    "with": "with",
    "select": "select",  # "Select Case"
    "type": "type",
    "enum": "enum",
}

_CLOSERS = {
    "end sub": "sub",
    "end function": "function",
    "end property": "property",
    "end if": "if",
    "next": "for",
    "loop": "do",
    "wend": "while",
    "end with": "with",
    "end select": "select",
    "end type": "type",
    "end enum": "enum",
}

_HUMAN = {
    "sub": "Sub",
    "function": "Function",
    "property": "Property",
    "if": "If",
    "for": "For",
    "do": "Do",
    "while": "While",
    "with": "With",
    "select": "Select Case",
    "type": "Type",
    "enum": "Enum",
}


def _strip_comment_and_strings(line: str) -> str:
    """Remove string literals and comments so keyword scanning is not fooled by
    text inside quotes or after an apostrophe. Returns the code portion only,
    and separately reports whether an unterminated string was found."""
    out = []
    i = 0
    n = len(line)
    in_string = False
    while i < n:
        ch = line[i]
        if in_string:
            if ch == '"':
                # doubled "" is an escaped quote inside the string
                if i + 1 < n and line[i + 1] == '"':
                    i += 2
                    continue
                in_string = False
            i += 1
            continue
        if ch == '"':
            in_string = True
            out.append(" ")
            i += 1
            continue
        if ch == "'":
            break  # rest of line is a comment
        out.append(ch)
        i += 1
    return "".join(out), in_string


def _logical_lines(source: str):
    """Yield (line_number, joined_code) collapsing VBA `_` line continuations.
    line_number is the number of the *first* physical line of the statement."""
    physical = source.splitlines()
    buffer = ""
    start_no = 0
    for idx, raw in enumerate(physical, start=1):
        code, unterminated = _strip_comment_and_strings(raw)
        stripped = code.rstrip()
        if not buffer:
            start_no = idx
        # A line continuation is a trailing underscore preceded by whitespace.
        if re.search(r"(?:^|\s)_\s*$", stripped):
            buffer += stripped[: stripped.rfind("_")] + " "
            if unterminated:
                # VBA strings cannot span physical lines; report immediately.
                yield (idx, None, True)
            continue
        buffer += stripped
        yield (start_no, buffer, unterminated)
        buffer = ""


def validate_vba(source: str) -> ValidationResult:
    """Validate VBA source structurally. Returns a ValidationResult."""
    issues: List[ValidationIssue] = []
    stack: List[tuple] = []  # (kind, line_number)

    if not source or not source.strip():
        issues.append(ValidationIssue(0, "error", "Source is empty."))
        return ValidationResult(False, issues)

    for line_no, code, unterminated in _logical_lines(source):
        if code is None:
            # signalled unterminated string on a continuation line
            issues.append(
                ValidationIssue(line_no, "error", "Unterminated string literal.")
            )
            continue
        if unterminated:
            issues.append(
                ValidationIssue(line_no, "error", "Unterminated string literal.")
            )

        # Split on statement separator ":" so `For ... : Next` on one line balances.
        for stmt in code.split(":"):
            token = stmt.strip()
            if not token:
                continue
            # Strip leading scope/modifier keywords so "Public Function ..." is
            # recognised as a Function opener.
            token = re.sub(
                r"(?i)^\s*(?:(?:public|private|friend|static|global)\s+)+",
                "",
                token,
            ).strip()
            if not token:
                continue
            lowered = token.lower()

            # --- closers first (some share prefixes with openers) ---
            closer_kind = None
            for closer, kind in _CLOSERS.items():
                if lowered == closer or lowered.startswith(closer + " "):
                    closer_kind = kind
                    break
            if closer_kind is not None:
                if not stack:
                    issues.append(
                        ValidationIssue(
                            line_no,
                            "error",
                            f"'{token.split()[0]}...' with no matching opening "
                            f"{_HUMAN[closer_kind]} block.",
                        )
                    )
                else:
                    top_kind, top_line = stack[-1]
                    if top_kind != closer_kind:
                        issues.append(
                            ValidationIssue(
                                line_no,
                                "error",
                                f"Block mismatch: found closer for "
                                f"{_HUMAN[closer_kind]} but innermost open block is "
                                f"{_HUMAN[top_kind]} (opened on line {top_line}).",
                            )
                        )
                        # pop anyway to continue analysis
                        stack.pop()
                    else:
                        stack.pop()
                continue

            # --- openers ---
            first = lowered.split()[0] if lowered.split() else ""

            # ElseIf / Else must sit inside an If block but do not open/close one.
            if first in ("elseif", "else"):
                if not any(k == "if" for k, _ in stack):
                    issues.append(
                        ValidationIssue(
                            line_no, "error", f"'{token.split()[0]}' outside of an If block."
                        )
                    )
                continue

            if first == "select":
                if lowered.startswith("select case"):
                    stack.append(("select", line_no))
                continue

            if first == "if":
                # Multiline block only when the line ends with `Then` (nothing after).
                if re.search(r"\bthen\b\s*$", lowered):
                    stack.append(("if", line_no))
                # else: single-line If — no block to balance
                continue

            if first in _OPENERS and first not in ("if", "select"):
                # Declaration keywords that look like openers but are not blocks:
                # `Exit Sub`, `Exit Function`, `Declare Sub`, `End` alone handled elsewhere.
                if first in ("sub", "function", "property"):
                    if lowered.startswith("exit ") or lowered.startswith("declare "):
                        continue
                # `Do` and `While` as loop openers
                stack.append((_OPENERS[first], line_no))
                continue

    # Anything left open is unterminated.
    for kind, line_no in stack:
        issues.append(
            ValidationIssue(
                line_no,
                "error",
                f"{_HUMAN[kind]} block opened here is never closed.",
            )
        )

    # Advisory: encourage Option Explicit for accuracy.
    if not re.search(r"(?im)^\s*option\s+explicit\b", source):
        issues.append(
            ValidationIssue(
                1,
                "warning",
                "Option Explicit is not declared; undeclared variables will not be caught.",
            )
        )

    ok = not any(i.severity == "error" for i in issues)
    return ValidationResult(ok, issues)


if __name__ == "__main__":
    sample = """Option Explicit

Sub Demo()
    Dim i As Long
    For i = 1 To 10
        If i Mod 2 = 0 Then
            Debug.Print i
        End If
    Next i
End Sub
"""
    result = validate_vba(sample)
    print("OK:", result.ok)
    for issue in result.issues:
        print(issue.to_dict())
