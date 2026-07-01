"""Natural-language -> VBA generation via the Claude API.

Uses the Anthropic Python SDK with structured outputs so the response is always
parseable, adaptive thinking for accuracy, and a strict system prompt tuned for
compilable VBA. When no credentials are configured (or the call fails), the
caller falls back to the deterministic template library, so the generator keeps
working accurately without an API key.
"""

from __future__ import annotations

import os
from dataclasses import dataclass
from typing import List, Optional

try:
    import anthropic
except ImportError:  # SDK optional at import time; template mode still works.
    anthropic = None  # type: ignore


MODEL = "claude-opus-4-8"

_SYSTEM_PROMPT = """You are an expert VBA (Visual Basic for Applications) developer.
You write macros for Microsoft Office ({application}) that compile and run without modification.

Rules for every response:
- Output complete, self-contained VBA that a user can paste into a module and run.
- Always begin the module with `Option Explicit` and declare every variable with an explicit type.
- Use fully-qualified object references (ThisWorkbook, a specific Worksheet) rather than relying on ActiveSheet unless the request is explicitly about the active object.
- Prefer clear names and add brief comments only where intent is not obvious.
- Include `On Error` handling only when the task genuinely needs it; do not add noise.
- Do not invent object members that do not exist in the {application} object model.
- Never use `temperature`, markdown fences, or prose outside the requested fields.

Return your answer using the provided structured format.""".strip()

_SCHEMA = {
    "type": "object",
    "properties": {
        "code": {
            "type": "string",
            "description": "The complete VBA module source, starting with Option Explicit.",
        },
        "explanation": {
            "type": "string",
            "description": "A short plain-language explanation of what the macro does and how to run it.",
        },
        "assumptions": {
            "type": "array",
            "items": {"type": "string"},
            "description": "Any assumptions made (sheet names, ranges, paths) the user may need to adjust.",
        },
    },
    "required": ["code", "explanation", "assumptions"],
    "additionalProperties": False,
}


@dataclass
class GenerationResult:
    code: str
    explanation: str
    assumptions: List[str]
    source: str  # "llm" | "template"
    model: Optional[str] = None


def credentials_available() -> bool:
    """True if the Anthropic SDK is importable and some credential is resolvable.

    An unset ANTHROPIC_API_KEY does not by itself mean there are no credentials
    (an `ant auth login` profile also works), but for a self-hosted web app we
    treat an explicit API key / auth token as the signal to enable LLM mode.
    """
    if anthropic is None:
        return False
    return bool(
        os.environ.get("ANTHROPIC_API_KEY")
        or os.environ.get("ANTHROPIC_AUTH_TOKEN")
    )


def generate_vba(
    description: str,
    application: str = "Excel",
) -> GenerationResult:
    """Generate VBA from a natural-language description using Claude.

    Raises RuntimeError if the SDK/credentials are unavailable or the call
    fails, so the caller can fall back to templates.
    """
    if anthropic is None:
        raise RuntimeError("anthropic SDK is not installed")
    if not credentials_available():
        raise RuntimeError("no Anthropic credentials configured")

    client = anthropic.Anthropic()
    system = _SYSTEM_PROMPT.format(application=application)

    try:
        response = client.messages.create(
            model=MODEL,
            max_tokens=8000,
            thinking={"type": "adaptive"},
            output_config={
                "effort": "high",
                "format": {"type": "json_schema", "schema": _SCHEMA},
            },
            system=system,
            messages=[
                {
                    "role": "user",
                    "content": (
                        f"Target application: {application}\n\n"
                        f"Write a VBA macro that does the following:\n{description}"
                    ),
                }
            ],
        )
    except Exception as exc:  # network, auth, rate-limit, etc.
        raise RuntimeError(f"Claude API call failed: {exc}") from exc

    if response.stop_reason == "refusal":
        raise RuntimeError("Request was refused by the model's safety system.")

    import json

    text = next((b.text for b in response.content if b.type == "text"), None)
    if not text:
        raise RuntimeError("Model returned no text content.")

    data = json.loads(text)
    return GenerationResult(
        code=data["code"],
        explanation=data.get("explanation", ""),
        assumptions=list(data.get("assumptions", [])),
        source="llm",
        model=response.model,
    )
