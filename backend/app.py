"""VBA Code Generator — Flask backend.

Endpoints:
  GET  /                  Serve the web UI.
  GET  /api/health        Report status and whether LLM mode is available.
  GET  /api/templates     List the deterministic template catalog.
  POST /api/generate/template   Render a template from parameters (always valid).
  POST /api/generate      Natural-language -> VBA (Claude), with template fallback.
  POST /api/validate      Validate arbitrary VBA source.

Every code path returns validation results so the client can trust the output.
"""

from __future__ import annotations

import os
import sys

from flask import Flask, jsonify, request, send_from_directory

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import llm
import vba_templates as tpl
from vba_validator import validate_vba

FRONTEND_DIR = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "frontend"
)

app = Flask(__name__, static_folder=None)


def _validated(code: str) -> dict:
    return validate_vba(code).to_dict()


@app.get("/")
def index():
    return send_from_directory(FRONTEND_DIR, "index.html")


@app.get("/<path:path>")
def static_files(path: str):
    return send_from_directory(FRONTEND_DIR, path)


@app.get("/api/health")
def health():
    return jsonify(
        {
            "status": "ok",
            "llm_available": llm.credentials_available(),
            "model": llm.MODEL,
            "template_count": len(tpl.TEMPLATES),
        }
    )


@app.get("/api/templates")
def templates():
    return jsonify({"templates": [t.to_dict() for t in tpl.TEMPLATES]})


@app.post("/api/generate/template")
def generate_template():
    body = request.get_json(silent=True) or {}
    key = body.get("key")
    params = body.get("params") or {}
    if not key:
        return jsonify({"error": "Missing 'key'."}), 400
    template = tpl.get_template(key)
    if template is None:
        return jsonify({"error": f"Unknown template '{key}'."}), 404
    try:
        code = template.render(params)
    except Exception as exc:  # pragma: no cover - defensive
        return jsonify({"error": f"Render failed: {exc}"}), 400
    return jsonify(
        {
            "code": code,
            "explanation": template.description,
            "assumptions": [],
            "source": "template",
            "template": template.key,
            "validation": _validated(code),
        }
    )


@app.post("/api/generate")
def generate():
    body = request.get_json(silent=True) or {}
    description = (body.get("description") or "").strip()
    application = body.get("application") or "Excel"
    if not description:
        return jsonify({"error": "Missing 'description'."}), 400

    # Preferred path: Claude natural-language generation.
    if llm.credentials_available():
        try:
            result = llm.generate_vba(description, application=application)
            return jsonify(
                {
                    "code": result.code,
                    "explanation": result.explanation,
                    "assumptions": result.assumptions,
                    "source": result.source,
                    "model": result.model,
                    "validation": _validated(result.code),
                }
            )
        except Exception as exc:
            # Fall through to template fallback, but tell the client why.
            fallback_note = f"LLM generation unavailable ({exc}); used closest template."
    else:
        fallback_note = (
            "No Anthropic credentials configured; used closest matching template. "
            "Set ANTHROPIC_API_KEY to enable natural-language generation."
        )

    # Fallback path: closest deterministic template.
    match = tpl.best_match(description, application)
    if match is None:
        return (
            jsonify(
                {
                    "error": "Could not match your request to a template, and "
                    "natural-language generation is unavailable.",
                    "hint": fallback_note,
                }
            ),
            422,
        )
    code = match.render({p.name: p.default for p in match.params})
    return jsonify(
        {
            "code": code,
            "explanation": match.description,
            "assumptions": [
                "Generated from the closest matching template; adjust sheet "
                "names, ranges, and parameters as needed.",
            ],
            "source": "template",
            "template": match.key,
            "note": fallback_note,
            "validation": _validated(code),
        }
    )


@app.post("/api/validate")
def validate():
    body = request.get_json(silent=True) or {}
    code = body.get("code") or ""
    return jsonify(_validated(code))


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "5000"))
    app.run(host="0.0.0.0", port=port, debug=bool(os.environ.get("DEBUG")))
