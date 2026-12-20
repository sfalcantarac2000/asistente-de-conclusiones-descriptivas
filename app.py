import base64
import json
import os
import urllib.error
import urllib.request
from pathlib import Path

from flask import Flask, jsonify, request, send_file, send_from_directory

from backend.excel_service import (
    compute_dashboard,
    export_filled_workbook_bytes,
    generate_demo_data,
    parse_workbook_bytes,
)
from backend.word_service import (
    build_consolidation_docx_filename,
    generate_consolidation_docx,
)

ROOT_DIR = Path(__file__).resolve().parent
PUBLIC_DIR = ROOT_DIR / "public"
TEMPLATES_DIR = ROOT_DIR / "templates"
DEMO_EXCEL_PATH = TEMPLATES_DIR / "BASE_DE_DATOS_DEMO.xlsx"

HOLAPP_AUTH_URL = os.environ.get(
    "HOLAPP_AUTH_URL",
    "https://script.google.com/macros/s/AKfycbzgB1TmdRWzBOXQbNQid1QCQj6yNbRpO6KgX4Kvf7jhfBCw7_Dt_zW-Gs4XNikq9s3U0w/exec",
)
HOLAPP_APP_ID = os.environ.get("HOLAPP_APP_ID", "").strip()

app = Flask(
    __name__,
    static_folder=str(PUBLIC_DIR),
    static_url_path="",
)


@app.route("/api/auth", methods=["POST"])
def api_auth():
    """Validate credentials against the HolApp GAS Access Manager."""
    payload = request.get_json(silent=True) or {}
    usuario = str(payload.get("usuario") or "").strip()
    password = str(payload.get("password") or "")

    if not usuario or not password:
        return (
            jsonify(
                {
                    "ok": False,
                    "acceso": False,
                    "mensaje": "Debe ingresar usuario y contraseña.",
                }
            ),
            400,
        )

    gas_payload = {
        "action": "auth",
        "usuario": usuario,
        "password": password,
    }
    if HOLAPP_APP_ID:
        gas_payload["appId"] = HOLAPP_APP_ID

    try:
        req = urllib.request.Request(
            HOLAPP_AUTH_URL,
            data=json.dumps(gas_payload).encode("utf-8"),
            headers={"Content-Type": "text/plain;charset=utf-8"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=20) as resp:
            raw = resp.read().decode("utf-8")
        result = json.loads(raw)
        return jsonify(result), 200
    except urllib.error.URLError as exc:
        return (
            jsonify(
                {
                    "ok": False,
                    "acceso": False,
                    "mensaje": f"No se pudo conectar con el servicio de validación HolApp: {exc.reason}",
                }
            ),
            502,
        )
    except Exception as exc:
        return (
            jsonify(
                {
                    "ok": False,
                    "acceso": False,
                    "mensaje": f"Error al validar credenciales: {exc}",
                }
            ),
            500,
        )


@app.route("/")
def index():
    return send_from_directory(str(PUBLIC_DIR), "index.html")


@app.route("/api/health", methods=["GET"])
def api_health():
    return jsonify({"ok": True, "mode": "vercel-stateless"})


@app.route("/api/config", methods=["GET"])
def api_config():
    return jsonify(
        {
            "ok": True,
            "default_excel_available": DEMO_EXCEL_PATH.exists(),
            "default_excel_name": "Plantilla de ejemplo (5 Años - A).xlsx"
            if DEMO_EXCEL_PATH.exists()
            else None,
        }
    )


def _pack_parsed_response(raw_bytes: bytes, file_name: str, override_values=None):
    schema = parse_workbook_bytes(raw_bytes, file_name=file_name)
    values = override_values if override_values is not None else schema["initial_values"]
    dashboard = compute_dashboard(schema, values)

    initial_dash = compute_dashboard(schema, schema["initial_values"])
    has_prefilled = (
        override_values is None
        and (
            initial_dash["global"]["evaluated"] > 0
            or initial_dash["comments"]["filled"] > 0
        )
    )

    return {
        "ok": True,
        "has_prefilled_data": has_prefilled,
        "prefilled_count": initial_dash["global"]["evaluated"],
        "excel_base64": base64.b64encode(raw_bytes).decode("ascii"),
        "schema": {
            "file_name": schema["file_name"],
            "info": schema["info"],
            "valid_nl": schema["valid_nl"],
            "text_limits": schema["text_limits"],
            "total_students": schema["total_students"],
            "students_master": schema["students_master"],
            "sheets": schema["sheets"],
        },
        "values": values,
        "dashboard": dashboard,
    }


@app.route("/api/upload-excel", methods=["POST"])
def api_upload_excel():
    if "file" not in request.files:
        return jsonify({"ok": False, "error": "No se recibió ningún archivo Excel."}), 400
    f = request.files["file"]
    if not f.filename:
        return jsonify({"ok": False, "error": "Nombre de archivo inválido."}), 400
    if not f.filename.lower().endswith(".xlsx"):
        return jsonify({"ok": False, "error": "Por favor sube un archivo en formato Excel (.xlsx)."}), 400

    try:
        raw_bytes = f.read()
        return jsonify(_pack_parsed_response(raw_bytes, f.filename))
    except Exception as exc:
        return jsonify({"ok": False, "error": f"No se pudo leer el Excel: {exc}"}), 400


@app.route("/api/use-default-excel", methods=["POST"])
def api_use_default_excel():
    if not DEMO_EXCEL_PATH.exists():
        return jsonify({"ok": False, "error": "No se encontró la plantilla de ejemplo."}), 404
    try:
        raw_bytes = DEMO_EXCEL_PATH.read_bytes()
        return jsonify(
            _pack_parsed_response(raw_bytes, "BASE DE DATOS DE MEMORIA DESCRIPTIVA.xlsx")
        )
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 500


@app.route("/api/load-demo", methods=["POST"])
def api_load_demo():
    try:
        payload = request.get_json(silent=True) or {}
        b64 = payload.get("excel_base64")
        file_name = payload.get("file_name") or "BASE DE DATOS DE MEMORIA DESCRIPTIVA.xlsx"

        if b64:
            raw_bytes = base64.b64decode(b64)
        elif DEMO_EXCEL_PATH.exists():
            raw_bytes = DEMO_EXCEL_PATH.read_bytes()
        else:
            return jsonify({"ok": False, "error": "No hay plantilla disponible para el demo."}), 400

        schema = parse_workbook_bytes(raw_bytes, file_name=file_name)
        demo_values = generate_demo_data(schema)
        return jsonify(_pack_parsed_response(raw_bytes, file_name, override_values=demo_values))
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 500


@app.route("/api/dashboard", methods=["POST"])
def api_dashboard():
    try:
        payload = request.get_json(silent=True) or {}
        schema = payload.get("schema")
        values = payload.get("values") or {}
        if not schema:
            return jsonify({"ok": False, "error": "Falta el esquema del registro."}), 400
        dashboard = compute_dashboard(schema, values)
        return jsonify({"ok": True, "dashboard": dashboard})
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 500


@app.route("/api/export/filled", methods=["POST"])
def api_export_filled():
    """Statelessly return filled Excel keeping the EXACT same filename as uploaded."""
    try:
        payload = request.get_json(silent=True) or {}
        b64 = payload.get("excel_base64")
        schema = payload.get("schema")
        values = payload.get("values") or {}
        file_name = payload.get("file_name") or (schema or {}).get("file_name") or "registro.xlsx"

        if not b64 or not schema:
            return jsonify({"ok": False, "error": "Faltan datos del Excel base para exportar."}), 400
        if not file_name.lower().endswith(".xlsx"):
            file_name = f"{file_name}.xlsx"

        raw_bytes = base64.b64decode(b64)
        stream = export_filled_workbook_bytes(raw_bytes, schema, values)
        return send_file(
            stream,
            as_attachment=True,
            download_name=file_name,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 500


@app.route("/api/export/consolidation", methods=["POST"])
def api_export_consolidation():
    """Statelessly return the filled Consolidation Report in Word (.docx)."""
    try:
        payload = request.get_json(silent=True) or {}
        schema = payload.get("schema")
        values = payload.get("values") or {}
        docente = (payload.get("docente") or "").strip()

        if not schema:
            return jsonify({"ok": False, "error": "Faltan datos del registro para generar el Word."}), 400

        stream = generate_consolidation_docx(schema, values, docente=docente)
        filename = build_consolidation_docx_filename(
            (schema.get("info") or {}).get("periodo", "")
        )
        return send_file(
            stream,
            as_attachment=True,
            download_name=filename,
            mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 500


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5050, debug=False)
