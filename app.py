"""
App Flask local para dividir vouchers PDF del Coliseo.

Uso:
  py app.py
  Abre http://localhost:5000

Subes el PDF y eliges la fuente de pasajeros: la API (mismo backend que usa
el autofill) o un xlsx local opcional. La carpeta destino default es
<carpeta del PDF>/voucher diviso.
"""

import os
import sys
import traceback

from flask import Flask, render_template, request

from split_vouchers import (
    TOURS,
    detect_pdf_metadata,
    fetch_bookings_from_api,
    fetch_canceled_bookings_from_api,
    process_files,
    process_with_bookings,
)


def _base_path():
    """Carpeta donde estan los recursos (templates), aware de PyInstaller."""
    if getattr(sys, "frozen", False):
        return sys._MEIPASS  # type: ignore[attr-defined]
    return os.path.dirname(os.path.abspath(__file__))


app = Flask(
    __name__,
    template_folder=os.path.join(_base_path(), "templates"),
)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB


def _render(result=None, error=None, form=None, source="api"):
    return render_template(
        "index.html",
        result=result,
        error=error,
        form=form or {},
        source=source,
        tours=TOURS,
    )


@app.route("/", methods=["GET"])
def index():
    return _render()


@app.route("/detect_pdf", methods=["POST"])
def detect_pdf():
    pdf_path = request.form.get("pdf_path", "").strip().strip('"')
    if not pdf_path:
        return {"error": "Falta pdf_path"}, 400
    if not os.path.isfile(pdf_path):
        return {"error": f"PDF no encontrado: {pdf_path}"}, 404
    try:
        return detect_pdf_metadata(pdf_path)
    except Exception as e:
        return {"error": str(e)}, 500


@app.route("/process", methods=["POST"])
def process():
    source = request.form.get("source", "api").strip().lower()
    step = request.form.get("step", "preview").strip().lower()
    if step not in ("preview", "confirm"):
        step = "preview"
    expected_ora = request.form.get("expected_ora", "").strip() or None
    form = {
        "pdf_path": request.form.get("pdf_path", "").strip().strip('"'),
        "xlsx_path": request.form.get("xlsx_path", "").strip().strip('"'),
        "out_dir": request.form.get("out_dir", "").strip().strip('"'),
        "tour_id": request.form.get("tour_id", "").strip(),
        "date": request.form.get("date", "").strip(),
        "expected_ora": expected_ora or "",
    }

    if not form["pdf_path"]:
        return _render(error="Falta la ruta del PDF.", form=form, source=source)
    if not os.path.isfile(form["pdf_path"]):
        return _render(
            error=f"No existe el archivo PDF: {form['pdf_path']}",
            form=form,
            source=source,
        )

    if source == "api":
        if not form["tour_id"]:
            return _render(error="Elegí un tour.", form=form, source=source)
        if form["tour_id"] not in TOURS:
            return _render(
                error=f"Tour desconocido: {form['tour_id']}",
                form=form,
                source=source,
            )
        if not form["date"]:
            return _render(error="Elegí una fecha.", form=form, source=source)
    else:
        if not form["xlsx_path"]:
            return _render(
                error="Falta la ruta del XLSX.", form=form, source=source
            )
        if not os.path.isfile(form["xlsx_path"]):
            return _render(
                error=f"No existe el archivo XLSX: {form['xlsx_path']}",
                form=form,
                source=source,
            )

    if form["out_dir"]:
        out_dir = os.path.abspath(form["out_dir"])
    else:
        out_dir = os.path.join(
            os.path.dirname(os.path.abspath(form["pdf_path"])),
            "voucher diviso",
        )
        form["out_dir"] = out_dir

    try:
        os.makedirs(out_dir, exist_ok=True)
    except Exception as e:
        return _render(
            error=f"No se pudo crear/usar la carpeta destino: {e}",
            form=form,
            source=source,
        )

    dry_run = step == "preview"

    # Asignaciones manuales: campos del form con name="assign_page_<N>".
    # Solo se aplican cuando step=confirm (en preview los dropdowns aún no
    # tienen sentido; el primer preview corre sin manual assignments).
    # Valor especial "__CANCELED__" → mover la página al grupo de canceladas
    # con el nombre del input "cancel_name_<N>".
    manual_assignments = {}
    canceled_assignments = {}
    if step == "confirm":
        for key, value in request.form.items():
            if not (key.startswith("assign_page_") and value):
                continue
            try:
                idx = int(key[len("assign_page_") :])
            except ValueError:
                continue
            if value == "__CANCELED__":
                name = request.form.get(f"cancel_name_{idx}", "").strip()
                canceled_assignments[idx] = name
            else:
                manual_assignments[idx] = value

    try:
        if source == "api":
            bookings = fetch_bookings_from_api(form["tour_id"], form["date"])
            if not bookings:
                return _render(
                    error=(
                        "La API no devolvió reservas para ese tour/fecha. "
                        "Revisa el tour y la fecha."
                    ),
                    form=form,
                    source=source,
                )
            # Canceladas vienen de la API nueva (con API key). Si no hay key
            # o falla la llamada, queda dict vacío y el flujo manual del
            # dropdown sigue funcionando como hasta ahora.
            canceled_bookings = fetch_canceled_bookings_from_api(
                form["tour_id"], form["date"]
            )
            result = process_with_bookings(
                form["pdf_path"],
                bookings,
                out_dir,
                expected_ora=expected_ora,
                dry_run=dry_run,
                manual_assignments=manual_assignments,
                canceled_assignments=canceled_assignments,
                canceled_bookings=canceled_bookings,
            )
            result["source"] = "api"
            result["tour_id"] = form["tour_id"]
            result["tour_name"] = TOURS[form["tour_id"]]["name"]
            result["date"] = form["date"]
        else:
            result = process_files(
                form["pdf_path"],
                form["xlsx_path"],
                out_dir,
                expected_ora=expected_ora,
                dry_run=dry_run,
                manual_assignments=manual_assignments,
                canceled_assignments=canceled_assignments,
            )
            result["source"] = "xlsx"
    except Exception as e:
        return _render(
            error=f"Error al procesar: {e}\n{traceback.format_exc()}",
            form=form,
            source=source,
        )

    # tras un preview, dejá el dropdown del horario detectado en el form
    if dry_run and not form["expected_ora"]:
        form["expected_ora"] = result.get("expected_time", "")

    return _render(result=result, form=form, source=source)


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=True)
