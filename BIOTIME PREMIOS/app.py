from flask import Flask, render_template, request, redirect, url_for, session, send_file, flash
import os
import uuid
import pandas as pd

from parser import cargar_datos, resumen_diario, premio_semanal

from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter

app = Flask(__name__)
app.secret_key = "CAMBIA_ESTA_LLAVE_SUPER_SECRETA_123"

UPLOAD_FOLDER = "uploads"
REPORT_FOLDER = "reports"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(REPORT_FOLDER, exist_ok=True)

VERDE = PatternFill("solid", fgColor="C6EFCE")
ROJO  = PatternFill("solid", fgColor="FFC7CE")
BOLD  = Font(bold=True)

TIPOS_VALIDOS = ("empleados", "sindicalizados")


def get_user_sid() -> str:
    """Sesión por navegador/PC."""
    if "sid" not in session:
        session["sid"] = str(uuid.uuid4())
    return session["sid"]


def rules_por_tipo(tipo: str):
    """
    Reglas por tipo (MVP). Ajusta aquí según tu empresa.
    """
    if tipo == "sindicalizados":
        # ejemplo (ajústalo): 4 checadas por día, 6 días válidos para premio
        return {"checadas_req": 4, "dias_req": 6}
    # empleados
    return {"checadas_req": 4, "dias_req": 5}


def paths_for(sid: str, tipo: str):
    # Separa archivos por tipo para que EMPLEADOS no pise SINDICALIZADOS
    csv_path = os.path.join(UPLOAD_FOLDER, f"{sid}_{tipo}.csv")
    resumen_xlsx = os.path.join(REPORT_FOLDER, f"{sid}_{tipo}_resumen.xlsx")
    detalle_xlsx = os.path.join(REPORT_FOLDER, f"{sid}_{tipo}_detalle.xlsx")
    return csv_path, resumen_xlsx, detalle_xlsx


def _autosize(ws):
    for col in range(1, ws.max_column + 1):
        max_len = 0
        col_letter = get_column_letter(col)
        for row in range(1, ws.max_row + 1):
            v = ws.cell(row=row, column=col).value
            if v is None:
                continue
            max_len = max(max_len, len(str(v)))
        ws.column_dimensions[col_letter].width = min(max_len + 2, 60)


def export_excel_resumen_coloreado(semanal_df: pd.DataFrame, filepath: str):
    out = semanal_df.copy()
    out = out.sort_values(["premio", "dias_validos"], ascending=[False, False])

    with pd.ExcelWriter(filepath, engine="openpyxl") as writer:
        out.to_excel(writer, index=False, sheet_name="Resumen")
        ws = writer.sheets["Resumen"]

        for c in range(1, ws.max_column + 1):
            ws.cell(row=1, column=c).font = BOLD

        header = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
        premio_col = header.index("premio") + 1 if "premio" in header else None

        if premio_col:
            for r in range(2, ws.max_row + 1):
                val = ws.cell(r, premio_col).value
                fill = VERDE if val in (True, "True", "TRUE", 1) else ROJO
                for c in range(1, ws.max_column + 1):
                    ws.cell(r, c).fill = fill

        _autosize(ws)


def export_excel_detalle_coloreado(detalle_df: pd.DataFrame, filepath: str):
    out = detalle_df.copy()

    with pd.ExcelWriter(filepath, engine="openpyxl") as writer:
        out.to_excel(writer, index=False, sheet_name="Detalle")
        ws = writer.sheets["Detalle"]

        for c in range(1, ws.max_column + 1):
            ws.cell(row=1, column=c).font = BOLD

        header = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
        valido_col = header.index("dia_valido") + 1 if "dia_valido" in header else None

        if valido_col:
            for r in range(2, ws.max_row + 1):
                val = ws.cell(r, valido_col).value
                fill = VERDE if val in (True, "True", "TRUE", 1) else ROJO
                for c in range(1, ws.max_column + 1):
                    ws.cell(r, c).fill = fill

        _autosize(ws)


def load_state(tipo: str):
    sid = get_user_sid()
    csv_path, _, _ = paths_for(sid, tipo)

    if not os.path.exists(csv_path):
        return None

    # reglas actuales guardadas en sesión por tipo
    checadas_req = session.get(f"{tipo}_checadas_req", rules_por_tipo(tipo)["checadas_req"])
    dias_req = session.get(f"{tipo}_dias_req", rules_por_tipo(tipo)["dias_req"])

    df = cargar_datos(csv_path)
    diario = resumen_diario(df, checadas_requeridas=checadas_req)
    semanal = premio_semanal(diario, dias_validos_requeridos=dias_req)

    return {"df": df, "diario": diario, "semanal": semanal, "checadas_req": checadas_req, "dias_req": dias_req}


@app.route("/")
def root():
    return redirect(url_for("home"))


@app.route("/home")
def home():
    return render_template("home.html")


@app.route("/nomina/<tipo>", methods=["GET", "POST"])
def nomina(tipo):
    if tipo not in TIPOS_VALIDOS:
        return redirect(url_for("home"))

    # defaults por tipo (si no existen aún)
    if f"{tipo}_checadas_req" not in session or f"{tipo}_dias_req" not in session:
        r = rules_por_tipo(tipo)
        session[f"{tipo}_checadas_req"] = r["checadas_req"]
        session[f"{tipo}_dias_req"] = r["dias_req"]

    sid = get_user_sid()
    csv_path, _, _ = paths_for(sid, tipo)

    if request.method == "POST":
        archivo = request.files.get("archivo")
        if not archivo or archivo.filename == "":
            flash("No se recibió archivo.", "error")
        else:
            archivo.save(csv_path)
            session[f"{tipo}_last_filename"] = archivo.filename
            flash(f"CSV cargado: {archivo.filename}", "ok")

    state = None
    try:
        state = load_state(tipo)
    except Exception as e:
        flash(f"Error procesando CSV: {e}", "error")

    semanal = state["semanal"] if state else None
    checadas_req = state["checadas_req"] if state else session.get(f"{tipo}_checadas_req", 4)
    dias_req = state["dias_req"] if state else session.get(f"{tipo}_dias_req", 5)
    last_filename = session.get(f"{tipo}_last_filename")

    return render_template(
        "nomina.html",
        tipo=tipo,
        semanal=semanal,
        checadas_req=checadas_req,
        dias_req=dias_req,
        last_filename=last_filename
    )


@app.route("/nomina/<tipo>/config", methods=["POST"])
def config(tipo):
    if tipo not in TIPOS_VALIDOS:
        return redirect(url_for("home"))

    session[f"{tipo}_checadas_req"] = int(request.form.get("checadas_req", session.get(f"{tipo}_checadas_req", 4)))
    session[f"{tipo}_dias_req"] = int(request.form.get("dias_req", session.get(f"{tipo}_dias_req", 5)))
    flash("Reglas actualizadas.", "ok")

    return redirect(url_for("nomina", tipo=tipo))


@app.route("/nomina/<tipo>/detalle/<usuario>")
def detalle(tipo, usuario):
    if tipo not in TIPOS_VALIDOS:
        return redirect(url_for("home"))

    state = load_state(tipo)
    if not state:
        flash("Primero sube un CSV.", "error")
        return redirect(url_for("nomina", tipo=tipo))

    diario = state["diario"]
    det = diario[diario["No. de Usuario"].astype(str) == str(usuario)].copy()
    det = det.sort_values("Fecha")

    session[f"{tipo}_last_usuario"] = str(usuario)

    return render_template(
        "detalle.html",
        tipo=tipo,
        usuario=usuario,
        detalle=det.to_dict(orient="records"),
        checadas_req=state["checadas_req"]
    )


@app.route("/nomina/<tipo>/download/resumen")
def download_resumen(tipo):
    if tipo not in TIPOS_VALIDOS:
        return redirect(url_for("home"))

    sid = get_user_sid()
    _, resumen_xlsx, _ = paths_for(sid, tipo)

    state = load_state(tipo)
    if not state:
        flash("Primero sube un CSV.", "error")
        return redirect(url_for("nomina", tipo=tipo))

    export_excel_resumen_coloreado(state["semanal"], resumen_xlsx)
    return send_file(resumen_xlsx, as_attachment=True, download_name=f"reporte_resumen_{tipo}.xlsx")


@app.route("/nomina/<tipo>/download/detalle")
def download_detalle(tipo):
    if tipo not in TIPOS_VALIDOS:
        return redirect(url_for("home"))

    sid = get_user_sid()
    _, _, detalle_xlsx = paths_for(sid, tipo)

    state = load_state(tipo)
    if not state:
        flash("Primero sube un CSV.", "error")
        return redirect(url_for("nomina", tipo=tipo))

    usuario = session.get(f"{tipo}_last_usuario")
    if not usuario:
        flash("Abre el detalle de un usuario primero.", "error")
        return redirect(url_for("nomina", tipo=tipo))

    diario = state["diario"]
    det = diario[diario["No. de Usuario"].astype(str) == str(usuario)].copy()
    det = det.sort_values("Fecha")

    export_excel_detalle_coloreado(det, detalle_xlsx)
    return send_file(detalle_xlsx, as_attachment=True, download_name=f"detalle_{tipo}_{usuario}.xlsx")


@app.route("/nomina/<tipo>/reset")
def reset(tipo):
    if tipo not in TIPOS_VALIDOS:
        return redirect(url_for("home"))

    sid = get_user_sid()
    csv_path, resumen_xlsx, detalle_xlsx = paths_for(sid, tipo)

    for p in (csv_path, resumen_xlsx, detalle_xlsx):
        try:
            if os.path.exists(p):
                os.remove(p)
        except Exception:
            pass

    session.pop(f"{tipo}_last_usuario", None)
    session.pop(f"{tipo}_last_filename", None)
    flash("Periodo limpiado. Puedes subir otro CSV.", "ok")
    return redirect(url_for("nomina", tipo=tipo))


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
