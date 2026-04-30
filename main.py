import base64
import json
import os
import re
import smtplib
from datetime import date
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path

import pandas as pd
from dotenv import load_dotenv

BASE_DIR = Path(__file__).parent
load_dotenv(BASE_DIR / ".env")

SMTP_HOST = os.getenv("SMTP_HOST")
SMTP_PORT = int(os.getenv("SMTP_PORT", 587))
SMTP_USER = os.getenv("SMTP_USER")
SMTP_PASSWORD = os.getenv("SMTP_PASSWORD")

EXCEL_FILE = str(BASE_DIR / "tareas.xlsx")
JSON_FILE = str(BASE_DIR / "estudiantes.json")


def _get_logo_base64():
    """Returns logo as base64 data URI (no longer used, kept for reference)."""
    pass


def _get_brandon_fonts_css():
    """Returns Brandon fonts as @font-face CSS (no longer used, kept for reference)."""
    pass


def cargar_estudiantes(json_path):
    """
    Returns (por_nombre, por_email):
      por_nombre: dict keyed by nombre_completo
      por_email:  dict keyed by email_estudiante (lowercase), if field exists in JSON
    """
    with open(json_path, "r", encoding="utf-8") as f:
        data = json.load(f)
    por_nombre = {}
    por_email = {}
    for e in data["estudiantes"]:
        por_nombre[e["nombre_completo"]] = e
        email_est = e.get("email_estudiante", "")
        if email_est:
            por_email[email_est.lower()] = e
    return por_nombre, por_email


def _buscar_estudiante(por_nombre, por_email, clave, nombre_display=None):
    """
    Look up student info dict.
    If clave contains '@' it's an email; otherwise treat as nombre_completo.
    Falls back to nombre_display lookup when email match fails.
    """
    if "@" in clave:
        info = por_email.get(clave.lower())
        if info is None and nombre_display:
            info = por_nombre.get(nombre_display)
        return info
    return por_nombre.get(clave)


def detectar_formato_excel(excel_path):
    """
    Returns 'notas' for a grade-matrix Excel (e.g. Computación Aplicada style)
    or 'lista' for the flat task-list format (columns: Estudiante, Actividad, Fecha_Entrega).
    """
    raw = pd.read_excel(excel_path, header=None, nrows=2, engine="openpyxl")
    first_row = [str(v).strip() for v in raw.iloc[0] if pd.notna(v)]
    if "Estudiante" in first_row:
        return "lista"
    return "notas"


def cargar_tareas(excel_path):
    """Reads the flat task-list Excel (Estudiante, Actividad, Fecha_Entrega, optional Curso)."""
    df = pd.read_excel(excel_path, engine="openpyxl")
    df["Estudiante"] = df["Estudiante"].astype(str).str.strip()
    columnas_requeridas = {"Estudiante", "Actividad", "Fecha_Entrega"}
    faltantes = columnas_requeridas - set(df.columns)
    if faltantes:
        raise ValueError(f"El Excel no tiene las columnas requeridas: {faltantes}")
    return df


_MESES_ES = {
    "ene": 1, "feb": 2, "mar": 3, "abr": 4, "may": 5, "jun": 6,
    "jul": 7, "ago": 8, "sep": 9, "oct": 10, "nov": 11, "dic": 12,
}


def _parsear_fecha(valor, anio_referencia):
    """
    Parses a date value from an Excel cell.
    Handles:
      - Already a datetime/Timestamp object
      - Strings like "17-abr", "17-abril", "17/04", "17/04/2026"
    Returns a pd.Timestamp or pd.NaT.
    """
    if pd.isna(valor):
        return pd.NaT
    if isinstance(valor, (pd.Timestamp,)):
        return valor
    if hasattr(valor, "year"):
        return pd.Timestamp(valor)

    texto = str(valor).strip().lower()

    # Try "DD-mmm" or "DD-mes" Spanish format (e.g. "17-abr", "17-abril")
    m = re.match(r"^(\d{1,2})[-/]([a-záéíóúü]+)$", texto)
    if m:
        dia = int(m.group(1))
        mes_str = m.group(2)[:3]
        mes = _MESES_ES.get(mes_str)
        if mes:
            return pd.Timestamp(year=anio_referencia, month=mes, day=dia)

    # Fallback: let pandas try
    result = pd.to_datetime(texto, errors="coerce", dayfirst=True)
    if pd.notna(result):
        return result

    return pd.NaT


def cargar_tareas_desde_notas(excel_path):
    """
    Reads a grade-matrix Excel and returns a DataFrame of pending tasks (score == 0).

    Expected layout:
      Row 0: [Course name, ..., date1,  date2,  ...]
      Row 1: [Section,     ..., task1,  task2,  ...]
      Row 2: [Label row,   ..., max1,   max2,   ...]  (e.g. "ABRIR CLASSROOM")
      Row 3: empty
      Row 4: "Promedio de la clase"  (skip)
      Row 5+: [Apellido, Nombre, Email, Promedio, score1, score2, ...]

    Columns 0-3 are student metadata; task columns start at index 4.

    Returns DataFrame with columns:
      Clave, Nombre_Completo, Curso, Seccion, Actividad, Fecha_Entrega
    """
    raw = pd.read_excel(excel_path, header=None, dtype=object, engine="openpyxl")

    # Try to extract reference year from filename (e.g. "...29-04-2026.xlsx")
    anio_ref = date.today().year
    year_match = re.search(r"(\d{4})", Path(excel_path).name)
    if year_match:
        anio_ref = int(year_match.group(1))

    curso = str(raw.iloc[0, 0]).strip() if pd.notna(raw.iloc[0, 0]) else "Sin Curso"
    seccion = str(raw.iloc[1, 0]).strip() if pd.notna(raw.iloc[1, 0]) else ""

    FIRST_TASK_COL = 4
    FIRST_STUDENT_ROW = 5

    n_tasks = raw.shape[1] - FIRST_TASK_COL
    task_names = []
    task_dates = []
    for i in range(n_tasks):
        name_cell = raw.iloc[1, FIRST_TASK_COL + i]
        date_cell = raw.iloc[0, FIRST_TASK_COL + i]
        task_names.append(
            str(name_cell).strip() if pd.notna(name_cell) else f"Tarea {i + 1}"
        )
        task_dates.append(_parsear_fecha(date_cell, anio_ref))

    records = []
    for row_idx in range(FIRST_STUDENT_ROW, raw.shape[0]):
        apellido_cell = raw.iloc[row_idx, 0]
        nombre_cell = raw.iloc[row_idx, 1]
        email_cell = raw.iloc[row_idx, 2]

        if pd.isna(apellido_cell) or str(apellido_cell).strip().lower() in ("nan", ""):
            continue

        apellido = str(apellido_cell).strip()
        nombre = str(nombre_cell).strip() if pd.notna(nombre_cell) else ""
        email_raw = str(email_cell).strip().lower() if pd.notna(email_cell) else ""
        email = email_raw if "@" in email_raw else ""
        nombre_completo = f"{nombre} {apellido}".strip()
        clave = email if email else nombre_completo

        for i, task in enumerate(task_names):
            cell = raw.iloc[row_idx, FIRST_TASK_COL + i]
            if pd.isna(cell):
                continue
            try:
                score = float(str(cell).replace(",", "."))
            except (ValueError, TypeError):
                continue

            if score == 0:
                fecha = task_dates[i]
                records.append(
                    {
                        "Clave": clave,
                        "Nombre_Completo": nombre_completo,
                        "Curso": curso,
                        "Seccion": seccion,
                        "Actividad": task,
                        "Fecha_Entrega": fecha,
                    }
                )

    return pd.DataFrame(
        records,
        columns=["Clave", "Nombre_Completo", "Curso", "Seccion", "Actividad", "Fecha_Entrega"],
    )


def cargar_tareas_auto(excel_path):
    """
    Auto-detects the Excel format and returns (df, formato).

    Both formats produce a DataFrame with at minimum:
      Clave, Nombre_Completo, Actividad, Fecha_Entrega, Curso
    """
    formato = detectar_formato_excel(excel_path)
    if formato == "notas":
        df = cargar_tareas_desde_notas(excel_path)
    else:
        df_raw = cargar_tareas(excel_path)
        df = df_raw.copy()
        df.rename(columns={"Estudiante": "Clave"}, inplace=True)
        df["Nombre_Completo"] = df["Clave"]
        if "Curso" not in df.columns:
            df["Curso"] = ""
        if "Seccion" not in df.columns:
            df["Seccion"] = ""
    return df, formato


def cargar_multiples_excels(excel_paths):
    """
    Processes one or more Excel files and returns a combined DataFrame.
    Adds Fecha_Limite = Fecha_Entrega + 15 days (last day to receive at 20% score).
    """
    dfs = []
    for path in excel_paths:
        df, _ = cargar_tareas_auto(path)
        dfs.append(df)
    if not dfs:
        return pd.DataFrame(
            columns=["Clave", "Nombre_Completo", "Curso", "Seccion",
                     "Actividad", "Fecha_Entrega", "Fecha_Limite"]
        )
    combined = pd.concat(dfs, ignore_index=True)
    combined["Fecha_Limite"] = (
        pd.to_datetime(combined["Fecha_Entrega"]) + pd.Timedelta(days=15)
    )
    return combined


def generar_tabla_html(tareas):
    tiene_curso = "Curso" in tareas.columns and tareas["Curso"].notna().any()
    tiene_limite = "Fecha_Limite" in tareas.columns and tareas["Fecha_Limite"].notna().any()
    filas = ""
    for _, row in tareas.iterrows():
        curso_td = (
            f"<td style='padding:8px;border:1px solid #ddd;'>{row['Curso']}</td>"
            if tiene_curso
            else ""
        )
        fecha = (
            pd.to_datetime(row["Fecha_Entrega"]).strftime("%d/%m/%Y")
            if pd.notna(row["Fecha_Entrega"])
            else "—"
        )
        limite_td = ""
        if tiene_limite:
            limite = (
                pd.to_datetime(row["Fecha_Limite"]).strftime("%d/%m/%Y")
                if pd.notna(row["Fecha_Limite"])
                else "—"
            )
            limite_td = (
                f"<td style='padding:8px;border:1px solid #ddd;"
                f"color:#dc2626;font-weight:bold;'>{limite}</td>"
            )
        filas += f"""
        <tr>
            {curso_td}
            <td style="padding:8px;border:1px solid #ddd;font-family:Arial,sans-serif;">{row['Actividad']}</td>
            <td style="padding:8px;border:1px solid #ddd;font-family:Arial,sans-serif;">{fecha}</td>
            {limite_td}
        </tr>"""

    encabezado_curso = (
        "<th style='padding:10px;border:1px solid #ddd;font-weight:bold;'>Curso</th>"
        if tiene_curso
        else ""
    )
    encabezado_limite = (
        "<th style='padding:10px;border:1px solid #ddd;"
        "background-color:#7f1d1d;font-weight:bold;color:white;'>Último día (20%)</th>"
        if tiene_limite
        else ""
    )
    return f"""
    <table style="border-collapse:collapse;width:100%;font-size:14px;font-family:Arial,sans-serif;">
        <thead>
            <tr style="background-color:#003366;color:white;">
                {encabezado_curso}
                <th style="padding:10px;border:1px solid #ddd;font-weight:bold;">Actividad Pendiente</th>
                <th style="padding:10px;border:1px solid #ddd;font-weight:bold;">Fecha de Entrega</th>
                {encabezado_limite}
            </tr>
        </thead>
        <tbody>{filas}</tbody>
    </table>"""


def generar_cuerpo_html(padre_tutor, nombre_alumno, grado, seccion, num_tareas, tabla_html):
    tarea_texto = "tarea" if num_tareas == 1 else "tareas"

    return f"""
    <html>
    <head>
        <meta charset="utf-8">
    </head>
    <body style="font-family:Arial,sans-serif;color:#333;max-width:700px;margin:auto;">
        <div style="background-color:#003366;padding:20px;text-align:center;">
            <h2 style="color:white;margin:0;font-size:22px;font-weight:bold;">
                Colegio Mesoamericano</h2>
            <p style="color:#cce0ff;margin:3px 0 0;font-size:11px;">
                Área de Tecnología — Tareas Pendientes</p>
        </div>
        <div style="padding:20px;line-height:1.6;">
            <p>Estimado/a</strong>,</p>
            <p>Le informo que su hijo/a <strong>{nombre_alumno}</strong>,
                estudiante de <strong>{grado} sección {seccion}</strong>,
                tiene <span style="color:#dc2626;font-weight:bold;">{num_tareas} {tarea_texto} pendiente(s)</span>
                de entrega:</p>
            {tabla_html}
            <br>
            <div style="background-color:#fff7ed;border-left:4px solid #f97316;padding:12px 14px;margin:16px 0;border-radius:4px;">
                <p style="font-size:13px;color:#7c2d12;margin:0 0 8px;font-weight:bold;">
                    Nota importante sobre calificación:
                </p>
                <p style="font-size:13px;color:#7c2d12;margin:0;line-height:1.5;">
                    Las tareas entregadas después de la <em>Fecha de Entrega</em> y hasta el <em>Último día</em>
                    serán recibidas con base en el <strong>Reglamento Interno</strong> del colegio.
                    Puede consultar más información de las tareas y su calificación en Classroom.
                </p>
            </div>
            <p style="margin-top:16px;">
                Le pido coordinar con su hijo/a para que pueda ponerse al día lo antes posible.
                Ante cualquier consulta, no dude en comunicarse conmigo respondiendo directamente este correo.
            </p>
            <p style="margin-top:32px;">
                Atentamente,<br>
                <strong>Diego Cuestas</strong><br>
                Profesor de Tecnología<br>
                Colegio Mesoamericano
            </p>
        </div>
    </body>
    </html>"""


def enviar_correo(destinatario, asunto, cuerpo_html):
    try:
        msg = MIMEMultipart("related")
        msg_alt = MIMEMultipart("alternative")
        msg.attach(msg_alt)

        msg["Subject"] = asunto
        msg["From"] = SMTP_USER
        msg["To"] = destinatario

        msg_alt.attach(MIMEText(cuerpo_html, "html", "utf-8"))

        if SMTP_PORT == 465:
            ctx = smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT)
        else:
            ctx = smtplib.SMTP(SMTP_HOST, SMTP_PORT)

        with ctx as server:
            if SMTP_PORT != 465:
                server.ehlo()
                server.starttls()
            server.login(SMTP_USER, SMTP_PASSWORD)
            server.sendmail(SMTP_USER, destinatario, msg.as_string())
        print(f"  OK  Correo enviado a {destinatario}")
        return True
    except smtplib.SMTPAuthenticationError:
        print("  ERR Error de autenticación SMTP. Revisa SMTP_USER y SMTP_PASSWORD en .env")
        return False
    except smtplib.SMTPException as e:
        print(f"  ERR Error SMTP al enviar a {destinatario}: {e}")
        return False
    except Exception as e:
        print(f"  ERR Error inesperado al enviar a {destinatario}: {e}")
        return False


def main():
    print("=" * 55)
    print("  Automatización de Correos — Colegio Mesoamericano")
    print("=" * 55)

    if not all([SMTP_HOST, SMTP_USER, SMTP_PASSWORD]):
        print("\nERROR: Faltan variables en el archivo .env.")
        print("Copia .env.example a .env y completa los valores.\n")
        return

    try:
        por_nombre, por_email = cargar_estudiantes(JSON_FILE)
    except FileNotFoundError:
        print(f"\nERROR: No se encontró '{JSON_FILE}'.")
        return

    try:
        df, formato = cargar_tareas_auto(EXCEL_FILE)
    except FileNotFoundError:
        print(f"\nERROR: No se encontró '{EXCEL_FILE}'.")
        return
    except ValueError as e:
        print(f"\nERROR en el Excel: {e}")
        return

    label_formato = "Matriz de notas" if formato == "notas" else "Lista de tareas"
    print(f"\nFormato detectado              : {label_formato}")
    print(f"Estudiantes en base de datos   : {len(por_nombre)}")
    print(f"Filas de tareas pendientes     : {len(df)}")
    print(f"Estudiantes con tareas         : {df['Clave'].nunique()}")
    print()

    enviados = 0
    omitidos = 0

    for clave, grupo in df.groupby("Clave"):
        nombre_display = grupo["Nombre_Completo"].iloc[0]
        info = _buscar_estudiante(por_nombre, por_email, clave, nombre_display)

        if info is None:
            print(f"  WARN '{nombre_display}' ({clave}) no está en {JSON_FILE}. Se omite.")
            omitidos += 1
            continue

        num_tareas = len(grupo)
        cursos = ", ".join(grupo["Curso"].dropna().unique()) if "Curso" in grupo.columns else ""
        sufijo = f" — {num_tareas} tarea(s) en: {cursos}" if cursos else f" — {num_tareas} tarea(s)"
        print(f"Procesando: {nombre_display}{sufijo}")

        tabla = generar_tabla_html(grupo)
        asunto = (
            f"Colegio Mesoamericano - Tareas Pendientes: "
            f"{nombre_display} - {info['grado']} {info['seccion']}"
        )
        cuerpo = generar_cuerpo_html(
            info["padre_tutor"],
            nombre_display,
            info["grado"],
            info["seccion"],
            num_tareas,
            tabla,
        )

        if enviar_correo(info["email_padre"], asunto, cuerpo):
            enviados += 1

    print()
    print("=" * 55)
    print(f"  Correos enviados             : {enviados}")
    print(f"  Omitidos (sin match en JSON) : {omitidos}")
    print("=" * 55)


if __name__ == "__main__":
    main()
