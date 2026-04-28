import json
import os
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText

import pandas as pd
from dotenv import load_dotenv

load_dotenv()

SMTP_HOST = os.getenv("SMTP_HOST")
SMTP_PORT = int(os.getenv("SMTP_PORT", 587))
SMTP_USER = os.getenv("SMTP_USER")
SMTP_PASSWORD = os.getenv("SMTP_PASSWORD")

EXCEL_FILE = "tareas.xlsx"
JSON_FILE = "estudiantes.json"


def cargar_estudiantes(json_path):
    with open(json_path, "r", encoding="utf-8") as f:
        data = json.load(f)
    return {e["nombre_completo"]: e for e in data["estudiantes"]}


def cargar_tareas(excel_path):
    df = pd.read_excel(excel_path)
    df["Estudiante"] = df["Estudiante"].str.strip()
    columnas_requeridas = {"Estudiante", "Actividad", "Fecha_Entrega"}
    faltantes = columnas_requeridas - set(df.columns)
    if faltantes:
        raise ValueError(f"El Excel no tiene las columnas requeridas: {faltantes}")
    return df


def generar_tabla_html(tareas):
    tiene_curso = "Curso" in tareas.columns
    filas = ""
    for _, row in tareas.iterrows():
        curso_td = f"<td style='padding:8px;border:1px solid #ddd;'>{row['Curso']}</td>" if tiene_curso else ""
        fecha = pd.to_datetime(row["Fecha_Entrega"]).strftime("%d/%m/%Y") if pd.notna(row["Fecha_Entrega"]) else "—"
        filas += f"""
        <tr>
            {curso_td}
            <td style="padding:8px;border:1px solid #ddd;">{row['Actividad']}</td>
            <td style="padding:8px;border:1px solid #ddd;">{fecha}</td>
        </tr>"""

    encabezado_curso = "<th style='padding:10px;border:1px solid #ddd;'>Curso</th>" if tiene_curso else ""
    return f"""
    <table style="border-collapse:collapse;width:100%;font-family:Arial,sans-serif;font-size:14px;">
        <thead>
            <tr style="background-color:#003366;color:white;">
                {encabezado_curso}
                <th style="padding:10px;border:1px solid #ddd;">Actividad Pendiente</th>
                <th style="padding:10px;border:1px solid #ddd;">Fecha de Entrega</th>
            </tr>
        </thead>
        <tbody>{filas}</tbody>
    </table>"""


def generar_cuerpo_html(padre_tutor, nombre_alumno, grado, seccion, num_tareas, tabla_html):
    tarea_texto = "tarea" if num_tareas == 1 else "tareas"
    return f"""
    <html>
    <body style="font-family:Arial,sans-serif;color:#333;max-width:700px;margin:auto;">
        <div style="background-color:#003366;padding:20px;text-align:center;">
            <h2 style="color:white;margin:0;">Colegio Mesoamericano</h2>
            <p style="color:#cce0ff;margin:5px 0 0;">Aviso Académico — Tareas Pendientes</p>
        </div>
        <div style="padding:24px;">
            <p>Estimado/a <strong>{padre_tutor}</strong>,</p>
            <p>Le informamos que su hijo/a <strong>{nombre_alumno}</strong>, estudiante de
            <strong>{grado} sección {seccion}</strong>, tiene <strong>{num_tareas} {tarea_texto} pendiente(s)</strong>
            de entrega:</p>
            {tabla_html}
            <br>
            <p>Le pedimos coordinar con su hijo/a para que pueda ponerse al día lo antes posible.
            Ante cualquier consulta, no dude en comunicarse con nosotros.</p>
            <p style="margin-top:32px;">Atentamente,<br>
            <strong>Departamento Académico</strong><br>
            Colegio Mesoamericano</p>
        </div>
        <div style="background-color:#f0f0f0;padding:12px;text-align:center;font-size:12px;color:#888;">
            Este es un mensaje automático. Por favor no responda directamente a este correo.
        </div>
    </body>
    </html>"""


def enviar_correo(destinatario, asunto, cuerpo_html):
    try:
        msg = MIMEMultipart("alternative")
        msg["Subject"] = asunto
        msg["From"] = SMTP_USER
        msg["To"] = destinatario
        msg.attach(MIMEText(cuerpo_html, "html", "utf-8"))

        with smtplib.SMTP(SMTP_HOST, SMTP_PORT) as server:
            server.ehlo()
            server.starttls()
            server.login(SMTP_USER, SMTP_PASSWORD)
            server.sendmail(SMTP_USER, destinatario, msg.as_string())
        print(f"  OK  Correo enviado a {destinatario}")
        return True
    except smtplib.SMTPAuthenticationError:
        print(f"  ERR Error de autenticación SMTP. Revisa SMTP_USER y SMTP_PASSWORD en .env")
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

    # Validar configuración SMTP antes de procesar
    if not all([SMTP_HOST, SMTP_USER, SMTP_PASSWORD]):
        print("\nERROR: Faltan variables en el archivo .env.")
        print("Copia .env.example a .env y completa los valores.\n")
        return

    try:
        estudiantes = cargar_estudiantes(JSON_FILE)
    except FileNotFoundError:
        print(f"\nERROR: No se encontró '{JSON_FILE}'.")
        return

    try:
        df = cargar_tareas(EXCEL_FILE)
    except FileNotFoundError:
        print(f"\nERROR: No se encontró '{EXCEL_FILE}'.")
        return
    except ValueError as e:
        print(f"\nERROR en el Excel: {e}")
        return

    print(f"\nEstudiantes en base de datos : {len(estudiantes)}")
    print(f"Filas de tareas en el Excel  : {len(df)}")
    print(f"Estudiantes con tareas       : {df['Estudiante'].nunique()}")
    print()

    enviados = 0
    omitidos = 0

    for nombre, grupo in df.groupby("Estudiante"):
        if nombre not in estudiantes:
            print(f"  WARN '{nombre}' no está en {JSON_FILE}. Se omite.")
            omitidos += 1
            continue

        info = estudiantes[nombre]
        num_tareas = len(grupo)

        if "Curso" in grupo.columns:
            cursos = ", ".join(grupo["Curso"].dropna().unique())
            print(f"Procesando: {nombre} — {num_tareas} tarea(s) en: {cursos}")
        else:
            print(f"Procesando: {nombre} — {num_tareas} tarea(s)")

        tabla = generar_tabla_html(grupo)
        asunto = (
            f"Colegio Mesoamericano - Tareas Pendientes: "
            f"{nombre} - {info['grado']} {info['seccion']}"
        )
        cuerpo = generar_cuerpo_html(
            info["padre_tutor"], nombre, info["grado"], info["seccion"], num_tareas, tabla
        )

        if enviar_correo(info["email_padre"], asunto, cuerpo):
            enviados += 1

    print()
    print("=" * 55)
    print(f"  Correos enviados : {enviados}")
    print(f"  Omitidos (sin match en JSON) : {omitidos}")
    print("=" * 55)


if __name__ == "__main__":
    main()
