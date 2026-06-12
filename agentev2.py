# ══════════════════════════════════════════════
# AGENTE LOCAL - Scrap Analisis
# ══════════════════════════════════════════════
import os
import locale
import openpyxl
import smtplib
import schedule
import time
from datetime import datetime, timedelta
from dotenv import load_dotenv
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders

# ── Festivos (mes, dia) ────────────────────────
FESTIVOS = [
    (1, 1), (1, 2), (1, 3),
    (2, 3), (3, 17), (5, 1),
    (9, 16), (11, 18), (12, 25),
]

def es_festivo(fecha):
    return (fecha.month, fecha.day) in FESTIVOS

def log(mensaje):
    ahora = datetime.now().strftime('%d/%m/%Y %H:%M:%S')
    linea = f"[{ahora}] {mensaje}"
    print(linea)
    with open(r"C:\Agente\logs\historial.txt", "a", encoding="utf-8") as f:
        f.write(linea + "\n")

# ── Carga el .env ──────────────────────────────
load_dotenv()
EMAIL        = os.getenv("EMAIL")
PASSWORD     = os.getenv("PASSWORD")
DESTINATARIO = os.getenv("DESTINATARIO")
RUTA_BASE    = os.getenv("RUTA_BASE")
RUTA_DESTINO = os.getenv("RUTA_DESTINO")

# ── Ruta dinámica del archivo fuente ───────────
def obtener_ruta():
    locale.setlocale(locale.LC_TIME, 'Spanish_Mexico.1252')

    referencia = datetime.now() - timedelta(days=1)
    while referencia.weekday() in (5, 6) or es_festivo(referencia):
        referencia -= timedelta(days=1)

    dia  = referencia.day
    mes  = referencia.strftime('%B').capitalize()
    anio = referencia.year

    carpeta_anio   = f"Analisis de Scrap {anio}"
    carpeta_mes    = f"{mes.upper()} {anio}"
    nombre_archivo = f"Scrap Analisis {dia} de {mes} {anio}.xlsx"

    ruta_completa = os.path.join(
        RUTA_BASE,
        carpeta_anio,
        carpeta_mes,
        nombre_archivo
    )

    print(f"📅 Día hábil anterior : {dia} de {mes} {anio}")
    print(f"📂 Ruta construida    : {ruta_completa}")
    return ruta_completa

# ── Copiar data → DATOS_CRUDOS ─────────────────
def procesar_excel(ruta_origen):
    import win32com.client

    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False        # corre en segundo plano
    excel.DisplayAlerts = False  # no muestra ventanas de aviso

    try:
        # Abre ambos archivos
        wb_origen  = excel.Workbooks.Open(ruta_origen)
        wb_destino = excel.Workbooks.Open(RUTA_DESTINO)

        src = wb_origen.Sheets("Data")
        dst = wb_destino.Sheets("DATOS_CRUDOS")

        # Copia todo desde fila 2 en origen
        ultima_fila = src.Cells(src.Rows.Count, 1).End(-4162).Row  # xlUp
        ultima_col  = 33  # solo columnas de datos, respeta _LP_

        src.Range(
            src.Cells(2, 1),
            src.Cells(ultima_fila, ultima_col)
        ).Copy()

        # Limpia destino desde A4 solo col 1-33
        dst.Range(
            dst.Cells(4, 1),
            dst.Cells(dst.Rows.Count, ultima_col)
        ).ClearContents()

        # Pega solo valores (sin formatos ni fórmulas)
        dst.Cells(4, 1).PasteSpecial(Paste=-4163)  # xlPasteValues

        # Recalcula todo
        wb_destino.Application.Calculate()

        # Guarda y cierra
        wb_destino.Save()
        wb_origen.Close(False)
        wb_destino.Close(True)

        filas = ultima_fila - 1
        log(f"✅ {filas} filas copiadas via Excel real — sin daño a fórmulas")
        return filas

    except Exception as e:
        log(f"🔴 Error en procesar_excel: {str(e)}")
        raise e

    finally:
        excel.Quit()
# ── Enviar correo con adjunto ──────────────────
def enviar_correo():
    msg            = MIMEMultipart()
    msg['From']    = EMAIL
    msg['To']      = DESTINATARIO
    msg['Subject'] = f"Reporte Scrap - {datetime.now().strftime('%d/%m/%Y')}"

    cuerpo = "Hola,\n\nSe adjunta el archivo de Scrap Analisis actualizado.\n\nSaludos,\nAgente Python"
    msg.attach(MIMEText(cuerpo, 'plain'))

    with open(RUTA_DESTINO, 'rb') as f:
        adjunto = MIMEBase('application', 'octet-stream')
        adjunto.set_payload(f.read())
        encoders.encode_base64(adjunto)
        adjunto.add_header('Content-Disposition',
            f'attachment; filename="{os.path.basename(RUTA_DESTINO)}"')
        msg.attach(adjunto)

    with smtplib.SMTP_SSL('smtp.gmail.com', 465) as server:
        server.login(EMAIL, PASSWORD)
        server.sendmail(EMAIL, DESTINATARIO, msg.as_string())

    print(f"📧 Correo enviado a {DESTINATARIO}")

# ── Aviso si no existe el archivo ─────────────
def enviar_aviso(ruta):
    msg            = MIMEText(f"No se encontro el archivo esperado:\n\n{ruta}\n\nRevisa que ya fue guardado.")
    msg['From']    = EMAIL
    msg['To']      = DESTINATARIO
    msg['Subject'] = "Agente: archivo no encontrado"

    with smtplib.SMTP_SSL('smtp.gmail.com', 465) as server:
        server.login(EMAIL, PASSWORD)
        server.sendmail(EMAIL, DESTINATARIO, msg.as_string())

    print(f"⚠️  Aviso enviado a {DESTINATARIO}")

# ── Tarea principal ────────────────────────────
def tarea():
    print(f"\n🕐 Iniciando tarea: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}")
    ruta = obtener_ruta()

    # ── DIAGNÓSTICO ────────────────────────────
    print(f"📧 EMAIL        : {EMAIL}")
    print(f"📧 DESTINATARIO : {DESTINATARIO}")
    print(f"📂 RUTA_DESTINO : {RUTA_DESTINO}")
    print(f"🔍 ¿Existe ruta origen?  : {os.path.exists(ruta)}")
    print(f"🔍 ¿Existe ruta destino? : {os.path.exists(RUTA_DESTINO)}")
    # ───────────────────────────────────────────

    if not os.path.exists(ruta):
        print(f"⚠️  Archivo no encontrado: {ruta}")
        enviar_aviso(ruta)
        return

    procesar_excel(ruta)
    enviar_correo()
    print("✅ Tarea completada\n")

# ── Prueba manual ──────────────────────────────
tarea()

# ── Programar horario ──────────────────────────
schedule.every().day.at("13:00").do(tarea)

print("🤖 Agente corriendo...")
print(f"⏰ Próxima ejecución: {schedule.next_run()}")

while True:
    schedule.run_pending()
    time.sleep(30)