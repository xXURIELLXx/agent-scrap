# ══════════════════════════════════════════════
# AGENTE LOCAL - Scrap Analisis Low Press
# ══════════════════════════════════════════════
import os
import locale
import smtplib
import schedule
import time
import win32com.client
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

# ── Carga el .env ──────────────────────────────
load_dotenv(r"C:\Agente\.env")
EMAIL        = os.getenv("EMAIL")
PASSWORD     = os.getenv("PASSWORD")
DESTINATARIO = os.getenv("DESTINATARIO")
RUTA_BASE    = os.getenv("RUTA_BASE")
RUTA_DESTINO = os.getenv("RUTA_DESTINO")
HOJA_ORIGEN  = os.getenv("HOJA_ORIGEN",  "Data")
HOJA_DESTINO = os.getenv("HOJA_DESTINO", "DATOS_CRUDOS")

FILA_INICIO_ORIGEN  = 5
FILA_INICIO_DESTINO = 4

# ── Log ────────────────────────────────────────
def log(mensaje):
    ahora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    linea = "[" + ahora + "] " + mensaje
    print(linea)
    with open(r"C:\Agente\logs\historial.txt", "a", encoding="utf-8") as f:
        f.write(linea + "\n")

# ── Ruta dinamica del archivo fuente ───────────
def obtener_ruta():
    locale.setlocale(locale.LC_TIME, "Spanish_Mexico.1252")
    referencia = datetime.now() - timedelta(days=1)
    while referencia.weekday() in (5, 6) or es_festivo(referencia):
        referencia -= timedelta(days=1)
    dia  = referencia.day
    mes  = referencia.strftime("%B").capitalize()
    anio = referencia.year
    carpeta_anio   = "Analisis de Scrap " + str(anio)
    carpeta_mes    = mes.upper() + " " + str(anio)
    nombre_archivo = "Scrap Analisis " + str(dia) + " de " + mes + " " + str(anio) + ".xlsx"
    ruta_completa  = os.path.join(RUTA_BASE, carpeta_anio, carpeta_mes, nombre_archivo)
    log("Dia habil anterior : " + str(dia) + " de " + mes + " " + str(anio))
    log("Ruta origen        : " + ruta_completa)
    return ruta_completa, dia, mes, anio

# ── Procesar Excel ─────────────────────────────
def procesar_excel(ruta_origen):
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.AskToUpdateLinks = False

    try:
        wb_origen  = excel.Workbooks.Open(ruta_origen,  UpdateLinks=0, ReadOnly=True)
        wb_destino = excel.Workbooks.Open(RUTA_DESTINO, UpdateLinks=0, ReadOnly=False, IgnoreReadOnlyRecommended=True)

        excel.ScreenUpdating = False
        excel.Calculation = -4135

        src = wb_origen.Sheets(HOJA_ORIGEN)
        dst = wb_destino.Sheets(HOJA_DESTINO)

        ultima_fila = src.Cells(src.Rows.Count, 2).End(-4162).Row
        ultima_col  = 33
        filas       = ultima_fila - FILA_INICIO_ORIGEN + 1

        valores = src.Range(
            src.Cells(FILA_INICIO_ORIGEN, 1),
            src.Cells(ultima_fila, ultima_col)
        ).Value

        dst.Range(
            dst.Cells(FILA_INICIO_DESTINO, 1),
            dst.Cells(FILA_INICIO_DESTINO + filas + 10, ultima_col)
        ).ClearContents()

        dst.Range(
            dst.Cells(FILA_INICIO_DESTINO, 1),
            dst.Cells(FILA_INICIO_DESTINO + filas - 1, ultima_col)
        ).Value = valores

        log("Valores pegados: " + str(filas) + " filas desde A4")

        fila_fin = FILA_INICIO_DESTINO + filas - 1
        rango_lp = dst.Range(dst.Cells(FILA_INICIO_DESTINO, 34), dst.Cells(fila_fin, 34))
        rango_lp.FormulaR1C1 = '=IF(ISNUMBER(SEARCH("Baja Presion",RC21)),ROW()-3,"")'

        log("Formulas _LP_ escritas en columna AH")

        excel.Calculation = -4105
        wb_destino.Application.Calculate()
        log("Recalculo completado")

        excel.ScreenUpdating = True
        wb_destino.Save()
        log("Archivo guardado")

        wb_origen.Close(False)
        wb_destino.Close(False)
        return filas

    finally:
        excel.Quit()

# ── Enviar correo exitoso ──────────────────────
def enviar_correo_exito(dia, mes, anio, filas):
    msg            = MIMEMultipart()
    msg["From"]    = EMAIL
    msg["To"]      = DESTINATARIO
    msg["Subject"] = "Reporte Scrap Low Press listo -- " + str(dia) + " de " + mes + " " + str(anio)

    cuerpo = "Hola! \n\n"
    cuerpo += "Espero que estes teniendo un buen dia.\n\n"
    cuerpo += "Te mando el reporte de Scrap Low Press del " + str(dia) + " de " + mes + " " + str(anio) + ", "
    cuerpo += "ya quedo actualizado y adjunto aqui.\n\n"
    cuerpo += "Aqui un resumen rapido de lo que hice:\n"
    cuerpo += "  Lei el archivo fuente del dia\n"
    cuerpo += "  Copie " + str(filas) + " filas a DATOS_CRUDOS desde A4\n"
    cuerpo += "  Actualice el filtro de Baja Presion\n"
    cuerpo += "  Todo se actualizo solito, sin que nadie tuviera que hacer nada\n\n"
    cuerpo += "Si ves algo raro o necesitas que lo vuelva a correr, solo avisame.\n\n"
    cuerpo += "Que tengas un excelente dia!\n\n"
    cuerpo += "-- Agente Scrap\n"
    cuerpo += "   Automatizacion | Turno completo, sin quejas"

    msg.attach(MIMEText(cuerpo, "plain"))

    with open(RUTA_DESTINO, "rb") as f:
        adjunto = MIMEBase("application", "octet-stream")
        adjunto.set_payload(f.read())
        encoders.encode_base64(adjunto)
        adjunto.add_header("Content-Disposition",
            "attachment; filename=\"" + os.path.basename(RUTA_DESTINO) + "\"")
        msg.attach(adjunto)

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
        server.login(EMAIL, PASSWORD)
        server.sendmail(EMAIL, DESTINATARIO, msg.as_string())

    log("Correo de exito enviado a " + DESTINATARIO)

# ── Enviar aviso archivo no encontrado ─────────
def enviar_aviso(ruta, dia, mes, anio):
    msg            = MIMEMultipart()
    msg["From"]    = EMAIL
    msg["To"]      = DESTINATARIO
    msg["Subject"] = "Scrap " + str(dia) + " de " + mes + " -- archivo no encontrado todavia"

    cuerpo = "Hola! \n\n"
    cuerpo += "Pase a buscar el archivo de Scrap del " + str(dia) + " de " + mes + " " + str(anio) + "\n"
    cuerpo += "y todavia no lo encuentro en la ruta donde normalmente vive.\n\n"
    cuerpo += "La ruta que revise fue:\n  " + ruta + "\n\n"
    cuerpo += "Puede ser que:\n"
    cuerpo += "  Aun no haya sido guardado (lo mas probable)\n"
    cuerpo += "  El nombre o la carpeta cambio un poquito\n"
    cuerpo += "  Hay algun problema de conexion con la red T:\\\n\n"
    cuerpo += "Manana vuelvo a intentarlo automaticamente a la 1:00 pm.\n\n"
    cuerpo += "-- Agente Scrap\n"
    cuerpo += "   Automatizacion | Siempre puntual, a veces sin archivos"

    msg.attach(MIMEText(cuerpo, "plain"))

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
        server.login(EMAIL, PASSWORD)
        server.sendmail(EMAIL, DESTINATARIO, msg.as_string())

    log("Aviso de no encontrado enviado a " + DESTINATARIO)

# ── Enviar aviso de error ──────────────────────
def enviar_error(error):
    msg            = MIMEMultipart()
    msg["From"]    = EMAIL
    msg["To"]      = DESTINATARIO
    msg["Subject"] = "Scrap -- algo salio mal hoy"

    cuerpo = "Hola! \n\n"
    cuerpo += "Intente procesar el archivo de hoy pero me encontre con un problema.\n\n"
    cuerpo += "El error fue:\n"
    cuerpo += "-" * 40 + "\n"
    cuerpo += str(error) + "\n"
    cuerpo += "-" * 40 + "\n\n"
    cuerpo += "Voy a intentarlo de nuevo manana a la 1:00 pm.\n\n"
    cuerpo += "-- Agente Scrap\n"
    cuerpo += "   Automatizacion | Haciendo mi mejor esfuerzo"

    msg.attach(MIMEText(cuerpo, "plain"))

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
        server.login(EMAIL, PASSWORD)
        server.sendmail(EMAIL, DESTINATARIO, msg.as_string())

    log("Correo de error enviado a " + DESTINATARIO)

# ── Tarea principal ────────────────────────────
def tarea():
    log("=" * 50)
    log("Iniciando tarea")

    try:
        ruta, dia, mes, anio = obtener_ruta()

        if not os.path.exists(ruta):
            log("Archivo no encontrado: " + ruta)
            enviar_aviso(ruta, dia, mes, anio)
            return

        filas = procesar_excel(ruta)
        enviar_correo_exito(dia, mes, anio, filas)
        log("Tarea completada sin errores")

    except Exception as e:
        log("ERROR: " + str(e))
        try:
            enviar_error(str(e))
        except:
            log("Tampoco se pudo enviar el correo de error")

    log("=" * 50)

# ── Prueba manual ──────────────────────────────
tarea()

# ── Programar horario ──────────────────────────
schedule.every().day.at("13:00").do(tarea)

log("Agente corriendo... proxima ejecucion: " + str(schedule.next_run()))

while True:
    schedule.run_pending()
    time.sleep(30)