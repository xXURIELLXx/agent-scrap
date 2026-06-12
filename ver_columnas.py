import win32com.client
import os
from dotenv import load_dotenv

load_dotenv(r"C:\Agente\.env")
RUTA_DESTINO = os.getenv("RUTA_DESTINO")

excel = win32com.client.Dispatch("Excel.Application")
excel.Visible = False
excel.DisplayAlerts = False
excel.AskToUpdateLinks = False

try:
    wb = excel.Workbooks.Open(RUTA_DESTINO, UpdateLinks=0, ReadOnly=True)
    dc = wb.Sheets("DATOS_CRUDOS")

    print("=== Col 4 (MvT) primeras 5 filas ===")
    for r in range(4, 9):
        d  = dc.Cells(r, 4).Value
        aj = dc.Cells(r, 36).Value
        print("  Fila " + str(r) + " -> D(MvT):[" + str(type(d).__name__) + "] '" + str(d) + "' | AJ(MVT_NUM):" + str(aj))

    print("")
    print("=== Formula en AH4 (_LP_) ===")
    print("  " + str(dc.Cells(4, 34).Formula))
    print("=== Formula en AI4 (ORIGEN_NUM) ===")
    print("  " + str(dc.Cells(4, 35).Formula))
    print("=== Formula en AJ4 (MVT_NUM) ===")
    print("  " + str(dc.Cells(4, 36).Formula))

    print("")
    print("=== Formulas RESUMEN R4 a R9 ===")
    res = wb.Sheets("RESUMEN")
    for r in range(4, 10):
        f = res.Cells(r, 2).Formula
        print("  R" + str(r) + ": " + str(f[:150]))

    wb.Close(False)

except Exception as e:
    print("ERROR: " + str(e))

finally:
    excel.Quit()