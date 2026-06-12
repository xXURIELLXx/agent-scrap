import win32com.client
import os
from dotenv import load_dotenv

load_dotenv(r"C:\Agente\.env")

RUTA_ORIGEN  = r"T:\OFFICE\Sandra\Analisis de Scrap 2026\JUNIO 2026\Scrap Analisis 10 de Junio 2026.xlsx"
RUTA_DESTINO = os.getenv("RUTA_DESTINO")
HOJA_ORIGEN  = os.getenv("HOJA_ORIGEN",  "Data")
HOJA_DESTINO = os.getenv("HOJA_DESTINO", "DATOS_CRUDOS")

FILA_INICIO_ORIGEN  = 5
FILA_INICIO_DESTINO = 4
COL_INICIO_ORIGEN   = 2
COL_FIN_ORIGEN      = 34

excel = win32com.client.Dispatch("Excel.Application")
excel.Visible = False
excel.DisplayAlerts = False
excel.AskToUpdateLinks = False

try:
    wb_origen  = excel.Workbooks.Open(RUTA_ORIGEN,  UpdateLinks=0, ReadOnly=True)
    wb_destino = excel.Workbooks.Open(RUTA_DESTINO, UpdateLinks=0, ReadOnly=False, IgnoreReadOnlyRecommended=True)

    excel.ScreenUpdating = False
    excel.Calculation    = -4135

    src = wb_origen.Sheets(HOJA_ORIGEN)
    dst = wb_destino.Sheets(HOJA_DESTINO)

    ultima_fila = src.Cells(src.Rows.Count, 2).End(-4162).Row
    filas       = ultima_fila - FILA_INICIO_ORIGEN + 1
    fila_fin    = FILA_INICIO_DESTINO + filas - 1
    ultima_col  = COL_FIN_ORIGEN - COL_INICIO_ORIGEN + 1
    print("Filas a copiar  : " + str(filas))
    print("Columnas origen : B(" + str(COL_INICIO_ORIGEN) + ") a col " + str(COL_FIN_ORIGEN) + " = " + str(ultima_col) + " cols")

    valores = src.Range(
        src.Cells(FILA_INICIO_ORIGEN, COL_INICIO_ORIGEN),
        src.Cells(ultima_fila,        COL_FIN_ORIGEN)
    ).Value
    print("OK valores leidos desde origen col B")

    dst.Range(
        dst.Cells(FILA_INICIO_DESTINO, 1),
        dst.Cells(fila_fin + 10, ultima_col + 3)
    ).ClearContents()

    dst.Range(
        dst.Cells(FILA_INICIO_DESTINO, 1),
        dst.Cells(fila_fin, ultima_col)
    ).Value = valores
    print("OK valores pegados desde A4")

    dst.Cells(3, 34).Value = "_LP_"
    dst.Cells(3, 35).Value = "ORIGEN_NUM"
    dst.Cells(3, 36).Value = "MVT_NUM"

    # _LP_ basado en col S(19) = Text — termina en "49"
    rango_lp = dst.Range(dst.Cells(FILA_INICIO_DESTINO, 34), dst.Cells(fila_fin, 34))
    rango_lp.FormulaR1C1 = '=IF(RIGHT(TRIM(RC19),2)="49",ROW()-3,"")'
    print("OK _LP_ -> col AH basado en Text(S=col19) termina en 49")

    # ORIGEN_NUM — 49 si LP
    rango_ai = dst.Range(dst.Cells(FILA_INICIO_DESTINO, 35), dst.Cells(fila_fin, 35))
    rango_ai.FormulaR1C1 = '=IF(RIGHT(TRIM(RC19),2)="49",49,"")'
    print("OK ORIGEN_NUM -> col AI = 49 si LP")

    # MVT_NUM — MvT ya ES número 551/552, copiamos directo
    rango_aj = dst.Range(dst.Cells(FILA_INICIO_DESTINO, 36), dst.Cells(fila_fin, 36))
    rango_aj.FormulaR1C1 = '=IF(RC4=551,551,IF(RC4=552,552,""))'
    print("OK MVT_NUM -> col AJ = 551/552 basado en MvT(D=col4) numerico")

    print("Actualizando formulas en RESUMEN y ANALISIS...")
    for hoja_nombre in ["RESUMEN", "ANALISIS"]:
        try:
            hoja    = wb_destino.Sheets(hoja_nombre)
            used    = hoja.UsedRange
            cambios = 0
            for r in range(1, used.Rows.Count + 1):
                for c in range(1, used.Columns.Count + 1):
                    cell    = hoja.Cells(r, c)
                    formula = cell.Formula
                    if formula and formula.startswith("="):
                        nueva = formula
                        # Limpia doble filtro LP — solo necesitamos AI=49
                        nueva = nueva.replace(
                            "(((DATOS_CRUDOS!$AI$4:$AI$5003=49)+ISNUMBER(SEARCH(\"Baja Presion\",DATOS_CRUDOS!$AI$4:$AI$5003)))>0)",
                            "(DATOS_CRUDOS!$AI$4:$AI$5003=49)")
                        # Corrige Reas. — ahora en col Q (17) no P (16)
                        nueva = nueva.replace("$P$4:$P$5003=", "$Q$4:$Q$5003=")
                        if nueva != formula:
                            cell.Formula = nueva
                            cambios += 1
            print("OK " + hoja_nombre + " -- " + str(cambios) + " formulas actualizadas")
        except Exception as ex:
            print("SKIP " + hoja_nombre + ": " + str(ex))

    excel.Calculation = -4105
    wb_destino.Application.Calculate()
    print("OK recalculado")

    excel.ScreenUpdating = True
    wb_destino.Save()
    print("OK guardado")

    wb_origen.Close(False)
    wb_destino.Close(False)
    print("OK flujo completo exitoso!")

except Exception as e:
    print("ERROR: " + str(e))
    excel.ScreenUpdating = True
    excel.Calculation    = -4105

finally:
    excel.Quit()