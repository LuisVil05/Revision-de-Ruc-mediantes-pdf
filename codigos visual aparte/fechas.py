import datetime
import locale

#NO EJECUTAR

try:
    locale.setlocale(locale.LC_TIME, "es_ES.UTF-8")
except Exception:
    locale.setlocale(locale.LC_TIME, "es_ES")

hoy = datetime.date.today()
primer_dia_mes_actual = hoy.replace(day=1)
ultimo_dia_mes_pasado = primer_dia_mes_actual - datetime.timedelta(days=1)

MES = ultimo_dia_mes_pasado.strftime("%B").lower()

# RUTAS CENTRALIZADAS
CARPETA_DESCARGAS = r"C:\Users\usuario\Downloads"

CARPETA_PDFS_VENTAS = f"{CARPETA_DESCARGAS}\\ventas"
CARPETA_PDFS_COMPRAS = f"{CARPETA_DESCARGAS}\\compras"

RUTA_EXCEL_VENTAS = f"{CARPETA_DESCARGAS}\\{MES}.xlsx"
RUTA_EXCEL_GENERAL = f"{CARPETA_DESCARGAS}\\Rpt_Ventas-Compras.xlsx"

CARPETA_DESTINO_RUC = f"{CARPETA_DESCARGAS}\\compras con ruc {MES}"
CARPETA_DESTINO_CEDULA = f"{CARPETA_DESCARGAS}\\compras con cedula {MES}"