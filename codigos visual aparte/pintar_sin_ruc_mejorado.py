import os
import re
import openpyxl
from pypdf import PdfReader
from openpyxl.styles import Font
import fechas

#EJECUTAR SEGUNDO (2)

# --- CONFIGURACIÓN ---
CARPETA_PDFS = fechas.CARPETA_PDFS_COMPRAS
RUTA_EXCEL = fechas.RUTA_EXCEL_GENERAL
MI_CI = "1307558187"
MI_RUC = "1307558187001"
COLOR_ROJO = Font(color="FF0000", bold=True)

def limpiar_y_normalizar(valor):
    s = re.sub(r'[^0-9]', '', str(valor))
    return s.zfill(15)

def procesar():
    print("📖 Cargando archivo de compras...")
    wb = openpyxl.load_workbook(RUTA_EXCEL)
    hoja = wb["compras"]
    
    print(f"📊 Analizando hoja 'compras' ({hoja.max_row} filas)...")
    
    # -------------------------------------------------------------
    # 1. DETECTAR COLUMNAS DE RUC Y FACTURA AUTOMÁTICAMENTE
    # -------------------------------------------------------------
    col_ruc = None
    col_factura = None

    # Recorremos las primeras filas para identificar los patrones
    for fila_check in range(1, min(10, hoja.max_row + 1)):
        for col in range(1, hoja.max_column + 1):
            val = str(hoja.cell(row=fila_check, column=col).value or "")
            
            # Identificar columna RUC (13 dígitos)
            val_num = re.sub(r'[^0-9]', '', val)
            if len(val_num) == 13 and not col_ruc:
                col_ruc = col
            
            # Identificar columna Factura con guiones (ej. 004-001-000021680)
            if re.search(r'\d{3}-\d{3}-\d{9}', val) and not col_factura:
                col_factura = col

    # Respaldo por si no se detectan por patrón en las primeras filas
    if not col_ruc: col_ruc = 2       # Columna B por defecto
    if not col_factura: col_factura = 3 # Columna C por defecto

    print(f"📌 Columna de RUC detectada: {openpyxl.utils.get_column_letter(col_ruc)} (Columna {col_ruc})")
    print(f"📌 Columna de Facturas detectada: {openpyxl.utils.get_column_letter(col_factura)} (Columna {col_factura})")

    # -------------------------------------------------------------
    # 2. CREAR NUEVAS COLUMNAS AL FINAL (SIN BORRAR NADA)
    # -------------------------------------------------------------
    col_limpia = hoja.max_column + 1
    col_tipo = col_limpia + 1

    hoja.cell(row=1, column=col_limpia).value = "Factura_Limpia"
    hoja.cell(row=1, column=col_tipo).value = "Tipo_Doc"

    print(f"➕ Columna 'Factura_Limpia' generada en: Columna {openpyxl.utils.get_column_letter(col_limpia)}")
    print(f"➕ Columna 'Tipo_Doc' generada en: Columna {openpyxl.utils.get_column_letter(col_tipo)}")

    mapa = {}
    for i in range(1, hoja.max_row + 1):
        val_fac = hoja.cell(row=i, column=col_factura).value
        if val_fac:
            fac_limpia = limpiar_y_normalizar(val_fac)
            
            # Escribir el número limpio y el tipo por defecto (RUC)
            hoja.cell(row=i, column=col_limpia).value = fac_limpia
            hoja.cell(row=i, column=col_tipo).value = "RUC"
            
            # Mapear para la búsqueda en PDFs
            mapa[fac_limpia] = i

    # -------------------------------------------------------------
    # 3. PROCESAMIENTO NORMAL DE PDFs, PINTADO Y MARCADO
    # -------------------------------------------------------------
    marcados = 0
    for arch in os.listdir(CARPETA_PDFS):
        if not arch.endswith(".pdf"): continue
        
        try:
            reader = PdfReader(os.path.join(CARPETA_PDFS, arch))
            texto = "".join([p.extract_text() or "" for p in reader.pages])
            
            if MI_CI in texto and MI_RUC not in texto:
                patrones = re.findall(r'\d{3}[-\s.]*\d{3}[-\s.]*\d{9}', texto)
                
                for m in patrones:
                    num_limpio = limpiar_y_normalizar(m)
                    
                    if num_limpio in mapa:
                        fila = mapa[num_limpio]
                        
                        # Aplicar estilo en rojo a todas las columnas originales
                        for col in range(1, col_limpia):
                            hoja.cell(row=fila, column=col).font = COLOR_ROJO
                        
                        # Cambiar el tipo de documento a CEDULA
                        hoja.cell(row=fila, column=col_tipo).value = "CEDULA"
                        
                        print(f"   🔴 Fila {str(fila).rjust(3)} [{arch}]: Cédula detectada ({MI_CI}) -> Cambiando fuente a ROJO y Tipo_Doc a CEDULA")
                        
                        marcados += 1
                        del mapa[num_limpio] 
                        break 
        except: continue

    wb.save(RUTA_EXCEL)
    print(f"\n🎉 ¡Proceso completado! Se agregaron las columnas al final y se marcaron {marcados} filas con cédula en rojo.")

if __name__ == "__main__":
    procesar()