import os
import openpyxl
from pypdf import PdfReader
from openpyxl.styles import PatternFill
import fechas

#EJECUTAR QUINTO (5)

# --- CONFIGURACIÓN DE RUTAS ---
CARPETA_PDFS = fechas.CARPETA_PDFS_VENTAS
RUTA_EXCEL = fechas.RUTA_EXCEL_VENTAS

# Configuración de Columnas
COLUMNA_FACTURA = 5  # Columna E (FACTURA)
COL_INICIO_PINTADO = 2  # Columna B (Fecha)
COL_FIN_PINTADO = 8     # Columna H (TOTAL)

# Colores de relleno pastel (Formato HEX ARGB)
COLOR_CREDITO = "FFFFE0"  # Amarillo claro
COLOR_DEBITO = "FFE4B5"   # Naranja claro

fill_credito = PatternFill(start_color=COLOR_CREDITO, end_color=COLOR_CREDITO, fill_type="solid")
fill_debito = PatternFill(start_color=COLOR_DEBITO, end_color=COLOR_DEBITO, fill_type="solid")


def obtener_forma_pago(ruta_pdf):
    """
    Abre un PDF, extrae su texto y busca si corresponde a Crédito o Débito.
    """
    try:
        reader = PdfReader(ruta_pdf)
        texto_completo = ""
        for pagina in reader.pages:
            texto_completo += pagina.extract_text() or ""
            
        texto_clean = texto_completo.upper()
        
        if "TARJETA DE CREDITO" in texto_clean or "TARJETA DE CRÉDITO" in texto_clean:
            return "CREDITO"
        elif "TARJETA DE DEBITO" in texto_clean or "TARJETA DE DÉBITO" in texto_clean:
            return "DEBITO"
            
    except Exception as e:
        print(f"⚠️ No se pudo leer el PDF {os.path.basename(ruta_pdf)}: {e}")
        
    return None


def buscar_pdf_por_id(id_factura, lista_archivos):
    """
    Busca de manera inteligente un archivo PDF que coincida con el ID de factura del Excel.
    """
    id_str = str(id_factura).strip()
    
    # Intento 1: Coincidencia directa
    for archivo in lista_archivos:
        nombre_sin_ext, ext = os.path.splitext(archivo)
        if ext.lower() != ".pdf":
            continue
            
        if id_str in nombre_sin_ext or nombre_sin_ext in id_str:
            return archivo
            
    # Intento 2: Coincidencia por partes (descartando ceros a la izquierda)
    partes_excel = [p.lstrip('0') for p in id_str.split('-') if p]
    
    if partes_excel:
        for archivo in lista_archivos:
            nombre_sin_ext, ext = os.path.splitext(archivo)
            if ext.lower() != ".pdf":
                continue
                
            partes_pdf = [p.lstrip('0') for p in nombre_sin_ext.split('-') if p]
            
            # Comparamos el número de factura final
            if partes_pdf and partes_excel[-1] == partes_pdf[-1]:
                return archivo
                
    return None


def iniciar_procesamiento():
    # 1. Validar que las rutas existan
    if not os.path.exists(RUTA_EXCEL):
        print(f"❌ Error: No se encontró el archivo Excel en {RUTA_EXCEL}")
        return
    if not os.path.exists(CARPETA_PDFS):
        print(f"❌ Error: No se encontró la carpeta de PDFs en {CARPETA_PDFS}")
        return

    # 2. Leer los nombres de todos los archivos PDF de la carpeta
    archivos_en_carpeta = os.listdir(CARPETA_PDFS)
    
    # 3. Cargar el Excel
    print("📖 Cargando archivo de Excel...")
    try:
        wb = openpyxl.load_workbook(RUTA_EXCEL)
    except PermissionError:
        print(f"\n❌ ERROR DE ACCESO: El archivo '{os.path.basename(RUTA_EXCEL)}' está abierto en Excel.")
        print("Por favor, cierra Excel e intenta correr el script nuevamente.")
        return
    
    cambios_totales = 0
    facturas_faltantes_globales = []
    
    # Procesar cada pestaña que tenga el Excel (ej: '002' y '003')
    for nombre_hoja in wb.sheetnames:
        hoja = wb[nombre_hoja]
        print(f"\n📊 Analizando pestaña: '{nombre_hoja}' ({hoja.max_row} filas)...")
        
        cambios_pestaña = 0
        
        # Empezamos desde la fila 2 para saltar la cabecera (Fila 1)
        for fila_idx in range(2, hoja.max_row + 1):
            id_factura = hoja.cell(row=fila_idx, column=COLUMNA_FACTURA).value
            
            # Si la celda de la factura está vacía, saltamos la fila
            if id_factura is None:
                continue
                
            # Buscar el archivo PDF correspondiente
            pdf_encontrado = buscar_pdf_por_id(id_factura, archivos_en_carpeta)
            
            if not pdf_encontrado:
                facturas_faltantes_globales.append(f"Pestaña '{nombre_hoja}' - Fila {fila_idx}: Factura '{id_factura}'")
                continue
                
            ruta_completa_pdf = os.path.join(CARPETA_PDFS, pdf_encontrado)
            
            # Analizar el PDF
            forma_pago = obtener_forma_pago(ruta_completa_pdf)
            
            # Pintar la fila según corresponda (Solo de la Columna B a la H)
            if forma_pago == "CREDITO":
                print(f"   💳 Fila {fila_idx} [{pdf_encontrado}]: CRÉDITO -> Pintando Amarillo (B-H)")
                for col_idx in range(COL_INICIO_PINTADO, COL_FIN_PINTADO + 1):
                    hoja.cell(row=fila_idx, column=col_idx).fill = fill_credito
                cambios_pestaña += 1
                
            elif forma_pago == "DEBITO":
                print(f"   🏦 Fila {fila_idx} [{pdf_encontrado}]: DÉBITO -> Pintando Naranja (B-H)")
                for col_idx in range(COL_INICIO_PINTADO, COL_FIN_PINTADO + 1):
                    hoja.cell(row=fila_idx, column=col_idx).fill = fill_debito
                cambios_pestaña += 1
                
        cambios_totales += cambios_pestaña

    # Guardar los cambios si hubo alguno
    if cambios_totales > 0:
        try:
            wb.save(RUTA_EXCEL)
            print(f"\n🎉 ¡Proceso terminado con éxito! Se guardaron y pintaron {cambios_totales} filas en total.")
        except PermissionError:
            print(f"\n❌ ERROR AL GUARDAR: No se pudieron aplicar los cambios porque '{os.path.basename(RUTA_EXCEL)}' se abrió durante la ejecución.")
            print("Por favor, asegúrate de tener cerrado el archivo Excel y vuelve a correr el script.")
            return
    else:
        print("\nℹ️ Se terminó el análisis, pero no se encontraron coincidencias para pintar.")

    # --- REPORTE DE ALERTAS (FACTURAS FALTANTES) ---
    print("\n" + "="*60)
    if facturas_faltantes_globales:
        print(f"⚠️ ¡ATENCIÓN! No se encontraron PDFs para {len(facturas_faltantes_globales)} facturas del Excel:")
        for faltante in facturas_faltantes_globales:
            print(f"   ❌ {faltante}")
        print("\nRecomiendo que descargues estos archivos pendientes y los guardes en 'VENTAS'.")
    else:
        print("☀️ ¡Excelente! Tienes todos los PDFs correspondientes a las filas analizadas.")
    print("="*60)


if __name__ == "__main__":
    iniciar_procesamiento()