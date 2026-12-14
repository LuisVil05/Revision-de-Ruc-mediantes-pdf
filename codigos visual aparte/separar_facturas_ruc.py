import os
import re
import shutil
import openpyxl
from pypdf import PdfReader
import fechas

# EJECUTAR TERCERO (3)

# --- CONFIGURACIÓN ---
CARPETA_PDFS = fechas.CARPETA_PDFS_COMPRAS
RUTA_EXCEL = fechas.RUTA_EXCEL_GENERAL
CARPETA_DESTINO = fechas.CARPETA_DESTINO_RUC

def limpiar_y_normalizar(valor):
    s = re.sub(r'[^0-9]', '', str(valor))
    return s.zfill(15)

def organizar_compras_ruc():
    print("📖 Cargando archivo Excel...")
    wb = openpyxl.load_workbook(RUTA_EXCEL)
    
    # Selección segura de hoja
    hoja = None
    for name in wb.sheetnames:
        if "compra" in name.lower():
            hoja = wb[name]
            break
    if not hoja:
        hoja = wb.active

    if not os.path.exists(CARPETA_DESTINO):
        os.makedirs(CARPETA_DESTINO)
        print(f"📁 Carpeta creada: '{CARPETA_DESTINO}'")

    # 1. DETECCIÓN AUTOMÁTICA DE COLUMNAS DE CONTROL
    col_tipo = None
    col_limpia = None

    for c in range(1, hoja.max_column + 1):
        val_hdr = str(hoja.cell(row=1, column=c).value or "").lower()
        if "tipo" in val_hdr or "doc" in val_hdr:
            col_tipo = c
        elif "limpia" in val_hdr or "factura_limpia" in val_hdr:
            col_limpia = c

    if not col_tipo: col_tipo = hoja.max_column
    if not col_limpia: col_limpia = col_tipo - 1

    print(f"📌 Columna Factura Limpia: {openpyxl.utils.get_column_letter(col_limpia)}")
    print(f"📌 Columna Tipo Doc: {openpyxl.utils.get_column_letter(col_tipo)}")

    # 2. GUARDAR FACTURAS MARCADAS COMO RUC (Solo necesitamos el número limpio)
    facturas_ruc = set()
    filas_cedula = 0

    for i in range(1, hoja.max_row + 1):
        tipo_val = str(hoja.cell(row=i, column=col_tipo).value or "").upper()

        if "CEDULA" in tipo_val:
            filas_cedula += 1
            continue

        fac_val = hoja.cell(row=i, column=col_limpia).value
        if fac_val:
            num_limpio = limpiar_y_normalizar(fac_val)
            if len(num_limpio) == 15:
                facturas_ruc.add(num_limpio)

    print(f"🔴 Filas omitidas por ser CÉDULA: {filas_cedula}")
    print(f"📊 Facturas con RUC a buscar en PDFs: {len(facturas_ruc)}")

    # 3. ESCANEAR PDFs Y COPIAR CONSERVANDO SU NOMBRE ORIGINAL
    copiados = 0
    
    for arch in os.listdir(CARPETA_PDFS):
        if not arch.endswith(".pdf"): continue

        ruta_pdf_origen = os.path.join(CARPETA_PDFS, arch)
        
        try:
            reader = PdfReader(ruta_pdf_origen)
            texto_raw = "".join([p.extract_text() or "" for p in reader.pages])
            texto_digitos = re.sub(r'[^0-9]', '', texto_raw)

            encontrado_clave = None

            # 1. Búsqueda directa por los 15 dígitos normalizados
            for num_15 in facturas_ruc:
                if num_15 in texto_digitos:
                    encontrado_clave = num_15
                    break

            # 2. Búsqueda por la secuencia final del número de factura (últimos 9 dígitos)
            if not encontrado_clave:
                for num_15 in facturas_ruc:
                    secuencia = num_15[-9:]
                    if secuencia in texto_digitos and len(secuencia) >= 6:
                        encontrado_clave = num_15
                        break

            # Si encontramos coincidencia, copiamos el archivo con su nombre original
            if encontrado_clave:
                nombre_base, extension = os.path.splitext(arch)
                nuevo_nombre = arch
                ruta_pdf_destino = os.path.join(CARPETA_DESTINO, nuevo_nombre)

                # Protección por si dos archivos distintos tienen exactamente el mismo nombre
                contador = 1
                while os.path.exists(ruta_pdf_destino):
                    nuevo_nombre = f"{nombre_base}_{contador}{extension}"
                    ruta_pdf_destino = os.path.join(CARPETA_DESTINO, nuevo_nombre)
                    contador += 1

                shutil.copy2(ruta_pdf_origen, ruta_pdf_destino)
                print(f"  🔵 Copiado: '{nuevo_nombre}'")
                copiados += 1
                facturas_ruc.remove(encontrado_clave)

        except Exception:
            continue

    print(f"\n🎉 ¡Proceso finalizado! Se copiaron {copiados} PDFs a '{CARPETA_DESTINO}'.")
    if facturas_ruc:
        print(f"⚠️ Quedaron {len(facturas_ruc)} facturas no encontradas en la carpeta de origen.")

if __name__ == "__main__":
    organizar_compras_ruc()