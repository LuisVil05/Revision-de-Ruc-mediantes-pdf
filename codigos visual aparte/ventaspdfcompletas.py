import os
import re
import openpyxl
from collections import Counter
from pypdf import PdfReader
import fechas

#EJECUTAR PRIMERO (1)

# --- CONFIGURACIÓN ---
CARPETA_PDFS = fechas.CARPETA_PDFS_VENTAS
RUTA_EXCEL = fechas.RUTA_EXCEL_GENERAL

def limpiar_y_normalizar(valor):
    s = re.sub(r'[^0-9]', '', str(valor))
    return s.zfill(15)

def generar_nombre_formateado(num_15):
    if len(num_15) == 15:
        emision = num_15[3:6]
        secuencia = str(int(num_15[6:]))
        return f"{emision}-{secuencia}.pdf"
    return None

def es_formato_factura(valor_str):
    val = valor_str.strip()
    if "/" in val: return False
    if re.search(r'\d{3}-\d{3}-\d{7,9}', val): return True

    val_num = re.sub(r'[^0-9]', '', val)
    if len(val_num) == 13 or val_num.startswith("130755"): return False
    if len(val_num) == 15: return True
    return False

def auditar_y_renombrar_ventas():
    print("📖 Cargando archivo Excel...")
    if not os.path.exists(RUTA_EXCEL):
        print(f"❌ No se encontró el archivo Excel en: {RUTA_EXCEL}")
        return

    wb = openpyxl.load_workbook(RUTA_EXCEL)
    hoja = wb.active

    print(f"📊 Analizando hoja '{hoja.title}' ({hoja.max_row} filas)...")

    col_factura = 4 # Columna D
    letra_col = openpyxl.utils.get_column_letter(col_factura)

    # 1. CARGAR MAPA DEL EXCEL
    mapa_renombrado = {}
    esperadas = set()

    for i in range(1, hoja.max_row + 1):
        val = str(hoja.cell(row=i, column=col_factura).value or "")
        if es_formato_factura(val):
            num_limpio = limpiar_y_normalizar(val)
            nombre_nuevo = generar_nombre_formateado(num_limpio)
            if nombre_nuevo:
                mapa_renombrado[num_limpio] = nombre_nuevo
                esperadas.add(num_limpio)

    print(f"📋 Total de facturas en Excel a procesar: {len(mapa_renombrado)}")

    # 2. AUDITORÍA DE ARCHIVOS REPETIDOS O DUPLICADOS EN LA CARPETA
    print("\n🔍 Verificando si existen nombres duplicados o repetidos...")
    archivos_carpeta = [arch for arch in os.listdir(CARPETA_PDFS) if arch.endswith(".pdf")]
    
    conteo_nombres = Counter(archivos_carpeta)
    duplicados_directos = [nombre for nombre, count in conteo_nombres.items() if count > 1]

    if duplicados_directos:
        print("⚠️ ALERTA: Se encontraron nombres de archivo exactos repetidos:")
        for dup in duplicados_directos:
            print(f"   • {dup}")
    else:
        print("✅ No hay nombres de archivo idénticos duplicados.")

    # 3. ESCANEO DE CONTENIDO Y DETECCIÓN DE COINCIDENCIAS MULTIPLES
    renombrados = 0
    ignorados_protegidos = 0
    encontradas_en_pdfs = set()
    mapa_detecciones = {} # Para ver si dos PDFs apuntan al mismo número de factura

    for arch in archivos_carpeta:
        # Si ya tiene el nombre corto estilo '002-8780.pdf', se toma como procesado
        if re.match(r'^\d{3}-\d+\.pdf$', arch):
            ignorados_protegidos += 1
            partes = arch.replace(".pdf", "").split("-")
            if len(partes) == 2:
                num_reconstruido = f"001{partes[0].zfill(3)}{partes[1].zfill(9)}"
                encontradas_en_pdfs.add(num_reconstruido)
                mapa_detecciones.setdefault(num_reconstruido, []).append(arch)
            continue

        ruta_origen = os.path.join(CARPETA_PDFS, arch)

        try:
            reader = PdfReader(ruta_origen)
            texto_raw = "".join([p.extract_text() or "" for p in reader.pages])
            texto_digitos = re.sub(r'[^0-9]', '', texto_raw)

            num_coincidente = None
            for num_15 in esperadas:
                if num_15 in texto_digitos:
                    num_coincidente = num_15
                    encontradas_en_pdfs.add(num_15)
                    mapa_detecciones.setdefault(num_15, []).append(arch)
                    break

            if num_coincidente:
                nombre_ideal = mapa_renombrado[num_coincidente]
                ruta_destino = os.path.join(CARPETA_PDFS, nombre_ideal)
                
                if not os.path.exists(ruta_destino):
                    os.rename(ruta_origen, ruta_destino)
                    print(f"  ✏️ Renombrado: [{arch}]  ->  '{nombre_ideal}'")
                    renombrados += 1

        except Exception:
            continue

    # 4. REPORTE DE REPETIDOS POR CONTENIDO (DOS PDFS QUE APUNTAN A LA MISMA FACTURA)
    duplicados_contenido = {num: pdfs for num, pdfs in mapa_detecciones.items() if len(pdfs) > 1}
    
    if duplicados_contenido:
        print("\n⚠️ DETECCIÓN DE FACTURAS REPETIDAS (Más de un PDF asignado a la misma factura):")
        for num_15, lista_pdfs in duplicados_contenido.items():
            nombre_formato = mapa_renombrado.get(num_15, num_15)
            print(f"   📌 Factura '{nombre_formato}' está vinculada a estos archivos:")
            for pdf_item in lista_pdfs:
                print(f"      - {pdf_item}")

    # 5. REPORTE FINAL
    print("\n" + "=" * 65)
    print("🎉 ¡PROCESO FINALIZADO!")
    print(f"✅ Archivos renombrados exitosamente: {renombrados}")
    print(f"🔒 Archivos intactos y validados: {ignorados_protegidos}")

    faltantes = esperadas - encontradas_en_pdfs
    if faltantes:
        print(f"\n⚠️ Facturas no encontradas en la carpeta ({len(faltantes)}):")
        for f in faltantes:
            print(f"   • {mapa_renombrado[f]} (Limpia: {f})")
    else:
        print("\n🚀 ¡Todos los PDFs concuerdan al 100% con el Excel!")
    print("=" * 65)

if __name__ == "__main__":
    auditar_y_renombrar_ventas()