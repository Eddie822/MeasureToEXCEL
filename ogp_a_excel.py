import os
import re
import sys
import tkinter as tk
from tkinter import filedialog, messagebox
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

# Traducción opcional de nombres recortados de MeasureMind 3D a español.
# Cualquier parámetro nuevo que NO esté aquí se agregará automáticamente con su nombre original.
RENOMBRAR_COLUMNAS = {
    "Diameter": "Diámetro",
    "3D Circulari": "Circularidad",
    "3D Circularity": "Circularidad",
    "Circularity": "Circularidad",
    "X Location": "Posición X",
    "Y Location": "Posición Y",
    "Z Location": "Posición Z",
    "Radius": "Radio",
    "Distance": "Distancia",
    "True Positio": "Posición Real",
    "Flatness": "Planicidad",
    "Straightness": "Rectitud",
    "Width": "Ancho",
}

REGEX_STEP = re.compile(r"^\s*Step\b", re.IGNORECASE)
REGEX_NUMERO = re.compile(r"([+-]?\d+(?:\.\d+)?)")
REGEX_FEATURE_UNIT = re.compile(
    r"^([A-Za-z0-9][A-Za-z0-9 /\-\.]{0,13}?)\s+(in|mm|deg|rad)\b",
    re.IGNORECASE,
)


def extraer_valor_actual(linea: str, fin_match: int):
    # Extrae el valor de la columna Actual (posiciones fijas 27..42 o respaldo).
    if len(linea) >= 28:
        zona_actual = linea[27:42]
        m = REGEX_NUMERO.search(zona_actual)
        if m:
            return float(m.group(1))

    # Respaldo por si cambia el espaciado
    resto = linea[fin_match:]
    m = REGEX_NUMERO.search(resto)
    if m:
        return float(m.group(1))
    return None


def parsear_archivo_ogp(ruta_txt: str):
    # Lee el .txt de MeasureMind 3D y regresa (lista_parametros, lista_piezas).
    piezas = []
    parametros_orden = []
    pieza_actual = None

    with open(ruta_txt, "r", encoding="latin-1", errors="ignore") as f:
        for linea in f:
            linea_limpia = linea.rstrip("\r\n")

            # Ignorar encabezados y separadores
            if (
                not linea_limpia.strip()
                or linea_limpia.startswith("===")
                or linea_limpia.startswith("---")
                or "Machine Serial Number" in linea_limpia
                or linea_limpia.lstrip().startswith("Feature")
            ):
                continue

            # Detectar inicio de un Step (una nueva pieza)
            if REGEX_STEP.match(linea_limpia):
                if pieza_actual is not None and len(pieza_actual) > 0:
                    piezas.append(pieza_actual)
                pieza_actual = {}
                continue

            if pieza_actual is None:
                continue

            # Detectar parámetro + unidad (ej. "Diameter      in            +01.328038")
            m = REGEX_FEATURE_UNIT.match(linea_limpia)
            if m:
                nombre_raw = m.group(1).strip()
                valor = extraer_valor_actual(linea_limpia, m.end())
            else:
                # Respaldo para parámetros sin unidad (toma los primeros 13 caracteres como nombre)
                nombre_raw = linea_limpia[:13].strip()
                valor = extraer_valor_actual(linea_limpia, 13) if nombre_raw else None

            if nombre_raw and valor is not None:
                nombre_col = RENOMBRAR_COLUMNAS.get(nombre_raw, nombre_raw)
                if nombre_col not in parametros_orden:
                    parametros_orden.append(nombre_col)
                pieza_actual[nombre_col] = valor

    # Guardar la última pieza
    if pieza_actual is not None and len(pieza_actual) > 0:
        piezas.append(pieza_actual)

    return parametros_orden, piezas


def generar_excel(ruta_txt: str) -> str:
    parametros, piezas = parsear_archivo_ogp(ruta_txt)
    if not piezas:
        raise ValueError("No se encontraron mediciones (Step) en el archivo seleccionado.")

    ruta_xlsx = os.path.splitext(ruta_txt)[0] + ".xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = "Mediciones"

    # Encabezados: Pieza + parámetros detectados dinámicamente
    encabezados = ["Pieza"] + parametros
    ws.append(encabezados)

    # Estilo de encabezados
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    for col_idx in range(1, len(encabezados) + 1):
        celda = ws.cell(row=1, column=col_idx)
        celda.fill = header_fill
        celda.font = header_font
        celda.alignment = Alignment(horizontal="center")

    # Escribir cada pieza (1, 2, 3, ...)
    for idx, datos_pieza in enumerate(piezas, start=1):
        fila = [idx] + [datos_pieza.get(param, None) for param in parametros]
        ws.append(fila)

        # Formato numérico de 6 decimales para las mediciones
        for col_idx in range(2, len(encabezados) + 1):
            celda = ws.cell(row=idx + 1, column=col_idx)
            if celda.value is not None:
                celda.number_format = "0.000000"

    # Ajustar ancho de columnas automáticamente
    for col in ws.columns:
        col_letter = col[0].column_letter
        max_len = max(len(str(c.value)) if c.value is not None else 0 for c in col)
        ws.column_dimensions[col_letter].width = max(max_len + 4, 14)

    wb.save(ruta_xlsx)
    return ruta_xlsx


def main():
    # Permite arrastrar archivos .txt encima del .exe o pasarlos por parámetro
    archivos = sys.argv[1:]

    root = tk.Tk()
    root.withdraw()

    if not archivos:
        archivos = filedialog.askopenfilenames(
            title="Selecciona el archivo .txt de MeasureMind 3D",
            filetypes=[("Archivos de texto", "*.txt"), ("Todos los archivos", "*.*")],
        )

    if not archivos:
        return

    generados = []
    errores = []

    for ruta in archivos:
        try:
            salida = generar_excel(ruta)
            generados.append(os.path.basename(salida))
        except Exception as e:
            errores.append(f"{os.path.basename(ruta)}: {e}")

    if generados and not errores:
        messagebox.showinfo(
            "Conversión completada",
            "Excel generado correctamente:\n\n" + "\n".join(generados),
        )
    elif generados and errores:
        messagebox.showwarning(
            "Completado con avisos",
            "Generados:\n" + "\n".join(generados) + "\n\nErrores:\n" + "\n".join(errores),
        )
    else:
        messagebox.showerror("Error", "\n".join(errores))


if __name__ == "__main__":
    main()