from __future__ import annotations

from copy import copy
from html import escape
from io import BytesIO
import logging
from pathlib import Path
import re
from urllib.parse import quote

import openpyxl
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.styles import Alignment
import qrcode


logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger("GeneradorQR_GitHubPages")

# Configuración de tu repositorio y GitHub Pages
USUARIO_GITHUB = "253111919-web"
NOMBRE_REPO = "qr-documentos-itzel"
SUBCARPETA_DOCS = "docs"

URL_BASE_GITHUB_PAGES = f"https://{USUARIO_GITHUB}.github.io/{NOMBRE_REPO}/{SUBCARPETA_DOCS}/"

# Dimensiones de la imagen QR y celdas en Excel
TAMANO_QR_PX = 110
ALTO_FILA_PT = 92.0
ANCHO_COLUMNA_QR = 18.0


def limpiar_texto(valor: object) -> str:
    """Limpia espacios sobrantes, saltos de línea y valores vacíos o 'nan'."""
    if valor is None:
        return ""
    texto = str(valor).strip()
    if texto.lower() == "nan":
        return ""
    return re.sub(r"\s+", " ", texto)


def sanitizar_identificador(texto: str) -> str:
    """Genera un identificador seguro para nombres de archivo y URLs."""
    limpio = re.sub(r"[^A-Za-z0-9_-]+", "_", texto).strip("_")
    return limpio or "registro"


def construir_texto_registro(nss: str, nombre_completo: str, curp: str) -> str:
    """Devuelve la cadena exacta requerida para cada registro."""
    return (
        f"||Número de Seguridad Social: {nss} | "
        f"Nombre: {nombre_completo} |CURP: {curp}||"
    )


def crear_documento_html(
    carpeta_docs: Path,
    nombre_archivo: str,
    contenido_texto: str,
) -> Path:
    """Crea un archivo HTML limpio para que abra directo en el navegador del celular."""
    ruta_doc = carpeta_docs / nombre_archivo
    html = f"""<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Registro</title>
  <style>
    body {{
      font-family: Arial, Helvetica, sans-serif;
      background: #f5f6f8;
      color: #111827;
      margin: 0;
      padding: 24px;
    }}
    .card {{
      max-width: 680px;
      margin: 0 auto;
      background: #ffffff;
      border-radius: 10px;
      padding: 24px;
      box-shadow: 0 2px 10px rgba(0, 0, 0, 0.08);
      word-break: break-word;
      font-size: 16px;
      line-height: 1.5;
    }}
  </style>
</head>
<body>
  <div class="card">{escape(contenido_texto)}</div>
</body>
</html>
"""
    ruta_doc.write_text(html, encoding="utf-8")
    return ruta_doc


def construir_url_documento(url_base: str, nombre_archivo: str) -> str:
    """Construye la URL pública en GitHub Pages para el documento."""
    base_limpia = url_base.rstrip("/") + "/"
    return f"{base_limpia}{quote(nombre_archivo)}"


def crear_qr_url_en_memoria(url: str, tamano_px: int = TAMANO_QR_PX) -> ExcelImage:
    """Genera un QR que apunta a la URL del documento y lo devuelve para openpyxl."""
    qr = qrcode.QRCode(
        version=None,
        error_correction=qrcode.constants.ERROR_CORRECT_M,
        box_size=6,
        border=2,
    )
    qr.add_data(url)
    qr.make(fit=True)

    img_pil = qr.make_image(fill_color="black", back_color="white").convert("RGB")
    img_pil = img_pil.resize((tamano_px, tamano_px))

    buffer = BytesIO()
    img_pil.save(buffer, format="PNG")
    buffer.seek(0)

    img_excel = ExcelImage(buffer)
    img_excel.width = tamano_px
    img_excel.height = tamano_px
    return img_excel


def copiar_estilo_celda(origen, destino) -> None:
    """Copia fuente, relleno, bordes y alineación de una celda a otra."""
    if origen.has_style:
        destino.font = copy(origen.font)
        destino.fill = copy(origen.fill)
        destino.border = copy(origen.border)
        destino.alignment = copy(origen.alignment)


def procesar_excel_para_github_pages(
    ruta_entrada: Path,
    ruta_salida: Path,
    carpeta_documentos: Path,
    url_base: str,
    nombre_hoja: str = "Hoja1",
) -> None:
    """Genera los documentos HTML en docs/, incrusta QRs con URL y guarda el Excel."""
    if not ruta_entrada.exists():
        raise FileNotFoundError(
            f"No se encontró '{ruta_entrada.name}' en: {ruta_entrada.parent.resolve()}"
        )

    carpeta_documentos.mkdir(parents=True, exist_ok=True)
    logger.info(f"Cargando '{ruta_entrada.name}'...")
    wb = openpyxl.load_workbook(ruta_entrada)

    if nombre_hoja not in wb.sheetnames:
        raise ValueError(
            f"No existe la hoja '{nombre_hoja}'. Hojas disponibles: {wb.sheetnames}"
        )

    ws = wb[nombre_hoja]

    encabezados = {
        limpiar_texto(ws.cell(row=1, column=col).value).upper(): col
        for col in range(1, ws.max_column + 1)
    }

    columnas_obligatorias = ["NOMBRE COMPLETO", "CURP", "NSS"]
    faltantes = [col for col in columnas_obligatorias if col not in encabezados]
    if faltantes:
        raise ValueError(f"Faltan columnas en la fila 1: {faltantes}")

    col_nombre = encabezados["NOMBRE COMPLETO"]
    col_curp = encabezados["CURP"]
    col_nss = encabezados["NSS"]
    col_qr = 7      # Columna G: QR
    col_enlace = 8  # Columna H: ENLACE

    celda_titulo_qr = ws.cell(row=1, column=col_qr, value="QR")
    copiar_estilo_celda(ws.cell(row=1, column=col_nss), celda_titulo_qr)
    ws.column_dimensions["G"].width = ANCHO_COLUMNA_QR

    celda_titulo_enlace = ws.cell(row=1, column=col_enlace, value="ENLACE")
    copiar_estilo_celda(ws.cell(row=1, column=col_nss), celda_titulo_enlace)
    ws.column_dimensions["H"].width = 48.0

    total_filas = ws.max_row
    generados = 0
    omitidos = 0

    for fila in range(2, total_filas + 1):
        nombre = limpiar_texto(ws.cell(row=fila, column=col_nombre).value)
        curp = limpiar_texto(ws.cell(row=fila, column=col_curp).value).upper()
        nss = limpiar_texto(ws.cell(row=fila, column=col_nss).value)

        celda_nss = ws.cell(row=fila, column=col_nss)
        if nss:
            celda_nss.value = nss
            celda_nss.number_format = "@"

        for c in range(1, col_enlace + 1):
            ws.cell(row=fila, column=c).alignment = Alignment(
                vertical="center",
                wrap_text=True,
            )

        if not nss or not nombre or not curp:
            omitidos += 1
            continue

        texto_registro = construir_texto_registro(
            nss=nss,
            nombre_completo=nombre,
            curp=curp,
        )

        # Nombre estable basado en CURP y NSS para que no dependa de cambios de fila en Excel
        clave_unica = sanitizar_identificador(f"{curp}_{nss}")
        nombre_doc = f"{clave_unica}.html"

        crear_documento_html(
            carpeta_docs=carpeta_documentos,
            nombre_archivo=nombre_doc,
            contenido_texto=texto_registro,
        )

        url_doc = construir_url_documento(url_base=url_base, nombre_archivo=nombre_doc)
        ws.cell(row=fila, column=col_enlace, value=url_doc)

        imagen_qr = crear_qr_url_en_memoria(url_doc)
        ws.row_dimensions[fila].height = ALTO_FILA_PT
        ws.add_image(imagen_qr, f"G{fila}")
        generados += 1

        if generados % 300 == 0 or fila == total_filas:
            logger.info(
                f"Avance: {fila - 1}/{total_filas - 1} filas revisadas | "
                f"Documentos y QRs listos: {generados}"
            )

    logger.info(f"Guardando '{ruta_salida.name}'...")
    wb.save(ruta_salida)

    print("\n================ RESUMEN FINAL ================")
    print(f"Filas revisadas en Hoja1   : {total_filas - 1}")
    print(f"Documentos HTML generados  : {generados}")
    print(f"QRs insertados en Excel    : {generados}")
    print(f"Filas omitidas (incompletas): {omitidos}")
    print(f"Carpeta de documentos      : {carpeta_documentos.resolve()}")
    print(f"Archivo Excel generado       : {ruta_salida.resolve()}")
    print("==============================================")


if __name__ == "__main__":
    CARPETA_ACTUAL = Path(__file__).resolve().parent
    ARCHIVO_ENTRADA = CARPETA_ACTUAL / "BASE DE DATOS.xlsx"
    ARCHIVO_SALIDA = CARPETA_ACTUAL / "BASE_DE_DATOS_CON_QR.xlsx"
    CARPETA_DOCUMENTOS = CARPETA_ACTUAL / SUBCARPETA_DOCS

    procesar_excel_para_github_pages(
        ruta_entrada=ARCHIVO_ENTRADA,
        ruta_salida=ARCHIVO_SALIDA,
        carpeta_documentos=CARPETA_DOCUMENTOS,
        url_base=URL_BASE_GITHUB_PAGES,
        nombre_hoja="Hoja1",
    )