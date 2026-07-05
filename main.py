from __future__ import annotations

import logging
import re
import shutil
import sys
import unicodedata
from importlib import import_module
from dataclasses import dataclass
from pathlib import Path


BASE_DIR = Path(__file__).resolve().parent
ENTRADA_DIR = BASE_DIR / "ENTRADA"
SALIDA_DIR = BASE_DIR / "SALIDA"
REPORTE_PATH = SALIDA_DIR / "reporte_paso1.xlsx"
LOG_PATH = BASE_DIR / "proceso.log"
TESSERACT_CMD = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

FRASE_FACTURA = "FACTURA ELECTRONICA DE VENTA"
FRASE_DETALLADO = "ANEXO DETALLADO"
FRASES_FURIPS = [
    "FORMULARIO UNICO DE RECLAMACION DE LAS INSTITUCIONES PRESTADORAS",
    "FORMULARIO UNICO DE RECLAMACION",
    "FURIPS",
]
FRASES_MAOS = [
    "MATERIAL DE OSTEOSINTESIS",
    "MATERIAL OSTEOSINTESIS",
    "MAOS",
]
FRASES_FORMULA_MEDICA = [
    "FORMULA MEDICA DE FARMACIA",
    "FORMULA MEDICA FARMACIA",
    "FORMULA MEDICA",
]
ENCABEZADOS_HOJA_GASTOS = [
    "HOJA GASTO",
    "HOJA DE GASTOS",
    "HOJA GASTOS",
]
INDICADORES_FORMULA_MEDICA = [
    "MEDICAMENTO",
    "MEDICAMENTOS",
    "VIA APLICACION",
    "VIA ORAL",
    "SUBCUTANEA",
    "INTRAMUSCULAR",
    "INTRAVENOSA",
    "TABLETA",
    "CAPSULA",
    "AMPOLLA",
    "DIAGNOSTICOS",
]
VIAS_FORMULA_MEDICA = [
    "ORAL",
    "SUBCUTANEA",
    "INTRAMUSCULAR",
    "INTRAVENOSA",
    "TOPICA",
    "OFTALMICA",
    "INHALADA",
    "NASAL",
    "RECTAL",
    "SUBLINGUAL",
]
DOSIS_FORMULA_MEDICA = [
    "MG",
    "MCG",
    "GR",
    "G",
    "ML",
    "UI",
    "AMP",
    "AMPOLLA",
    "TABLETA",
    "CAPSULA",
    "GOTA",
]
ENCABEZADOS_ORDEN_MEDICA = [
    "SOLICITUD FONOAUDIOLOGIA",
    "SOLICITUD PROCEDIMIENTO",
    "SOLICITUD IMAGENOLOGIA",
    "SOLICITUD FISIOTERAPIA",
    "SOLICITUD RADIOLOGIA",
    "SOLICITUD CIRUGIA",
    "SOLICITUD TERAPIA",
    "SOLICITUD DE",
    "SOLICITUD",
]
TIPOS_VALIDOS = {"URGENCIA", "CIRUGIA"}
MAX_PAGINAS_ENCABEZADO = 2
MAX_LINEAS_ORDEN_MEDICA = 40
UMBRAL_CARACTERES_OCR = 100
ROTACIONES_OCR = (0, 90, 180, 270)
IDIOMAS_OCR = ("spa+eng", "eng")

logging.getLogger("pypdf").setLevel(logging.CRITICAL)

COLUMNAS_REPORTE = [
    "ENTIDAD",
    "MODALIDAD",
    "TIPO",
    "FACTURA",
    "ARCHIVO",
    "CLASIFICACION",
    "FRASE_DETECTADA",
    "OBSERVACION",
    "METODO_LECTURA",
    "CARACTERES_TEXTO_NORMAL",
    "PALABRAS_TEXTO_NORMAL",
    "CARACTERES_OCR",
    "PALABRAS_OCR",
    "ROTACION_OCR",
    "CALIDAD_LECTURA",
]


@dataclass(frozen=True)
class CarpetaFactura:
    entidad: str
    modalidad: str
    tipo: str
    factura: str
    carpeta: Path


@dataclass(frozen=True)
class ResultadoLectura:
    texto: str
    lineas_utiles: list[str]
    metodo_lectura: str
    caracteres_texto_normal: int
    palabras_texto_normal: int
    caracteres_ocr: int
    palabras_ocr: int
    rotacion_ocr: str
    calidad_lectura: str
    observacion: str


def normalizar_texto(texto: str) -> str:
    """Convierte a mayusculas, quita tildes y normaliza espacios multiples."""
    texto = unicodedata.normalize("NFD", texto or "")
    texto = "".join(caracter for caracter in texto if unicodedata.category(caracter) != "Mn")
    return " ".join(texto.upper().split())


def limpiar_texto_lectura(texto: str) -> str:
    texto = normalizar_texto(texto)
    texto = re.sub(r"[^A-Z0-9Ñ ]", " ", texto)
    return " ".join(texto.split())


def contar_metricas_texto(texto: str) -> tuple[int, int]:
    caracteres = len(re.findall(r"[A-Z0-9Ñ]", texto))
    palabras = len(re.findall(r"\b[A-Z0-9Ñ]{2,}\b", texto))
    return caracteres, palabras


def configurar_log() -> logging.Logger:
    logger = logging.getLogger("clasificar")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    handler = logging.FileHandler(LOG_PATH, mode="w", encoding="utf-8")
    handler.setFormatter(logging.Formatter("%(asctime)s - %(message)s"))
    logger.addHandler(handler)
    logger.propagate = False
    return logger


def cargar_lector_pdf():
    try:
        return import_module("fitz")
    except ImportError as exc:
        raise RuntimeError("Falta PyMuPDF. Instale con: pip install pymupdf") from exc


def cargar_openpyxl():
    try:
        return import_module("openpyxl").Workbook
    except ImportError as exc:
        raise RuntimeError(
            "Falta la libreria para generar Excel. Instale con: pip install openpyxl"
        ) from exc


def construir_resultado_lectura(
    texto: str,
    metodo: str,
    caracteres_normal: int,
    palabras_normal: int,
    caracteres_ocr: int = 0,
    palabras_ocr: int = 0,
    rotacion_ocr: str = "",
    calidad: str = "NORMAL",
    observacion: str = "",
) -> ResultadoLectura:
    lineas_utiles = []
    for linea in texto.splitlines():
        linea_limpia = limpiar_texto_lectura(linea)
        if linea_limpia:
            lineas_utiles.append(linea_limpia)
        if len(lineas_utiles) >= MAX_LINEAS_ORDEN_MEDICA:
            break

    return ResultadoLectura(
        texto=limpiar_texto_lectura(texto),
        lineas_utiles=lineas_utiles,
        metodo_lectura=metodo,
        caracteres_texto_normal=caracteres_normal,
        palabras_texto_normal=palabras_normal,
        caracteres_ocr=caracteres_ocr,
        palabras_ocr=palabras_ocr,
        rotacion_ocr=rotacion_ocr,
        calidad_lectura=calidad,
        observacion=observacion,
    )


def ejecutar_ocr_primera_pagina(
    documento, pytesseract, image_class, logger: logging.Logger, pdf_path: Path
) -> tuple[str, int, int, str, str]:
    pagina = documento[0]
    pixmap = pagina.get_pixmap(matrix=import_module("fitz").Matrix(2, 2), alpha=False)
    imagen = image_class.frombytes("RGB", (pixmap.width, pixmap.height), pixmap.samples)

    errores = []
    for idioma in IDIOMAS_OCR:
        mejor_texto = ""
        mejor_caracteres = 0
        mejor_palabras = 0
        mejor_rotacion = ""

        try:
            for rotacion in ROTACIONES_OCR:
                imagen_rotada = imagen.rotate(rotacion, expand=True) if rotacion else imagen
                texto_ocr = pytesseract.image_to_string(imagen_rotada, lang=idioma)
                texto_ocr_limpio = limpiar_texto_lectura(texto_ocr)
                caracteres, palabras = contar_metricas_texto(texto_ocr_limpio)
                if (caracteres, palabras) > (mejor_caracteres, mejor_palabras):
                    mejor_texto = texto_ocr
                    mejor_caracteres = caracteres
                    mejor_palabras = palabras
                    mejor_rotacion = str(rotacion)

            return mejor_texto, mejor_caracteres, mejor_palabras, mejor_rotacion, idioma
        except Exception as exc:
            errores.append(f"{idioma}: {exc}")
            logger.info("OCR ejecutado | %s | idioma=%s | error=%s", pdf_path, idioma, exc)

    raise RuntimeError(" | ".join(errores))


def leer_pdf_inteligente(pdf_path: Path, fitz_mod, logger: logging.Logger) -> ResultadoLectura:
    documento = fitz_mod.open(str(pdf_path))
    try:
        if documento.page_count == 0:
            logger.info("PDF sin texto detectado | %s | paginas=0", pdf_path)
            return construir_resultado_lectura(
                "",
                "TEXTO_NORMAL",
                0,
                0,
                calidad="SIN_TEXTO",
                observacion="PDF sin paginas.",
            )

        texto_normal = documento[0].get_text("text") or ""
        texto_normal_limpio = limpiar_texto_lectura(texto_normal)
        caracteres_normal, palabras_normal = contar_metricas_texto(texto_normal_limpio)

        if caracteres_normal >= UMBRAL_CARACTERES_OCR:
            logger.info(
                "PDF leido normalmente | %s | caracteres=%s | palabras=%s",
                pdf_path,
                caracteres_normal,
                palabras_normal,
            )
            return construir_resultado_lectura(
                texto_normal,
                "TEXTO_NORMAL",
                caracteres_normal,
                palabras_normal,
                calidad="NORMAL",
            )

        logger.info(
            "PDF sin texto detectado | %s | caracteres=%s | palabras=%s",
            pdf_path,
            caracteres_normal,
            palabras_normal,
        )

        try:
            pytesseract = import_module("pytesseract")
            image_class = import_module("PIL.Image")
            pytesseract.pytesseract.tesseract_cmd = TESSERACT_CMD
            texto_ocr, caracteres_ocr, palabras_ocr, rotacion, idioma = ejecutar_ocr_primera_pagina(
                documento, pytesseract, image_class, logger, pdf_path
            )
            logger.info(
                "OCR ejecutado | %s | idioma=%s | rotacion=%s | caracteres=%s | palabras=%s",
                pdf_path,
                idioma,
                rotacion,
                caracteres_ocr,
                palabras_ocr,
            )

            if caracteres_ocr > 0:
                return construir_resultado_lectura(
                    texto_ocr,
                    "OCR",
                    caracteres_normal,
                    palabras_normal,
                    caracteres_ocr,
                    palabras_ocr,
                    rotacion,
                    "OCR_USADO",
                    f"OCR aplicado; idioma {idioma}; rotacion utilizada {rotacion} grados.",
                )

            return construir_resultado_lectura(
                texto_normal,
                "OCR",
                caracteres_normal,
                palabras_normal,
                caracteres_ocr,
                palabras_ocr,
                rotacion,
                "SIN_TEXTO",
                f"PDF sin texto detectado; OCR aplicado con idioma {idioma} sin texto util.",
            )
        except Exception as exc:
            logger.info("OCR ejecutado | %s | error=%s", pdf_path, exc)
            return construir_resultado_lectura(
                texto_normal,
                "OCR",
                caracteres_normal,
                palabras_normal,
                calidad="SIN_TEXTO",
                observacion=f"PDF sin texto detectado; OCR no disponible o fallo: {exc}",
            )
    finally:
        documento.close()


def clasificar_pdf(
    lectura: ResultadoLectura, clasificador
) -> tuple[str, str, str]:
    clasificacion, frase, observacion = clasificador(lectura.texto)
    if clasificacion == "SIN_CLASIFICAR" and not observacion:
        observacion = "No se encontro frase objetivo."
    return clasificacion, frase, observacion


def clasificar_pdf_restante(
    contexto: CarpetaFactura, pdf_path: Path, lectura: ResultadoLectura
) -> tuple[str, str, str]:
    for linea in lectura.lineas_utiles:
        for encabezado in ENCABEZADOS_ORDEN_MEDICA:
            if linea.startswith(encabezado):
                return "ORDEN_MEDICA", encabezado, ""

    for linea in lectura.lineas_utiles:
        for encabezado in ENCABEZADOS_HOJA_GASTOS:
            if linea == encabezado:
                return "HOJA_GASTOS", encabezado, ""
            if linea.startswith(f"{encabezado} "):
                return "HOJA_GASTOS", encabezado, ""

    if debe_revisar_pdf_formula_medica(contexto, pdf_path):
        for linea in lectura.lineas_utiles:
            for frase in FRASES_FORMULA_MEDICA:
                if linea == frase:
                    return "FORMULA_MEDICA", frase, "FORMULA_MEDICA_POR_ENCABEZADO"
                if linea.startswith(f"{frase} "):
                    return "FORMULA_MEDICA", frase, "FORMULA_MEDICA_POR_ENCABEZADO"

        clasificacion, frase, observacion = clasificar_formula_medica_por_contenido(
            lectura.lineas_utiles
        )
        if clasificacion != "SIN_CLASIFICAR":
            return clasificacion, frase, observacion

    return (
        "SIN_CLASIFICAR",
        "",
        f"No se encontro encabezado objetivo en las primeras {MAX_LINEAS_ORDEN_MEDICA} lineas utiles.",
    )


def clasificar_formula_medica_por_contenido(
    lineas_utiles: list[str],
) -> tuple[str, str, str]:
    texto = " ".join(lineas_utiles)
    indicadores = [indicador for indicador in INDICADORES_FORMULA_MEDICA if indicador in texto]
    if len(indicadores) >= 3:
        return (
            "FORMULA_MEDICA",
            ", ".join(indicadores[:3]),
            "FORMULA_MEDICA_POR_CONTENIDO",
        )

    filas_medicamento = [
        linea for linea in lineas_utiles if parece_fila_medicamento(linea)
    ]
    if len(filas_medicamento) >= 2:
        return (
            "FORMULA_MEDICA",
            "FILAS_MEDICAMENTO",
            "FORMULA_MEDICA_POR_CONTENIDO",
        )

    return "SIN_CLASIFICAR", "", ""


def parece_fila_medicamento(linea: str) -> bool:
    tiene_dosis = bool(re.search(r"\b\d+([.,]\d+)?\s*(MG|MCG|GR|G|ML|UI)\b", linea))
    tiene_dosis = tiene_dosis or any(f" {dosis} " in f" {linea} " for dosis in DOSIS_FORMULA_MEDICA)
    tiene_via = any(via in linea for via in VIAS_FORMULA_MEDICA)
    tiene_cantidad = bool(re.search(r"\b(CANTIDAD|CANT|DISPENSAR|TOTAL)\b", linea))
    tiene_cantidad = tiene_cantidad or bool(re.search(r"\b\d+\s*(TABLETAS?|CAPSULAS?|AMPOLLAS?|ML|UNIDADES?)\b", linea))
    tiene_nombre = len(re.findall(r"\b[A-Z]{4,}\b", linea)) >= 2
    return tiene_nombre and tiene_dosis and tiene_via and tiene_cantidad


def obtener_contexto_carpeta(carpeta: Path) -> CarpetaFactura | None:
    try:
        partes = carpeta.relative_to(ENTRADA_DIR).parts
    except ValueError:
        return None

    if len(partes) < 2:
        return None

    entidad = partes[0].upper()

    if entidad in {"OTROS", "PREVISORA"} and len(partes) == 3:
        tipo = partes[1].upper()
        if tipo not in TIPOS_VALIDOS:
            return None

        return CarpetaFactura(
            entidad=entidad,
            modalidad="SIN_MODALIDAD",
            tipo=tipo,
            factura=partes[2].upper(),
            carpeta=carpeta,
        )

    if entidad == "ADRES" and len(partes) == 4:
        tipo = partes[2].upper()
        if tipo not in TIPOS_VALIDOS:
            return None

        return CarpetaFactura(
            entidad=entidad,
            modalidad=partes[1].upper(),
            tipo=tipo,
            factura=partes[3].upper(),
            carpeta=carpeta,
        )

    return None


def listar_carpetas_factura() -> list[CarpetaFactura]:
    if not ENTRADA_DIR.exists():
        return []

    carpetas = []
    for carpeta in ENTRADA_DIR.rglob("*"):
        if not carpeta.is_dir():
            continue

        if not any(carpeta.glob("*.pdf")):
            continue

        contexto = obtener_contexto_carpeta(carpeta)
        if contexto is not None:
            carpetas.append(contexto)
    return sorted(carpetas, key=lambda item: str(item.carpeta).upper())


def normalizar_nombre_archivo(pdf_path: Path) -> str:
    return re.sub(r"[^A-Z0-9]", "", normalizar_texto(pdf_path.stem))


def nombre_empieza_por(pdf_path: Path, prefijos: tuple[str, ...]) -> bool:
    nombre_normalizado = normalizar_nombre_archivo(pdf_path)
    return nombre_normalizado.startswith(prefijos)


def debe_revisar_pdf_paso1(entidad: str, pdf_path: Path) -> bool:
    if entidad == "OTROS":
        return normalizar_nombre_archivo(pdf_path) in {"1", "2"}
    if entidad in {"ADRES", "PREVISORA"}:
        return nombre_empieza_por(pdf_path, ("FEV",))
    return False


def debe_revisar_pdf_furips(contexto: CarpetaFactura, pdf_path: Path) -> bool:
    stem = normalizar_nombre_archivo(pdf_path)

    if contexto.entidad == "OTROS":
        if contexto.tipo == "URGENCIA":
            return stem.startswith("18")
        if contexto.tipo == "CIRUGIA":
            return stem.startswith("24")
        return False

    if contexto.entidad in {"ADRES", "PREVISORA"}:
        return nombre_empieza_por(pdf_path, ("FUR", "FURIPS"))

    return False


def debe_revisar_pdf_maos(contexto: CarpetaFactura, pdf_path: Path) -> bool:
    if contexto.tipo != "CIRUGIA":
        return False

    stem = normalizar_nombre_archivo(pdf_path)

    if contexto.entidad == "OTROS":
        return stem == "14"

    if contexto.entidad in {"ADRES", "PREVISORA"}:
        return nombre_empieza_por(pdf_path, ("FMO", "MAOS"))

    return False


def debe_revisar_pdf_formula_medica(contexto: CarpetaFactura, pdf_path: Path) -> bool:
    stem = normalizar_nombre_archivo(pdf_path)

    if contexto.entidad == "OTROS":
        if contexto.tipo == "URGENCIA":
            return stem.startswith("17")
        if contexto.tipo == "CIRUGIA":
            return stem.startswith("23")
        return False

    if contexto.entidad in {"ADRES", "PREVISORA"}:
        return nombre_empieza_por(pdf_path, ("CRC", "HAM"))

    return False


def es_documento_carta(pdf_path: Path) -> bool:
    return nombre_empieza_por(pdf_path, ("CARTA",))


def obtener_marcador_maos(pdf_path: Path) -> str:
    stem = normalizar_nombre_archivo(pdf_path)

    if stem == "14":
        return "PDF 14"
    if stem.startswith("FMO"):
        return "FMO"
    if stem.startswith("MAOS"):
        return "MAOS"
    return ""


def clasificar_texto_paso1(texto_normalizado: str) -> tuple[str, str, str]:
    contiene_factura = FRASE_FACTURA in texto_normalizado
    contiene_detallado = FRASE_DETALLADO in texto_normalizado

    if contiene_factura and contiene_detallado:
        return (
            "SIN_CLASIFICAR",
            f"{FRASE_FACTURA}; {FRASE_DETALLADO}",
            "Contiene ambas frases; revisar manualmente.",
        )
    if contiene_factura:
        return "FACTURA", FRASE_FACTURA, ""
    if contiene_detallado:
        return "DETALLADO", FRASE_DETALLADO, ""
    return "SIN_CLASIFICAR", "", "No se encontro frase objetivo."


def clasificar_texto_furips(texto_normalizado: str) -> tuple[str, str, str]:
    for frase in FRASES_FURIPS:
        if frase in texto_normalizado:
            return "FURIPS", frase, ""
    return "SIN_CLASIFICAR", "", "No se encontro frase objetivo."


def clasificar_texto_maos(
    texto_normalizado: str, marcador_archivo: str = ""
) -> tuple[str, str, str]:
    for frase in FRASES_MAOS:
        if frase in texto_normalizado:
            return "MAOS", frase, ""
    if marcador_archivo:
        return "MAOS", marcador_archivo, "Clasificado por nombre de archivo candidato MAOS."
    return "SIN_CLASIFICAR", "", "No se encontro frase objetivo."


def copiar_clasificado(contexto: CarpetaFactura, pdf_path: Path, clasificacion: str) -> None:
    destino_dir = (
        SALIDA_DIR
        / contexto.entidad
        / contexto.modalidad
        / contexto.tipo
        / contexto.factura
        / clasificacion
    )
    destino_dir.mkdir(parents=True, exist_ok=True)
    shutil.copy2(pdf_path, destino_dir / pdf_path.name)


def guardar_reporte(filas: list[dict[str, str]], workbook_factory) -> None:
    SALIDA_DIR.mkdir(parents=True, exist_ok=True)
    libro = workbook_factory()
    hoja = libro.active
    hoja.title = "CLASIFICACION"
    hoja.append(COLUMNAS_REPORTE)

    for fila in filas:
        hoja.append([fila.get(columna, "") for columna in COLUMNAS_REPORTE])

    for columna in hoja.columns:
        ancho = max(len(str(celda.value or "")) for celda in columna)
        hoja.column_dimensions[columna[0].column_letter].width = min(max(ancho + 2, 12), 60)

    libro.save(REPORTE_PATH)


def procesar() -> dict[str, int]:
    fitz_mod = cargar_lector_pdf()
    workbook_factory = cargar_openpyxl()
    logger = configurar_log()

    ENTRADA_DIR.mkdir(parents=True, exist_ok=True)
    SALIDA_DIR.mkdir(parents=True, exist_ok=True)

    carpetas = listar_carpetas_factura()
    filas: list[dict[str, str]] = []
    total_carpetas_revisadas = 0
    total_pdf_revisados = 0
    total_factura = 0
    total_detallado = 0
    total_furips = 0
    total_maos = 0
    total_orden_medica = 0
    total_hoja_gastos = 0
    total_formula_medica = 0
    total_sin_clasificar = 0
    lecturas: dict[Path, ResultadoLectura] = {}

    for contexto in carpetas:
        pdfs_carpeta = sorted(contexto.carpeta.glob("*.pdf"), key=lambda item: item.name.upper())
        pdfs_paso1 = [
            pdf_path
            for pdf_path in pdfs_carpeta
            if debe_revisar_pdf_paso1(contexto.entidad, pdf_path)
        ]
        pdfs_furips = [
            pdf_path
            for pdf_path in pdfs_carpeta
            if debe_revisar_pdf_furips(contexto, pdf_path)
        ]
        pdfs_maos = [
            pdf_path
            for pdf_path in pdfs_carpeta
            if debe_revisar_pdf_maos(contexto, pdf_path)
        ]
        pdfs_ya_clasificados = set(pdfs_paso1) | set(pdfs_furips) | set(pdfs_maos)
        pdfs_orden_medica = [
            pdf_path
            for pdf_path in pdfs_carpeta
            if pdf_path not in pdfs_ya_clasificados and not es_documento_carta(pdf_path)
        ]
        trabajos = [(pdf_path, clasificar_texto_paso1) for pdf_path in pdfs_paso1]
        trabajos.extend((pdf_path, clasificar_texto_furips) for pdf_path in pdfs_furips)
        trabajos.extend(
            (
                pdf_path,
                lambda texto, marcador=obtener_marcador_maos(pdf_path): clasificar_texto_maos(
                    texto, marcador
                ),
            )
            for pdf_path in pdfs_maos
        )
        trabajos.extend((pdf_path, None) for pdf_path in pdfs_orden_medica)

        if not trabajos:
            continue

        total_carpetas_revisadas += 1
        for pdf_path, clasificador in trabajos:
            total_pdf_revisados += 1
            observacion = ""

            try:
                if pdf_path not in lecturas:
                    lecturas[pdf_path] = leer_pdf_inteligente(pdf_path, fitz_mod, logger)
                lectura = lecturas[pdf_path]

                if clasificador is None:
                    clasificacion, frase, observacion = clasificar_pdf_restante(
                        contexto, pdf_path, lectura
                    )
                else:
                    clasificacion, frase, observacion = clasificar_pdf(lectura, clasificador)
            except Exception as exc:
                clasificacion = "SIN_CLASIFICAR"
                frase = ""
                observacion = f"Error al leer PDF: {exc}"
                lectura = ResultadoLectura(
                    texto="",
                    lineas_utiles=[],
                    metodo_lectura="TEXTO_NORMAL",
                    caracteres_texto_normal=0,
                    palabras_texto_normal=0,
                    caracteres_ocr=0,
                    palabras_ocr=0,
                    rotacion_ocr="",
                    calidad_lectura="SIN_TEXTO",
                    observacion=observacion,
                )

            observaciones = []
            if observacion:
                observaciones.append(observacion)
            if lectura.observacion:
                observaciones.append(lectura.observacion)
            observacion_final = " | ".join(observaciones)

            if clasificacion == "FACTURA":
                total_factura += 1
                copiar_clasificado(contexto, pdf_path, clasificacion)
            elif clasificacion == "DETALLADO":
                total_detallado += 1
                copiar_clasificado(contexto, pdf_path, clasificacion)
            elif clasificacion == "FURIPS":
                total_furips += 1
                copiar_clasificado(contexto, pdf_path, clasificacion)
            elif clasificacion == "MAOS":
                total_maos += 1
                copiar_clasificado(contexto, pdf_path, clasificacion)
            elif clasificacion == "ORDEN_MEDICA":
                total_orden_medica += 1
                copiar_clasificado(contexto, pdf_path, clasificacion)
            elif clasificacion == "HOJA_GASTOS":
                total_hoja_gastos += 1
                copiar_clasificado(contexto, pdf_path, clasificacion)
            elif clasificacion == "FORMULA_MEDICA":
                total_formula_medica += 1
                copiar_clasificado(contexto, pdf_path, clasificacion)
            else:
                total_sin_clasificar += 1

            filas.append(
                {
                    "ENTIDAD": contexto.entidad,
                    "MODALIDAD": contexto.modalidad,
                    "TIPO": contexto.tipo,
                    "FACTURA": contexto.factura,
                    "ARCHIVO": pdf_path.name,
                    "CLASIFICACION": clasificacion,
                    "FRASE_DETECTADA": frase,
                    "OBSERVACION": observacion_final,
                    "METODO_LECTURA": lectura.metodo_lectura,
                    "CARACTERES_TEXTO_NORMAL": str(lectura.caracteres_texto_normal),
                    "PALABRAS_TEXTO_NORMAL": str(lectura.palabras_texto_normal),
                    "CARACTERES_OCR": str(lectura.caracteres_ocr),
                    "PALABRAS_OCR": str(lectura.palabras_ocr),
                    "ROTACION_OCR": lectura.rotacion_ocr,
                    "CALIDAD_LECTURA": lectura.calidad_lectura,
                }
            )

    guardar_reporte(filas, workbook_factory)

    return {
        "total_carpetas_factura_revisadas": total_carpetas_revisadas,
        "total_pdf_revisados": total_pdf_revisados,
        "total_factura_encontradas": total_factura,
        "total_detallado_encontrados": total_detallado,
        "total_furips_encontrados": total_furips,
        "total_maos_encontrados": total_maos,
        "total_orden_medica_encontradas": total_orden_medica,
        "total_hoja_gastos_encontradas": total_hoja_gastos,
        "total_formula_medica_encontradas": total_formula_medica,
        "total_sin_clasificar": total_sin_clasificar,
    }


def imprimir_resumen(resumen: dict[str, int]) -> None:
    print("Resumen CLASIFICAR")
    print(f"- total carpetas factura revisadas: {resumen['total_carpetas_factura_revisadas']}")
    print(f"- total PDF revisados: {resumen['total_pdf_revisados']}")
    print(f"- total FACTURA encontradas: {resumen['total_factura_encontradas']}")
    print(f"- total DETALLADO encontrados: {resumen['total_detallado_encontrados']}")
    print(f"- total FURIPS encontrados: {resumen['total_furips_encontrados']}")
    print(f"- total MAOS encontrados: {resumen['total_maos_encontrados']}")
    print(f"- total ORDEN_MEDICA encontradas: {resumen['total_orden_medica_encontradas']}")
    print(f"- total HOJA_GASTOS encontradas: {resumen['total_hoja_gastos_encontradas']}")
    print(f"- total FORMULA_MEDICA encontradas: {resumen['total_formula_medica_encontradas']}")
    print(f"- total sin clasificar: {resumen['total_sin_clasificar']}")
    print(f"Reporte: {REPORTE_PATH}")


def main() -> int:
    try:
        resumen = procesar()
    except RuntimeError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    imprimir_resumen(resumen)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
