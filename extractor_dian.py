#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
EXTRACTOR DIAN — Consolidador de totales de facturación electrónica
====================================================================

Fase 1 del proyecto: toma el reporte Rp_Doc del portal DIAN y una carpeta con
los documentos descargados (ZIP / XML / PDF) y produce un Excel consolidado
con UNA FILA POR FACTURA.

Fuente de extracción, en orden de prioridad:
  1. XML (UBL 2.1)  -> exacto, estructura idéntica para todos los emisores
  2. PDF cifrado    -> respaldo; la contraseña es el NIT del emisor

Uso:
    python extractor_dian.py --reporte "Rp_Doc.xlsx" \
                             --documentos ./descargas \
                             --salida consolidado.xlsx \
                             --grupo Recibido

Autor: preparado para la Dirección Financiera
"""

from __future__ import annotations

import argparse
import io
import os
import re
import sys
import time
import zipfile
from dataclasses import dataclass, field, asdict
from datetime import datetime
from pathlib import Path
from xml.etree import ElementTree as ET

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# CONFIGURACIÓN
# ---------------------------------------------------------------------------

# Columnas del reporte Rp_Doc del portal DIAN (orden fijo, 1-based -> 0-based)
COL = {
    "tipo_documento": 0,
    "cufe": 1,
    "folio": 2,
    "prefijo": 3,
    "divisa": 4,
    "forma_pago": 5,
    "medio_pago": 6,
    "fecha_emision": 7,
    "fecha_recepcion": 8,
    "nit_emisor": 9,
    "nombre_emisor": 10,
    "nit_receptor": 11,
    "nombre_receptor": 12,
    "iva_dian": 13,
    "rete_iva_dian": 26,
    "rete_renta_dian": 27,
    "rete_ica_dian": 28,
    "total_dian": 29,
    "estado": 30,
    "grupo": 31,
}

# Columnas de impuestos del reporte DIAN (0-based). El portal los reporta
# tomados del XML original, así que son exactos: sirven para derivar el
# subtotal sin necesidad de abrir el documento.
COLS_IMPUESTOS = {
    "iva": 13, "ica": 14, "ic": 15, "inc": 16, "timbre": 17,
    "inc_bolsas": 18, "in_carbono": 19, "in_combustibles": 20,
    "ic_datos": 21, "icl": 22, "inpp": 23, "ibua": 24, "icui": 25,
}

# Tipos de documento que NO tienen bloque de totales de factura comparable.
TIPOS_EXCLUIDOS = {
    "nomina individual",
    "nomina individual de ajuste",
    "application response",
}

# Códigos de tributo del estándar DIAN (cbc:ID dentro de cac:TaxScheme)
TRIBUTOS = {
    "01": "iva",
    "02": "ic",
    "03": "ica",
    "04": "inc",
    "05": "rete_iva",
    "06": "rete_renta",
    "07": "rete_ica",
    "22": "inc_bolsas",
    "23": "in_carbono",
    "24": "in_combustibles",
    "34": "ibua",
    "35": "icui",
}

NS = {
    "cbc": "urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2",
    "cac": "urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2",
}

RE_CUFE = re.compile(r"\b([0-9a-fA-F]{96})\b")


# ---------------------------------------------------------------------------
# MODELO
# ---------------------------------------------------------------------------

@dataclass
class Factura:
    """Una fila del consolidado: cabecera del reporte + totales extraídos."""

    # --- Identificación (viene del reporte Rp_Doc) ---
    cufe: str = ""
    tipo_documento: str = ""
    grupo: str = ""
    prefijo: str = ""
    folio: str = ""
    numero_factura: str = ""       # Prefijo + Folio, ej. "SPFE-1008" (viene del reporte, no del PDF)
    descripcion: str = ""          # Descripciones de las líneas de detalle (requiere el documento)
    fecha_emision: str = ""
    nit_emisor: str = ""
    nombre_emisor: str = ""
    nit_receptor: str = ""
    nombre_receptor: str = ""
    divisa: str = ""
    total_dian: float = 0.0
    iva_dian: float = 0.0
    otros_impuestos_dian: float = 0.0

    # --- Totales extraídos del documento ---
    fecha_vencimiento: str = ""
    subtotal: float | None = None          # cbc:LineExtensionAmount
    descuento_global: float | None = None  # cbc:AllowanceTotalAmount
    recargo_global: float | None = None    # cbc:ChargeTotalAmount
    base_gravable: float | None = None     # cbc:TaxExclusiveAmount
    iva: float = 0.0
    inc: float = 0.0
    ica: float = 0.0
    otros_impuestos: float = 0.0
    total_impuestos: float = 0.0
    anticipos: float | None = None         # cbc:PrepaidAmount
    rete_iva: float = 0.0
    rete_renta: float = 0.0
    rete_ica: float = 0.0
    total_factura: float | None = None     # cbc:PayableAmount

    # --- Trazabilidad ---
    fuente: str = ""            # XML | PDF | (vacío = no procesado)
    archivo: str = ""
    diferencia: float | None = None
    estado_validacion: str = ""
    observacion: str = ""


# ---------------------------------------------------------------------------
# UTILIDADES
# ---------------------------------------------------------------------------

def a_numero(txt) -> float | None:
    """Convierte '1.234.567,89' o '$ 125.000.000,00' o '125000000' a float."""
    if txt is None:
        return None
    if isinstance(txt, (int, float)):
        return float(txt)
    s = str(txt).strip()
    if not s:
        return None
    s = s.replace("$", "").replace("COP", "").replace(" ", "").replace("\xa0", "")
    if "," in s and "." in s:
        # formato colombiano: punto=miles, coma=decimal
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    s = re.sub(r"[^0-9.\-]", "", s)
    if not s or s in {"-", "."}:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def normalizar_nit(valor) -> str:
    """Deja solo dígitos y descarta el dígito de verificación si viene con guion."""
    if valor is None:
        return ""
    s = str(valor).strip()
    if "-" in s:
        s = s.split("-")[0]
    return re.sub(r"\D", "", s)


def log(msg: str) -> None:
    print(f"  {msg}", flush=True)


# ---------------------------------------------------------------------------
# 1. CARGUE DEL REPORTE Rp_Doc
# ---------------------------------------------------------------------------

def cargar_reporte(ruta: str, grupo: str | None = None,
                   excluir_tipos: bool = True) -> dict[str, Factura]:
    """
    Lee el reporte Rp_Doc del portal DIAN.

    Deduplica entre TODAS las hojas del libro (el portal exporta la misma
    tabla repetida en varias hojas) usando el CUFE como llave única.
    """
    print(f"\n[1] Cargando reporte: {Path(ruta).name}")
    wb = openpyxl.load_workbook(ruta, data_only=True, read_only=True)

    facturas: dict[str, Factura] = {}
    vistos: set[str] = set()
    leidas = duplicadas = invalidas = descartadas = 0

    for ws in wb.worksheets:
        for fila in ws.iter_rows(min_row=2, values_only=True):
            if not fila or len(fila) <= COL["grupo"]:
                continue
            cufe = str(fila[COL["cufe"]] or "").strip().lower()
            if not cufe:
                continue
            leidas += 1

            # Validación estructural del CUFE: 96 caracteres hexadecimales
            if not re.fullmatch(r"[0-9a-f]{96}", cufe):
                invalidas += 1
                continue

            # Dedup real: el portal repite la misma tabla en varias hojas
            if cufe in vistos:
                duplicadas += 1
                continue
            vistos.add(cufe)

            tipo = str(fila[COL["tipo_documento"]] or "").strip()
            grp = str(fila[COL["grupo"]] or "").strip()

            if excluir_tipos and tipo.lower() in TIPOS_EXCLUIDOS:
                descartadas += 1
                continue
            if grupo and grp.lower() != grupo.lower():
                descartadas += 1
                continue

            prefijo_txt = str(fila[COL["prefijo"]] or "").strip()
            folio_txt = str(fila[COL["folio"]] or "").strip()
            numero_txt = f"{prefijo_txt}-{folio_txt}" if prefijo_txt else folio_txt

            facturas[cufe] = Factura(
                cufe=cufe,
                tipo_documento=tipo,
                grupo=grp,
                prefijo=prefijo_txt,
                folio=folio_txt,
                numero_factura=numero_txt,
                fecha_emision=str(fila[COL["fecha_emision"]] or ""),
                nit_emisor=normalizar_nit(fila[COL["nit_emisor"]]),
                nombre_emisor=str(fila[COL["nombre_emisor"]] or ""),
                nit_receptor=normalizar_nit(fila[COL["nit_receptor"]]),
                nombre_receptor=str(fila[COL["nombre_receptor"]] or ""),
                divisa=str(fila[COL["divisa"]] or ""),
                total_dian=a_numero(fila[COL["total_dian"]]) or 0.0,
                iva_dian=a_numero(fila[COLS_IMPUESTOS["iva"]]) or 0.0,
                otros_impuestos_dian=sum(
                    a_numero(fila[c]) or 0.0
                    for k, c in COLS_IMPUESTOS.items() if k != "iva"
                ),
            )
    wb.close()

    log(f"Filas leídas ............ {leidas}")
    log(f"Duplicadas omitidas ..... {duplicadas}")
    log(f"CUFE inválidos .......... {invalidas}")
    log(f"Descartadas por filtro .. {descartadas}")
    log(f"Documentos a procesar ... {len(facturas)}")
    return facturas


# ---------------------------------------------------------------------------
# 2. EXTRACCIÓN DESDE XML (fuente primaria)
# ---------------------------------------------------------------------------

def _texto(nodo, ruta: str) -> str:
    el = nodo.find(ruta, NS)
    return (el.text or "").strip() if el is not None and el.text else ""


def _desenvolver_attached_document(raiz) -> ET.Element:
    """
    El portal DIAN entrega un AttachedDocument que lleva la factura real
    embebida como CDATA dentro de cac:Attachment/.../cbc:Description.
    """
    if not raiz.tag.endswith("AttachedDocument"):
        return raiz
    desc = raiz.find(".//cac:Attachment/cac:ExternalReference/cbc:Description", NS)
    if desc is None or not desc.text:
        return raiz
    try:
        return ET.fromstring(desc.text.strip())
    except ET.ParseError:
        return raiz


def extraer_xml(contenido: bytes, f: Factura) -> bool:
    """Llena los totales de `f` a partir del XML UBL. Devuelve True si tuvo éxito."""
    try:
        raiz = ET.fromstring(contenido)
    except ET.ParseError as e:
        f.observacion = f"XML ilegible: {e}"
        return False

    doc = _desenvolver_attached_document(raiz)

    # --- Encabezado ---
    f.fecha_vencimiento = _texto(doc, "cbc:DueDate")

    # --- Totales monetarios ---
    tot = doc.find("cac:LegalMonetaryTotal", NS)
    if tot is None:
        tot = doc.find("cac:RequestedMonetaryTotal", NS)  # notas crédito/débito
    if tot is None:
        f.observacion = "El XML no trae bloque de totales monetarios"
        return False

    f.subtotal = a_numero(_texto(tot, "cbc:LineExtensionAmount"))
    f.base_gravable = a_numero(_texto(tot, "cbc:TaxExclusiveAmount"))
    f.descuento_global = a_numero(_texto(tot, "cbc:AllowanceTotalAmount")) or 0.0
    f.recargo_global = a_numero(_texto(tot, "cbc:ChargeTotalAmount")) or 0.0
    f.anticipos = a_numero(_texto(tot, "cbc:PrepaidAmount")) or 0.0
    f.total_factura = a_numero(_texto(tot, "cbc:PayableAmount"))

    # --- Impuestos (cac:TaxTotal) discriminados por código de tributo ---
    acumulado: dict[str, float] = {}
    for tt in doc.findall("cac:TaxTotal", NS):
        for sub in tt.findall("cac:TaxSubtotal", NS):
            codigo = _texto(sub, "cac:TaxCategory/cac:TaxScheme/cbc:ID")
            monto = a_numero(_texto(sub, "cbc:TaxAmount")) or 0.0
            clave = TRIBUTOS.get(codigo, "otros")
            acumulado[clave] = acumulado.get(clave, 0.0) + monto
        if not tt.findall("cac:TaxSubtotal", NS):
            monto = a_numero(_texto(tt, "cbc:TaxAmount")) or 0.0
            acumulado["otros"] = acumulado.get("otros", 0.0) + monto

    # --- Retenciones (cac:WithholdingTaxTotal) ---
    for wt in doc.findall("cac:WithholdingTaxTotal", NS):
        for sub in wt.findall("cac:TaxSubtotal", NS):
            codigo = _texto(sub, "cac:TaxCategory/cac:TaxScheme/cbc:ID")
            monto = a_numero(_texto(sub, "cbc:TaxAmount")) or 0.0
            clave = TRIBUTOS.get(codigo, "otros")
            acumulado[clave] = acumulado.get(clave, 0.0) + monto

    f.iva = acumulado.pop("iva", 0.0)
    f.inc = acumulado.pop("inc", 0.0)
    f.ica = acumulado.pop("ica", 0.0)
    f.rete_iva = acumulado.pop("rete_iva", 0.0)
    f.rete_renta = acumulado.pop("rete_renta", 0.0)
    f.rete_ica = acumulado.pop("rete_ica", 0.0)
    f.otros_impuestos = sum(acumulado.values())
    f.total_impuestos = f.iva + f.inc + f.ica + f.otros_impuestos

    # --- Descripción: una línea por cada ítem facturado (cac:...Line) ---
    descripciones = []
    for etiqueta_linea in ("InvoiceLine", "CreditNoteLine", "DebitNoteLine"):
        for linea in doc.findall(f"cac:{etiqueta_linea}", NS):
            desc = _texto(linea, "cac:Item/cbc:Description")
            if desc:
                descripciones.append(" ".join(desc.split()))
    f.descripcion = "; ".join(dict.fromkeys(descripciones))  # sin duplicados, conserva el orden

    f.fuente = "XML"
    return f.total_factura is not None


# ---------------------------------------------------------------------------
# 3. EXTRACCIÓN DESDE PDF (respaldo)
# ---------------------------------------------------------------------------

def _region_totales(texto: str) -> str:
    """
    Recorta el texto al bloque 'Datos Totales'.

    Esto NO es opcional: en el encabezado de la factura aparecen cadenas como
    'Responsabilidad tributaria: 01 - IVA   Teléfono: 3103538881', y una
    búsqueda global de 'IVA' captura el teléfono como si fuera el impuesto.
    """
    m = re.search(r"Datos\s+Totales", texto, re.IGNORECASE)
    return texto[m.start():] if m else texto


def _buscar_valor(texto: str, etiqueta: str) -> float | None:
    """
    Busca 'Etiqueta <numero>' dentro de una MISMA línea del bloque de totales.

    Trabaja línea por línea (no sobre todo el texto) para que una etiqueta no
    se empareje con un número que pertenece a otro renglón del PDF.
    """
    # \bIVA\b no debe capturar la línea de 'Rete IVA'
    prefijo = r"(?<!Rete )(?<!RETE )" if etiqueta.upper() in {"IVA", "ICA"} else ""
    patron = re.compile(
        prefijo + r"\b" + re.escape(etiqueta) + r"\b[^0-9\-]{0,15}(-?[\d.,]+)",
        re.IGNORECASE,
    )
    for linea in texto.splitlines():
        m = patron.search(linea)
        if m:
            valor = a_numero(m.group(1))
            if valor is not None:
                return valor
    return None


def _extraer_descripcion_pdf(pdf) -> str:
    """
    Busca la tabla de 'Detalles de Productos' y devuelve las descripciones
    de todos sus ítems, unidas por '; '.

    No asume una posición fija de columna: localiza en cada tabla la fila de
    encabezado que contiene la palabra 'Descripción' y usa esa columna. Esto
    es más robusto entre proveedores tecnológicos distintos que buscar por
    coordenadas, aunque sigue dependiendo de que la tabla tenga bordes
    dibujados (algunos PDF no los traen; en ese caso no se encuentra nada y
    la columna queda en blanco, sin romper el resto del proceso).
    """
    descripciones: list[str] = []
    for pagina in pdf.pages:
        try:
            tablas = pagina.extract_tables(
                {"vertical_strategy": "lines", "horizontal_strategy": "lines"})
        except Exception:
            continue
        for tabla in tablas:
            idx_desc = None
            inicio_datos = None
            for i, fila in enumerate(tabla):
                celdas = [str(c or "").strip().lower() for c in fila]
                for j, c in enumerate(celdas):
                    if "descripci" in c:
                        idx_desc, inicio_datos = j, i + 1
                        break
                if idx_desc is not None:
                    break
            if idx_desc is None:
                continue
            for fila_datos in tabla[inicio_datos:]:
                if idx_desc >= len(fila_datos):
                    continue
                valor = fila_datos[idx_desc]
                if not valor:
                    continue
                valor = " ".join(str(valor).split())
                if valor and valor.lower() not in {"descripción", "descripcion"}:
                    descripciones.append(valor)
    return "; ".join(dict.fromkeys(descripciones))  # sin duplicados, conserva el orden


def extraer_pdf(ruta: Path, f: Factura) -> bool:
    """
    Descifra el PDF con el NIT del emisor y extrae el bloque 'Datos Totales'.

    OJO: este parser está calibrado sobre la maquetación de la Solución
    Gratuita DIAN. Otros proveedores tecnológicos usan otro diseño, por eso
    el XML es la fuente primaria y esto es solo el respaldo.
    """
    try:
        import pikepdf
        import pdfplumber
    except ImportError:
        f.observacion = "Faltan librerías pikepdf/pdfplumber"
        return False

    claves = [f.nit_emisor, f.nit_receptor, ""]
    buffer = None
    for clave in claves:
        try:
            with pikepdf.open(str(ruta), password=clave) as pdf:
                buffer = io.BytesIO()
                pdf.save(buffer)
                buffer.seek(0)
            break
        except pikepdf.PasswordError:
            continue
        except Exception as e:  # PDF corrupto
            f.observacion = f"PDF ilegible: {e}"
            return False

    if buffer is None:
        f.observacion = f"No se pudo descifrar (se probó NIT {f.nit_emisor})"
        return False

    try:
        with pdfplumber.open(buffer) as pdf:
            texto = "\n".join((p.extract_text() or "") for p in pdf.pages)
            f.descripcion = _extraer_descripcion_pdf(pdf)
    except Exception as e:
        f.observacion = f"No se pudo leer el texto del PDF: {e}"
        return False

    if not texto.strip():
        f.observacion = "PDF sin capa de texto (posible imagen escaneada)"
        return False

    tot = _region_totales(texto)

    f.subtotal = _buscar_valor(tot, "Subtotal")
    f.base_gravable = _buscar_valor(tot, "Total Bruto Factura")
    f.descuento_global = _buscar_valor(tot, "Descuento Global") or 0.0
    f.recargo_global = _buscar_valor(tot, "Recargo Global") or 0.0
    f.iva = _buscar_valor(tot, "IVA") or 0.0
    f.inc = _buscar_valor(tot, "INC") or 0.0
    f.total_impuestos = _buscar_valor(tot, "Total impuesto") or 0.0
    f.anticipos = _buscar_valor(tot, "Anticipos") or 0.0
    f.rete_renta = _buscar_valor(tot, "Rete fuente") or 0.0
    f.rete_iva = _buscar_valor(tot, "Rete IVA") or 0.0
    f.rete_ica = _buscar_valor(tot, "Rete ICA") or 0.0

    total = _buscar_valor(tot, "Total factura")
    if total is None:
        total = _buscar_valor(tot, "Total neto factura")
    f.total_factura = total

    # Control de coherencia interna del propio documento
    if f.subtotal is not None and f.total_factura is not None:
        esperado = (f.subtotal - (f.descuento_global or 0) + (f.recargo_global or 0)
                    + f.total_impuestos)
        if abs(esperado - f.total_factura) > 1.0:
            f.observacion = (
                f"Aritmética interna del PDF no cierra: "
                f"{esperado:,.2f} calculado vs {f.total_factura:,.2f} impreso"
            )

    m = re.search(r"Fecha de Vencimiento:\s*([\d/\-]+)", texto)
    if m:
        f.fecha_vencimiento = m.group(1)

    f.fuente = "PDF"
    return f.total_factura is not None


# ---------------------------------------------------------------------------
# 4. RECORRIDO DE LA CARPETA DE DOCUMENTOS
# ---------------------------------------------------------------------------

def _cufe_de(nombre: str, contenido: bytes | None = None) -> str | None:
    m = RE_CUFE.search(nombre)
    if m:
        return m.group(1).lower()
    if contenido:
        try:
            cabeza = contenido[:200_000].decode("utf-8", errors="ignore")
        except Exception:
            return None
        m = RE_CUFE.search(cabeza)
        if m:
            return m.group(1).lower()
    return None


def procesar_documentos(carpeta: str, facturas: dict[str, Factura]) -> None:
    """Recorre la carpeta (ZIP, XML, PDF) y llena los totales de cada factura."""
    print(f"\n[2] Procesando documentos en: {carpeta}")
    base = Path(carpeta)
    if not base.is_dir():
        print(f"  !! La carpeta no existe: {carpeta}")
        return

    pendientes_pdf: list[tuple[str, Path]] = []
    n_xml = n_zip = n_pdf = huerfanos = 0

    # --- Paso 1: XML sueltos y dentro de ZIP (fuente primaria) ---
    for ruta in sorted(base.rglob("*")):
        if not ruta.is_file():
            continue
        ext = ruta.suffix.lower()

        if ext == ".zip":
            n_zip += 1
            try:
                with zipfile.ZipFile(ruta) as z:
                    for nombre in z.namelist():
                        if not nombre.lower().endswith(".xml"):
                            continue
                        datos = z.read(nombre)
                        cufe = _cufe_de(nombre, datos) or _cufe_de(ruta.name)
                        if cufe and cufe in facturas and not facturas[cufe].fuente:
                            f = facturas[cufe]
                            f.archivo = f"{ruta.name} :: {nombre}"
                            if extraer_xml(datos, f):
                                n_xml += 1
                        elif cufe and cufe not in facturas:
                            huerfanos += 1
            except zipfile.BadZipFile:
                continue

        elif ext == ".xml":
            datos = ruta.read_bytes()
            cufe = _cufe_de(ruta.name, datos)
            if cufe and cufe in facturas and not facturas[cufe].fuente:
                f = facturas[cufe]
                f.archivo = ruta.name
                if extraer_xml(datos, f):
                    n_xml += 1
            elif cufe and cufe not in facturas:
                huerfanos += 1

        elif ext == ".pdf":
            cufe = _cufe_de(ruta.name)
            if cufe:
                pendientes_pdf.append((cufe, ruta))
            else:
                huerfanos += 1

    # --- Paso 2: PDF solo para lo que el XML no cubrió ---
    for cufe, ruta in pendientes_pdf:
        f = facturas.get(cufe)
        if f is None:
            huerfanos += 1
            continue
        if f.fuente:  # ya resuelto por XML
            continue
        f.archivo = ruta.name
        if extraer_pdf(ruta, f):
            n_pdf += 1

    log(f"ZIP recorridos .......... {n_zip}")
    log(f"Extraídos desde XML ..... {n_xml}")
    log(f"Extraídos desde PDF ..... {n_pdf}")
    log(f"Archivos sin par en el reporte .. {huerfanos}")


# ---------------------------------------------------------------------------
# 5. VALIDACIÓN CONTABLE
# ---------------------------------------------------------------------------

TOLERANCIA = 1.0  # pesos


def validar(facturas: dict[str, Factura]) -> dict[str, int]:
    """Cuadra el total extraído contra el Total reportado por la DIAN."""
    print("\n[3] Validando cuadre contable")
    resumen = {"ok": 0, "descuadre": 0, "derivado": 0, "error": 0}

    for f in facturas.values():
        if not f.fuente:
            # ---------------------------------------------------------------
            # DERIVACIÓN ARITMÉTICA (sin abrir el documento)
            #
            # El reporte del portal ya trae los impuestos tomados del XML
            # original y son exactos. Cuando no hay descuento global ni
            # anticipos —el caso de la gran mayoría de facturas— el subtotal
            # se despeja:      Subtotal = Total - Impuestos
            #
            # Esto cubre los campos solicitados SIN descargar nada. Solo
            # queda pendiente confirmar contra el documento si la factura
            # traía descuento global o anticipos, porque en ese caso la
            # identidad no se cumple.
            # ---------------------------------------------------------------
            impuestos = f.iva_dian + f.otros_impuestos_dian
            f.iva = f.iva_dian
            f.otros_impuestos = f.otros_impuestos_dian
            f.total_impuestos = impuestos
            f.total_factura = f.total_dian
            f.subtotal = round(f.total_dian - impuestos, 2)
            f.base_gravable = f.subtotal
            f.diferencia = 0.0
            f.fuente = "DERIVADO"
            f.estado_validacion = "DERIVADO DEL REPORTE"
            f.observacion = ("Subtotal despejado del total y los impuestos. "
                             "Verificar contra el documento si la factura "
                             "traía descuento global o anticipos.")
            resumen["derivado"] += 1
            continue

        if f.total_factura is None:
            f.estado_validacion = "ERROR DE EXTRACCIÓN"
            resumen["error"] += 1
            continue

        f.diferencia = round(f.total_factura - f.total_dian, 2)
        if abs(f.diferencia) <= TOLERANCIA:
            f.estado_validacion = "OK"
            resumen["ok"] += 1
        else:
            f.estado_validacion = "DESCUADRE"
            f.observacion = (f.observacion + " | " if f.observacion else "") + \
                f"Total documento {f.total_factura:,.2f} vs DIAN {f.total_dian:,.2f}"
            resumen["descuadre"] += 1

    log(f"Verificados con documento  {resumen['ok']}")
    log(f"Descuadres ............... {resumen['descuadre']}")
    log(f"Derivados del reporte .... {resumen['derivado']}")
    log(f"Error de extracción ...... {resumen['error']}")
    return resumen


# ---------------------------------------------------------------------------
# 6. EXPORTACIÓN A EXCEL
# ---------------------------------------------------------------------------

# Salida recortada a pedido de la Dirección Financiera (13-ago-2026):
# solo NIT/Nombre del emisor y los totales de la factura. El CUFE, la fecha
# y el folio NO se muestran aquí, pero siguen viviendo dentro de cada
# objeto Factura durante el proceso (la validación de cuadre y el coloreado
# de filas siguen funcionando igual; solo se dejaron de exportar).
ENCABEZADOS = [
    ("nit_emisor", "NIT Emisor", 14),
    ("nombre_emisor", "Nombre Emisor", 42),
    ("fecha_emision", "Fecha de factura", 16),
    ("numero_factura", "Número de factura", 20),
    ("descripcion", "Descripción", 60),
    ("subtotal", "Subtotal", 18),
    ("base_gravable", "Base gravable", 18),
    ("iva", "IVA", 16),
    ("inc", "INC", 14),
    ("ica", "ICA", 14),
    ("otros_impuestos", "Otros impuestos", 17),
    ("total_impuestos", "Total impuestos", 18),
    ("total_factura", "Total", 18),
]

CAMPOS_NUMERICOS = {
    "subtotal", "base_gravable", "iva", "inc", "ica",
    "otros_impuestos", "total_impuestos", "total_factura",
}

AZUL = "1F3864"
GRIS = "F2F2F2"
ROJO = "FFC7CE"
AMBAR = "FFEB9C"


def _escribir_hoja(ws, filas: list[Factura]) -> None:
    ws.freeze_panes = "A2"
    for i, (_, titulo, ancho) in enumerate(ENCABEZADOS, start=1):
        c = ws.cell(row=1, column=i, value=titulo)
        c.font = Font(bold=True, color="FFFFFF", size=10)
        c.fill = PatternFill("solid", fgColor=AZUL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = ancho
    ws.row_dimensions[1].height = 30

    for r, f in enumerate(filas, start=2):
        datos = asdict(f)
        for i, (campo, _, _) in enumerate(ENCABEZADOS, start=1):
            valor = datos.get(campo)
            c = ws.cell(row=r, column=i, value=valor)
            if campo in CAMPOS_NUMERICOS and valor is not None:
                c.number_format = '#,##0.00'
        estado = f.estado_validacion
        if estado in {"DESCUADRE", "ERROR DE EXTRACCIÓN"}:
            relleno = PatternFill("solid", fgColor=ROJO)
        elif estado == "DERIVADO DEL REPORTE":
            relleno = PatternFill("solid", fgColor=AMBAR)
        else:
            relleno = None
        if relleno:
            for i in range(1, len(ENCABEZADOS) + 1):
                ws.cell(row=r, column=i).fill = relleno

    ws.auto_filter.ref = f"A1:{get_column_letter(len(ENCABEZADOS))}{max(1, len(filas) + 1)}"


def exportar(facturas: dict[str, Factura], salida: str, resumen: dict) -> None:
    print(f"\n[4] Exportando a: {salida}")
    filas = sorted(facturas.values(),
                   key=lambda f: (f.nombre_emisor, f.fecha_emision, f.folio))

    wb = openpyxl.Workbook()

    ws = wb.active
    ws.title = "Consolidado"
    _escribir_hoja(ws, filas)

    excepciones = [f for f in filas
                   if f.estado_validacion in {"DESCUADRE", "ERROR DE EXTRACCIÓN"}]
    ws2 = wb.create_sheet("Excepciones")
    _escribir_hoja(ws2, excepciones)

    ws3 = wb.create_sheet("Resumen")
    ws3.column_dimensions["A"].width = 34
    ws3.column_dimensions["B"].width = 22
    ws3["A1"] = "Resumen de la corrida"
    ws3["A1"].font = Font(bold=True, size=14, color=AZUL)

    total_reportado = sum(f.total_dian for f in filas)
    subtotal = sum(f.subtotal or 0 for f in filas)
    impuestos = sum(f.total_impuestos or 0 for f in filas)

    lineas = [
        ("Fecha de proceso", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("Documentos en el reporte", len(filas)),
        ("", ""),
        ("Verificados con documento", resumen["ok"]),
        ("Descuadres (revisar)", resumen["descuadre"]),
        ("Derivados del reporte", resumen["derivado"]),
        ("Error de extracción", resumen["error"]),
        ("", ""),
        ("Verificados desde XML", sum(1 for f in filas if f.fuente == "XML")),
        ("Verificados desde PDF", sum(1 for f in filas if f.fuente == "PDF")),
        ("", ""),
        ("Subtotal consolidado", subtotal),
        ("Total impuestos", impuestos),
        ("Total reportado por la DIAN", total_reportado),
    ]
    for i, (etiqueta, valor) in enumerate(lineas, start=3):
        ws3.cell(row=i, column=1, value=etiqueta).font = Font(bold=bool(etiqueta))
        c = ws3.cell(row=i, column=2, value=valor)
        if isinstance(valor, float):
            c.number_format = '#,##0.00'

    try:
        wb.save(salida)
    except PermissionError:
        # El archivo está abierto en Excel (u otro programa lo tiene
        # bloqueado). En vez de perder la corrida completa, se guarda con
        # otro nombre para no obligar a repetir todo el proceso.
        alterna = Path(salida).with_stem(
            Path(salida).stem + "_" + datetime.now().strftime("%H%M%S"))
        print(f"  !! '{salida}' está abierto en otro programa (ciérralo antes "
             f"de la próxima corrida). Se guardó como: {alterna.name}")
        wb.save(alterna)
        salida = alterna
    log(f"Hoja 'Consolidado' ...... {len(filas)} filas")
    log(f"Hoja 'Excepciones' ...... {len(excepciones)} filas")


# ---------------------------------------------------------------------------
# MAIN
# ---------------------------------------------------------------------------

def main() -> int:
    ap = argparse.ArgumentParser(
        description="Consolida los totales de la facturación electrónica DIAN.")
    ap.add_argument("--reporte", required=True, help="Excel Rp_Doc del portal DIAN")
    ap.add_argument("--documentos", required=True, help="Carpeta con ZIP/XML/PDF")
    ap.add_argument("--salida", default="consolidado_dian.xlsx", help="Excel de salida")
    ap.add_argument("--grupo", default=None, choices=["Emitido", "Recibido"],
                    help="Filtrar por grupo (por defecto procesa ambos)")
    ap.add_argument("--incluir-todos-los-tipos", action="store_true",
                    help="No excluir nómina ni application response")
    ap.add_argument("--descargar", action="store_true",
                    help="Descargar del portal DIAN lo que falte en la carpeta")
    ap.add_argument("--limite", type=int, default=None,
                    help="Máximo de documentos a descargar (para pruebas)")
    ap.add_argument("--pausa", type=float, default=1.5,
                    help="Segundos entre peticiones al portal (por defecto 1.5)")
    ap.add_argument("--bd", default=None,
                    help="Archivo SQLite donde acumular el histórico")
    args = ap.parse_args()

    print("=" * 64)
    print("  EXTRACTOR DIAN — consolidado de totales por factura")
    print("=" * 64)

    facturas = cargar_reporte(args.reporte, grupo=args.grupo,
                              excluir_tipos=not args.incluir_todos_los_tipos)
    if not facturas:
        print("\nNo hay documentos para procesar. Revisa los filtros.")
        return 1

    # --- Descarga desde el portal (opcional) ---
    if args.descargar:
        print("\n" + "!" * 64)
        print("  AVISO: el portal público de la DIAN está protegido con")
        print("  Cloudflare. Una prueba real confirmó que este modo NO trae")
        print("  la factura -- trae un PDF genérico de la página, sin error")
        print("  visible. Usa el descargue masivo nativo del portal (con")
        print("  firma digital) y coloca los ZIP en la carpeta 'descargas'")
        print("  en su lugar. Continuando de todas formas en 5 segundos...")
        print("!" * 64)
        time.sleep(5)
        from descargador import descargar_lote
        descargar_lote(
            [(f.cufe, f.nit_emisor) for f in facturas.values()],
            carpeta=args.documentos,
            pausa=args.pausa,
            limite=args.limite,
        )

    procesar_documentos(args.documentos, facturas)
    resumen = validar(facturas)
    exportar(facturas, args.salida, resumen)

    # --- Persistencia en la base de datos histórica (opcional) ---
    if args.bd:
        from basedatos import BaseDatos
        print(f"\n[5] Guardando en la base de datos: {args.bd}")
        bd = BaseDatos(args.bd)
        id_lote = bd.abrir_lote(args.reporte, args.grupo)
        nuevos, actualizados = bd.guardar(facturas.values(), id_lote)
        bd.cerrar_lote(
            id_lote,
            documentos=len(facturas), nuevos=nuevos, actualizados=actualizados,
            verificados=resumen["ok"], derivados=resumen["derivado"],
            descuadres=resumen["descuadre"],
        )
        log(f"Lote #{id_lote}")
        log(f"Registros nuevos ........ {nuevos}")
        log(f"Registros actualizados .. {actualizados}")
        log(f"Total histórico en la BD  {bd.total_documentos()}")
        bd.cerrar()

    print("\n" + "=" * 64)
    print("  Proceso terminado.")
    print("=" * 64)
    return 0


if __name__ == "__main__":
    sys.exit(main())
