# -*- coding: utf-8 -*-
"""
DESCARGADOR — obtiene los documentos del portal público de la DIAN
===================================================================

Toma el CUFE (y el NIT del emisor, que sirve de contraseña del PDF), consulta
la página pública del catálogo, descarga el archivo y lo guarda en disco con
el CUFE como nombre.

Diseño pensado para lotes de cientos de documentos:

  * Manifiesto en disco (JSON) -> el proceso es REANUDABLE. Si se cae en el
    documento 500, la siguiente corrida arranca en el 501.
  * Reintentos con espera creciente ante errores de red.
  * Pausa configurable entre peticiones, para no golpear el portal.
  * Nunca vuelve a descargar un documento que ya está en disco.

====================================================================
 DESACTUALIZADO (13-ago-2026) — NO USAR PARA EL LOTE REAL
====================================================================
Prueba en vivo confirmó que el portal público está protegido con Cloudflare
(challenges.cloudflare.com/cdn-cgi/challenge-platform/...): el botón
"Descargar PDF" no es un enlace, dispara una petición que solo se resuelve
tras superar un desafío que el navegador ejecuta en tiempo real. Un script
con `requests` no puede replicar eso — no es un bug de esta implementación,
es una barrera puesta a propósito contra este tipo de automatización.

En la prueba real, las 5 descargas "exitosas" resultaron ser todas el mismo
documento equivocado (la Política de Seguridad de la DIAN, un PDF genérico
de la página), en vez de la factura. Falló en silencio, sin lanzar error.

RUTA VIGENTE: usar el descargue masivo nativo del portal autenticado (con
firma digital), que no pasa por esta consulta pública. Bajar el ZIP ahí,
descomprimirlo en la carpeta `descargas`, y correr extractor_dian.py SIN
`--descargar`. Este módulo se deja en el repositorio por si en el futuro se
quiere retomar con automatización de navegador real (Playwright/Selenium
con perfil no-headless), que sí puede superar el desafío de Cloudflare,
pero es un desarrollo aparte y no forma parte del flujo actual.
"""

from __future__ import annotations

import json
import random
import re
import time
from dataclasses import dataclass
from pathlib import Path

URL_CONSULTA = "https://catalogo-vpfe.dian.gov.co/document/searchqr?documentkey={cufe}"

CABECERAS = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                   "AppleWebKit/537.36 (KHTML, like Gecko) "
                   "Chrome/124.0 Safari/537.36"),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "es-CO,es;q=0.9",
}

# El enlace "Descargar PDF" de la página de consulta. Se buscan varias formas
# porque el portal ha cambiado la ruta en el pasado.
PATRONES_ENLACE = [
    re.compile(r'href=["\']([^"\']*[Dd]ownload[^"\']*[Pp][Dd][Ff][^"\']*)["\']'),
    re.compile(r'href=["\']([^"\']*\.pdf[^"\']*)["\']', re.IGNORECASE),
    re.compile(r'href=["\']([^"\']*[Dd]ocument/[^"\']*[Pp][Dd][Ff][^"\']*)["\']'),
    re.compile(r'window\.open\(["\']([^"\']+)["\']'),
]

PATRON_XML = re.compile(
    r'href=["\']([^"\']*(?:\.xml|[Dd]ownload[^"\']*[Xx][Mm][Ll])[^"\']*)["\']')

BASE = "https://catalogo-vpfe.dian.gov.co"


@dataclass
class Resultado:
    cufe: str
    estado: str          # descargado | ya_existia | no_encontrado | error
    archivo: str = ""
    detalle: str = ""


class Manifiesto:
    """Registro persistente del estado de cada CUFE del lote."""

    def __init__(self, ruta: Path):
        self.ruta = ruta
        self.datos: dict[str, dict] = {}
        if ruta.exists():
            try:
                self.datos = json.loads(ruta.read_text(encoding="utf-8"))
            except json.JSONDecodeError:
                self.datos = {}

    def estado(self, cufe: str) -> str | None:
        reg = self.datos.get(cufe)
        return reg.get("estado") if reg else None

    def registrar(self, r: Resultado) -> None:
        self.datos[r.cufe] = {
            "estado": r.estado,
            "archivo": r.archivo,
            "detalle": r.detalle,
            "fecha": time.strftime("%Y-%m-%d %H:%M:%S"),
        }

    def guardar(self) -> None:
        self.ruta.write_text(
            json.dumps(self.datos, ensure_ascii=False, indent=1), encoding="utf-8")

    def pendientes(self, cufes: list[str]) -> list[str]:
        """Todo lo que no quedó descargado o confirmado como inexistente."""
        terminados = {"descargado", "ya_existia", "no_encontrado"}
        return [c for c in cufes if self.estado(c) not in terminados]


def _absoluta(url: str) -> str:
    if url.startswith("http"):
        return url
    if url.startswith("/"):
        return BASE + url
    return f"{BASE}/{url}"


def _buscar_enlace(html: str, patrones) -> str | None:
    for patron in patrones:
        m = patron.search(html)
        if m:
            return _absoluta(m.group(1))
    return None


def descargar_lote(
    documentos: list[tuple[str, str]],      # [(cufe, nit_emisor), ...]
    carpeta: str,
    pausa: float = 1.5,
    reintentos: int = 3,
    limite: int | None = None,
    tambien_xml: bool = True,
) -> dict[str, Resultado]:
    """
    Descarga los documentos indicados. Devuelve {cufe: Resultado}.

    `pausa` son los segundos entre peticiones (se le suma un jitter aleatorio
    para no generar un patrón perfectamente regular).
    """
    try:
        import requests
    except ImportError:
        raise SystemExit("Falta la librería 'requests'.  pip install requests")

    destino = Path(carpeta)
    destino.mkdir(parents=True, exist_ok=True)
    manifiesto = Manifiesto(destino / "_manifiesto.json")

    cufes = [c for c, _ in documentos]
    pendientes = set(manifiesto.pendientes(cufes))
    cola = [(c, n) for c, n in documentos if c in pendientes]
    if limite:
        cola = cola[:limite]

    print(f"\n[D] Descarga desde el portal DIAN")
    print(f"  En el lote .............. {len(documentos)}")
    print(f"  Ya resueltos ............ {len(documentos) - len(pendientes)}")
    print(f"  A descargar ahora ....... {len(cola)}")

    resultados: dict[str, Resultado] = {}
    sesion = requests.Session()
    sesion.headers.update(CABECERAS)

    for i, (cufe, _nit) in enumerate(cola, start=1):
        archivo_pdf = destino / f"{cufe}.pdf"
        if archivo_pdf.exists() and archivo_pdf.stat().st_size > 1000:
            r = Resultado(cufe, "ya_existia", archivo_pdf.name)
            resultados[cufe] = r
            manifiesto.registrar(r)
            continue

        r = _descargar_uno(sesion, cufe, destino, reintentos, tambien_xml)
        resultados[cufe] = r
        manifiesto.registrar(r)

        if i % 10 == 0 or i == len(cola):
            manifiesto.guardar()
            ok = sum(1 for x in resultados.values() if x.estado == "descargado")
            print(f"  {i}/{len(cola)}  descargados: {ok}", flush=True)

        time.sleep(pausa + random.uniform(0, 0.5))

    manifiesto.guardar()

    conteo: dict[str, int] = {}
    for x in resultados.values():
        conteo[x.estado] = conteo.get(x.estado, 0) + 1
    for estado, n in sorted(conteo.items()):
        print(f"  {estado:<16} {n}")

    return resultados


def _descargar_uno(sesion, cufe: str, destino: Path,
                   reintentos: int, tambien_xml: bool) -> Resultado:
    url = URL_CONSULTA.format(cufe=cufe)
    espera = 2.0

    for intento in range(1, reintentos + 1):
        try:
            resp = sesion.get(url, timeout=45)

            if resp.status_code == 404:
                return Resultado(cufe, "no_encontrado",
                                 detalle="El portal no tiene ese CUFE")
            if resp.status_code == 429:
                time.sleep(espera * 4)
                espera *= 2
                continue
            resp.raise_for_status()

            html = resp.text
            enlace = _buscar_enlace(html, PATRONES_ENLACE)
            if not enlace:
                return Resultado(cufe, "error",
                                 detalle="No se encontró el enlace 'Descargar PDF' "
                                         "en la página (¿cambió el portal?)")

            pdf = sesion.get(enlace, timeout=90)
            pdf.raise_for_status()
            if not pdf.content.startswith(b"%PDF"):
                return Resultado(cufe, "error",
                                 detalle="La respuesta no es un PDF válido")

            ruta = destino / f"{cufe}.pdf"
            ruta.write_bytes(pdf.content)

            # El XML rara vez está en esta página, pero si aparece se guarda:
            # es una fuente mucho más exacta que el PDF.
            if tambien_xml:
                enlace_xml = _buscar_enlace(html, [PATRON_XML])
                if enlace_xml:
                    try:
                        x = sesion.get(enlace_xml, timeout=60)
                        if x.ok and b"<" in x.content[:200]:
                            (destino / f"{cufe}.xml").write_bytes(x.content)
                    except Exception:
                        pass

            return Resultado(cufe, "descargado", ruta.name)

        except Exception as e:
            if intento == reintentos:
                return Resultado(cufe, "error", detalle=f"{type(e).__name__}: {e}")
            time.sleep(espera)
            espera *= 2

    return Resultado(cufe, "error", detalle="Reintentos agotados")
