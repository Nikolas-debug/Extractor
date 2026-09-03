# -*- coding: utf-8 -*-
"""
BASE DE DATOS — almacén histórico en SQLite
============================================

Un solo archivo, sin servidor ni instalación. Guarda el histórico de todos los
meses procesados y evita el problema clásico de "el Excel de la base de datos
que alguien dejó abierto".

Reglas de negocio implementadas:

  * El CUFE es la llave primaria: un documento no puede entrar dos veces,
    ni siquiera si aparece en el reporte de dos meses distintos.
  * La reinserción de un CUFE existente ACTUALIZA la fila (upsert), lo que
    permite reprocesar un mes cuando ya se descargaron los documentos que
    antes faltaban, sin duplicar nada.
  * Cada corrida queda registrada en `lotes` con su origen y sus conteos,
    para poder auditar de dónde salió cada dato.
"""

from __future__ import annotations

import sqlite3
from dataclasses import asdict
from datetime import datetime
from pathlib import Path

# Esquema recortado a pedido de la Dirección Financiera (13-ago-2026):
# solo NIT/Nombre del emisor y los totales de la factura.
#
# El CUFE se conserva como llave primaria aunque no se pidió explícitamente:
# sin él, cada corrida insertaría filas nuevas en lugar de actualizar las
# existentes y la base terminaría llena de duplicados. Es una columna
# puramente técnica -- no se muestra en ningún reporte.
ESQUEMA = """
CREATE TABLE IF NOT EXISTS documentos (
    cufe                TEXT PRIMARY KEY,
    nit_emisor          TEXT,
    nombre_emisor       TEXT,
    fecha_emision       TEXT,
    numero_factura      TEXT,
    descripcion         TEXT,
    subtotal            REAL,
    base_gravable       REAL,
    iva                 REAL,
    inc                 REAL,
    ica                 REAL,
    otros_impuestos     REAL,
    total_impuestos     REAL,
    total_factura       REAL,
    id_lote             INTEGER,
    actualizado         TEXT
);

CREATE INDEX IF NOT EXISTS ix_doc_emisor  ON documentos(nit_emisor);
CREATE INDEX IF NOT EXISTS ix_doc_fecha   ON documentos(fecha_emision);

CREATE TABLE IF NOT EXISTS lotes (
    id_lote         INTEGER PRIMARY KEY AUTOINCREMENT,
    fecha           TEXT,
    archivo_origen  TEXT,
    grupo           TEXT,
    documentos      INTEGER,
    nuevos          INTEGER,
    actualizados    INTEGER,
    verificados     INTEGER,
    derivados       INTEGER,
    descuadres      INTEGER
);
"""

CAMPOS = [
    "cufe", "nit_emisor", "nombre_emisor", "fecha_emision", "numero_factura",
    "descripcion", "subtotal", "base_gravable", "iva", "inc", "ica",
    "otros_impuestos", "total_impuestos", "total_factura",
]


class BaseDatos:
    def __init__(self, ruta: str):
        self.ruta = Path(ruta)
        self.cn = sqlite3.connect(str(self.ruta))
        self.cn.row_factory = sqlite3.Row
        self.cn.executescript(ESQUEMA)
        self.cn.commit()

    # -- ciclo de vida -----------------------------------------------------

    def abrir_lote(self, archivo_origen: str, grupo: str | None) -> int:
        cur = self.cn.execute(
            "INSERT INTO lotes (fecha, archivo_origen, grupo) VALUES (?,?,?)",
            (datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
             Path(archivo_origen).name, grupo or "TODOS"),
        )
        self.cn.commit()
        return cur.lastrowid

    def cerrar_lote(self, id_lote: int, **conteos) -> None:
        campos = ", ".join(f"{k}=?" for k in conteos)
        self.cn.execute(f"UPDATE lotes SET {campos} WHERE id_lote=?",
                        (*conteos.values(), id_lote))
        self.cn.commit()

    # -- escritura ---------------------------------------------------------

    def guardar(self, facturas, id_lote: int) -> tuple[int, int]:
        """Inserta o actualiza. Devuelve (nuevos, actualizados)."""
        existentes = {r[0] for r in self.cn.execute("SELECT cufe FROM documentos")}
        ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        nuevos = actualizados = 0
        filas = []
        for f in facturas:
            d = asdict(f)
            filas.append([d.get(c) for c in CAMPOS] + [id_lote, ahora])
            if f.cufe in existentes:
                actualizados += 1
            else:
                nuevos += 1

        columnas = ", ".join(CAMPOS + ["id_lote", "actualizado"])
        marcas = ", ".join("?" * (len(CAMPOS) + 2))
        self.cn.executemany(
            f"INSERT INTO documentos ({columnas}) VALUES ({marcas}) "
            f"ON CONFLICT(cufe) DO UPDATE SET " +
            ", ".join(f"{c}=excluded.{c}" for c in CAMPOS[1:]) +
            ", id_lote=excluded.id_lote, actualizado=excluded.actualizado",
            filas,
        )
        self.cn.commit()
        return nuevos, actualizados

    # -- consultas ---------------------------------------------------------

    def resumen_por_emisor(self) -> list[sqlite3.Row]:
        """
        Nota: la tabla ya no distingue 'Recibido' de 'Emitido' (ese campo se
        quitó del esquema). Si en algún momento cargas ambos grupos en la
        misma base, este resumen los mezcla bajo el mismo NIT emisor.
        """
        sql = """SELECT nit_emisor, nombre_emisor, COUNT(*) AS documentos,
                        SUM(subtotal) AS subtotal, SUM(iva) AS iva,
                        SUM(total_factura) AS total
                 FROM documentos
                 GROUP BY nit_emisor, nombre_emisor
                 ORDER BY total DESC"""
        return self.cn.execute(sql).fetchall()

    def total_documentos(self) -> int:
        return self.cn.execute("SELECT COUNT(*) FROM documentos").fetchone()[0]

    def cerrar(self) -> None:
        self.cn.close()
