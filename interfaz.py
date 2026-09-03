#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
INTERFAZ — ventana sencilla para el auxiliar contable
========================================================

Envuelve extractor_dian.py y basedatos.py en una ventana con botones, para
no depender de la línea de comandos en el uso diario. Pensada para correrse
con doble clic (o desde el acceso directo que se explica más abajo).

Requiere que extractor_dian.py y basedatos.py estén en la MISMA carpeta que
este archivo, y las mismas librerías ya instaladas:

    pip install openpyxl pdfplumber pikepdf requests

Uso: doble clic sobre este archivo, o desde la terminal:

    python interfaz.py
"""

from __future__ import annotations

import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

import extractor_dian as ext
from basedatos import BaseDatos

TITULO = "Consolidado de Facturación DIAN"


class ColaTexto:
    """Redirige lo que el proceso imprime (print) hacia la caja de texto."""

    def __init__(self, cola: queue.Queue):
        self.cola = cola

    def write(self, texto: str) -> None:
        if texto:
            self.cola.put(texto)

    def flush(self) -> None:
        pass


class Aplicacion(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(TITULO)
        self.geometry("780x640")
        self.minsize(700, 560)

        self.cola_log = queue.Queue()
        self.cola_resultado = queue.Queue()
        self.hilo: threading.Thread | None = None
        self.ultima_salida: str | None = None

        self._construir_interfaz()
        self.after(150, self._revisar_colas)

    # -- construcción de la ventana -----------------------------------

    def _construir_interfaz(self) -> None:
        pad = {"padx": 10, "pady": 5}

        marco = ttk.Frame(self, padding=16)
        marco.pack(fill="both", expand=True)

        ttk.Label(
            marco, text=TITULO, font=("Segoe UI", 15, "bold")
        ).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 14))

        # 1. Reporte
        ttk.Label(marco, text="1.  Reporte DIAN (el Excel exportado del portal, ej. Rp_Doc):").grid(
            row=1, column=0, columnspan=3, sticky="w")
        self.var_reporte = tk.StringVar()
        ttk.Entry(marco, textvariable=self.var_reporte).grid(
            row=2, column=0, columnspan=2, sticky="we", **pad)
        ttk.Button(marco, text="Examinar...", command=self._elegir_reporte).grid(
            row=2, column=2, sticky="we", **pad)

        # 2. Carpeta de documentos
        ttk.Label(
            marco,
            text="2.  Carpeta con los documentos descargados (PDF / XML / ZIP):"
        ).grid(row=3, column=0, columnspan=3, sticky="w")
        self.var_documentos = tk.StringVar(value=str(Path.cwd() / "descargas"))
        ttk.Entry(marco, textvariable=self.var_documentos).grid(
            row=4, column=0, columnspan=2, sticky="we", **pad)
        ttk.Button(marco, text="Examinar...", command=self._elegir_carpeta).grid(
            row=4, column=2, sticky="we", **pad)

        # 3. Grupo
        ttk.Label(marco, text="3.  Grupo a procesar:").grid(row=5, column=0, sticky="w", **pad)
        self.var_grupo = tk.StringVar(value="Recibido")
        ttk.Combobox(
            marco, textvariable=self.var_grupo,
            values=["Recibido", "Emitido", "Todos"], state="readonly", width=16,
        ).grid(row=5, column=1, sticky="w", **pad)

        # 4. Salida
        ttk.Label(marco, text="4.  Guardar el consolidado como:").grid(
            row=6, column=0, columnspan=3, sticky="w")
        nombre_defecto = f"Consolidado DIAN {datetime.now().strftime('%Y-%m-%d')}.xlsx"
        self.var_salida = tk.StringVar(value=str(Path.cwd() / nombre_defecto))
        ttk.Entry(marco, textvariable=self.var_salida).grid(
            row=7, column=0, columnspan=2, sticky="we", **pad)
        ttk.Button(marco, text="Guardar como...", command=self._elegir_salida).grid(
            row=7, column=2, sticky="we", **pad)

        # 5. Base de datos histórica
        self.var_usar_bd = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            marco, text="5.  Guardar también el histórico en la base de datos",
            variable=self.var_usar_bd, command=self._alternar_bd,
        ).grid(row=8, column=0, columnspan=3, sticky="w", pady=(12, 0))
        self.var_bd = tk.StringVar(value=str(Path.cwd() / "dian.sqlite"))
        self.entry_bd = ttk.Entry(marco, textvariable=self.var_bd)
        self.entry_bd.grid(row=9, column=0, columnspan=2, sticky="we", **pad)
        self.btn_bd = ttk.Button(marco, text="Examinar...", command=self._elegir_bd)
        self.btn_bd.grid(row=9, column=2, sticky="we", **pad)

        # Botón principal
        self.btn_procesar = ttk.Button(
            marco, text="  Generar consolidado  ", command=self._iniciar_proceso)
        self.btn_procesar.grid(row=10, column=0, columnspan=2, pady=(18, 4), sticky="w")

        self.btn_abrir_carpeta = ttk.Button(
            marco, text="Abrir carpeta del resultado",
            command=self._abrir_carpeta_resultado, state="disabled")
        self.btn_abrir_carpeta.grid(row=10, column=2, pady=(18, 4), sticky="we")

        self.barra = ttk.Progressbar(marco, mode="indeterminate")
        self.barra.grid(row=11, column=0, columnspan=3, sticky="we", pady=(0, 10))

        # Registro del proceso
        ttk.Label(marco, text="Registro del proceso:").grid(
            row=12, column=0, columnspan=3, sticky="w")
        self.texto_log = scrolledtext.ScrolledText(
            marco, height=16, state="disabled", font=("Consolas", 9), wrap="word")
        self.texto_log.grid(row=13, column=0, columnspan=3, sticky="nsew", pady=(4, 0))

        marco.columnconfigure(0, weight=1)
        marco.columnconfigure(1, weight=1)
        marco.rowconfigure(13, weight=1)

        self.var_estado = tk.StringVar(value="Listo.")
        ttk.Label(self, textvariable=self.var_estado, anchor="w", relief="sunken").pack(
            fill="x", side="bottom")

    # -- selección de archivos -----------------------------------------

    def _elegir_reporte(self) -> None:
        ruta = filedialog.askopenfilename(
            title="Selecciona el reporte DIAN", filetypes=[("Excel", "*.xlsx")])
        if ruta:
            self.var_reporte.set(ruta)

    def _elegir_carpeta(self) -> None:
        ruta = filedialog.askdirectory(title="Selecciona la carpeta de documentos")
        if ruta:
            self.var_documentos.set(ruta)

    def _elegir_salida(self) -> None:
        ruta = filedialog.asksaveasfilename(
            title="Guardar consolidado como", defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=Path(self.var_salida.get()).name,
        )
        if ruta:
            self.var_salida.set(ruta)

    def _elegir_bd(self) -> None:
        ruta = filedialog.asksaveasfilename(
            title="Base de datos histórica", defaultextension=".sqlite",
            filetypes=[("Base de datos SQLite", "*.sqlite")],
            initialfile=Path(self.var_bd.get()).name,
        )
        if ruta:
            self.var_bd.set(ruta)

    def _alternar_bd(self) -> None:
        estado = "normal" if self.var_usar_bd.get() else "disabled"
        self.entry_bd.configure(state=estado)
        self.btn_bd.configure(state=estado)

    # -- registro de progreso -------------------------------------------

    def _agregar_log(self, texto: str) -> None:
        self.texto_log.configure(state="normal")
        self.texto_log.insert("end", texto)
        self.texto_log.see("end")
        self.texto_log.configure(state="disabled")

    def _revisar_colas(self) -> None:
        try:
            while True:
                self._agregar_log(self.cola_log.get_nowait())
        except queue.Empty:
            pass
        try:
            resultado = self.cola_resultado.get_nowait()
        except queue.Empty:
            resultado = None
        if resultado is not None:
            self._proceso_terminado(resultado)
        self.after(150, self._revisar_colas)

    # -- proceso principal ------------------------------------------------

    def _iniciar_proceso(self) -> None:
        reporte = self.var_reporte.get().strip()
        documentos = self.var_documentos.get().strip()
        salida = self.var_salida.get().strip()
        grupo_ui = self.var_grupo.get()
        grupo = None if grupo_ui == "Todos" else grupo_ui
        bd_ruta = self.var_bd.get().strip() if self.var_usar_bd.get() else None

        if not reporte or not Path(reporte).is_file():
            messagebox.showerror(
                "Falta el reporte",
                "Selecciona primero el archivo Excel del reporte DIAN (paso 1).")
            return
        if not salida:
            messagebox.showerror(
                "Falta el destino", "Indica dónde guardar el consolidado (paso 4).")
            return

        try:
            Path(documentos).mkdir(parents=True, exist_ok=True)
        except OSError as e:
            messagebox.showerror("Carpeta inválida", f"No se pudo usar esa carpeta:\n{e}")
            return

        self.btn_procesar.configure(state="disabled")
        self.btn_abrir_carpeta.configure(state="disabled")
        self.var_estado.set("Procesando... esto puede tardar unos minutos con lotes grandes.")
        self.barra.start(12)
        self.texto_log.configure(state="normal")
        self.texto_log.delete("1.0", "end")
        self.texto_log.configure(state="disabled")

        self.hilo = threading.Thread(
            target=self._procesar_en_hilo,
            args=(reporte, documentos, salida, grupo, bd_ruta),
            daemon=True,
        )
        self.hilo.start()

    def _procesar_en_hilo(self, reporte, documentos, salida, grupo, bd_ruta) -> None:
        """Corre en un hilo aparte para que la ventana no se congele."""
        stdout_original = sys.stdout
        sys.stdout = ColaTexto(self.cola_log)
        resultado = {"ok": False, "mensaje": ""}
        try:
            facturas = ext.cargar_reporte(reporte, grupo=grupo)
            if not facturas:
                resultado["mensaje"] = (
                    "No se encontraron documentos para procesar con esos filtros. "
                    "Revisa que el archivo y el grupo elegido sean los correctos.")
            else:
                ext.procesar_documentos(documentos, facturas)
                resumen = ext.validar(facturas)
                ext.exportar(facturas, salida, resumen)

                if bd_ruta:
                    bd = BaseDatos(bd_ruta)
                    id_lote = bd.abrir_lote(reporte, grupo)
                    nuevos, actualizados = bd.guardar(facturas.values(), id_lote)
                    bd.cerrar_lote(
                        id_lote, documentos=len(facturas), nuevos=nuevos,
                        actualizados=actualizados, verificados=resumen["ok"],
                        derivados=resumen["derivado"], descuadres=resumen["descuadre"],
                    )
                    bd.cerrar()

                resultado.update(ok=True, resumen=resumen, total=len(facturas), salida=salida)
        except Exception as e:  # cualquier fallo queda visible en la ventana, no en la terminal
            resultado["mensaje"] = f"Ocurrió un error inesperado:\n\n{e}"
        finally:
            sys.stdout = stdout_original
            self.cola_resultado.put(resultado)

    def _proceso_terminado(self, resultado: dict) -> None:
        self.barra.stop()
        self.btn_procesar.configure(state="normal")

        if resultado.get("ok"):
            r = resultado["resumen"]
            self.ultima_salida = resultado.get("salida")
            self.btn_abrir_carpeta.configure(state="normal")
            self.var_estado.set(f"Completado: {resultado['total']} facturas procesadas.")
            messagebox.showinfo(
                "Proceso terminado",
                f"Se procesaron {resultado['total']} facturas.\n\n"
                f"Verificadas con documento:  {r['ok']}\n"
                f"Derivadas del reporte:        {r['derivado']}\n"
                f"Descuadres (revisar):         {r['descuadre']}\n"
                f"Errores de extracción:        {r['error']}\n\n"
                "El archivo Excel ya está listo."
            )
        else:
            self.var_estado.set("Terminado con problemas — revisa el mensaje.")
            messagebox.showerror(
                "No se pudo completar",
                resultado.get("mensaje", "Ocurrió un error desconocido."))

    def _abrir_carpeta_resultado(self) -> None:
        if not self.ultima_salida:
            return
        carpeta = Path(self.ultima_salida).resolve().parent
        if hasattr(os, "startfile"):
            os.startfile(carpeta)  # Windows -- el caso normal de uso
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(carpeta)])
        else:
            subprocess.Popen(["xdg-open", str(carpeta)])


if __name__ == "__main__":
    app = Aplicacion()
    app.mainloop()
