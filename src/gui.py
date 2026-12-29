import os
import subprocess
import threading
from datetime import date
from pathlib import Path
from tkinter import filedialog, messagebox
import customtkinter as ctk

from src.pipeline import ResultadoPipeline, ejecutar_pipeline

# Configuración visual global: se adapta al modo oscuro/claro de Windows
ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")


class AppReformas(ctk.CTk):
    """Ventana principal de escritorio para Reformas Morales e Hijos."""

    def __init__(self) -> None:
        super().__init__()

        self.title("Reformas Morales e Hijos — Control de Gastos")
        self.geometry("720x620")
        self.minsize(660, 580)

        # Estado interno
        self.ruta_maestro: Path | None = None
        self.carpeta_docs: Path | None = None
        self.ultimo_reporte: Path | None = None
        self.procesando: bool = False

        self._construir_interfaz()

    def _construir_interfaz(self) -> None:
        """Crea y posiciona todos los bloques visuales de la ventana."""
        contenedor = ctk.CTkFrame(self, fg_color="transparent")
        contenedor.pack(fill="both", expand=True, padx=24, pady=20)

        # --- 1. CABECERA ---
        lbl_titulo = ctk.CTkLabel(
            contenedor,
            text="Control Semanal de Gastos de Obra",
            font=ctk.CTkFont(size=22, weight="bold"),
        )
        lbl_titulo.pack(anchor="w")

        lbl_subtitulo = ctk.CTkLabel(
            contenedor,
            text="Reformas Morales e Hijos · Selecciona el presupuesto maestro y la carpeta de la semana.",
            font=ctk.CTkFont(size=13),
            text_color=("gray35", "gray70"),
        )
        lbl_subtitulo.pack(anchor="w", pady=(2, 16))

        # --- 2. TARJETA DE SELECCIÓN DE ENTRADAS ---
        card_entrada = ctk.CTkFrame(contenedor, corner_radius=12)
        card_entrada.pack(fill="x", pady=(0, 14))
        card_entrada.grid_columnconfigure(1, weight=1)

        self.btn_maestro = ctk.CTkButton(
            card_entrada,
            text="1. Seleccionar presupuestos (.xlsx)",
            width=240,
            height=36,
            command=self._seleccionar_maestro,
        )
        self.btn_maestro.grid(row=0, column=0, padx=(16, 12), pady=(16, 10), sticky="w")

        self.lbl_ruta_maestro = ctk.CTkLabel(
            card_entrada,
            text="Ningún archivo seleccionado",
            anchor="w",
            justify="left",
            wraplength=380,
            text_color=("gray45", "gray65"),
        )
        self.lbl_ruta_maestro.grid(row=0, column=1, padx=(0, 16), pady=(16, 10), sticky="ew")

        self.btn_carpeta = ctk.CTkButton(
            card_entrada,
            text="2. Seleccionar carpeta de facturas",
            width=240,
            height=36,
            command=self._seleccionar_carpeta,
        )
        self.btn_carpeta.grid(row=1, column=0, padx=(16, 12), pady=(6, 16), sticky="w")

        self.lbl_ruta_carpeta = ctk.CTkLabel(
            card_entrada,
            text="Ninguna carpeta seleccionada",
            anchor="w",
            justify="left",
            wraplength=380,
            text_color=("gray45", "gray65"),
        )
        self.lbl_ruta_carpeta.grid(row=1, column=1, padx=(0, 16), pady=(6, 16), sticky="ew")

        # --- 3. BOTÓN PRINCIPAL, BARRA DE PROGRESO Y ESTADO ---
        self.btn_generar = ctk.CTkButton(
            contenedor,
            text="Generar resumen",
            height=46,
            font=ctk.CTkFont(size=16, weight="bold"),
            state="disabled",
            command=self._iniciar_procesamiento,
        )
        self.btn_generar.pack(fill="x", pady=(2, 8))

        self.barra_progreso = ctk.CTkProgressBar(contenedor, mode="indeterminate", height=6)

        self.lbl_estado = ctk.CTkLabel(
            contenedor,
            text="Elige ambos elementos para activar el botón.",
            font=ctk.CTkFont(size=12),
            text_color=("gray40", "gray65"),
        )
        self.lbl_estado.pack(anchor="w", pady=(0, 10))

        # --- 4. TARJETA DE RESULTADOS ---
        self.card_resultado = ctk.CTkFrame(contenedor, corner_radius=12)
        self.card_resultado.pack(fill="both", expand=True)

        self._mostrar_placeholder()

    def _limpiar_card_resultado(self) -> None:
        """Elimina los widgets previos del panel de resultados antes de repintarlo."""
        for widget in self.card_resultado.winfo_children():
            widget.destroy()

    def _mostrar_placeholder(self) -> None:
        self._limpiar_card_resultado()
        lbl = ctk.CTkLabel(
            self.card_resultado,
            text="Aquí aparecerá el resumen del proceso, las incidencias detectadas\ny el acceso directo para abrir el Excel generado.",
            font=ctk.CTkFont(size=13),
            text_color=("gray45", "gray65"),
            justify="center",
        )
        lbl.pack(expand=True, padx=20, pady=20)

    def _seleccionar_maestro(self) -> None:
        ruta = filedialog.askopenfilename(
            title="Selecciona el Excel maestro de presupuestos",
            filetypes=[("Archivos Excel", "*.xlsx *.xls")],
        )
        if not ruta:
            return

        self.ruta_maestro = Path(ruta)
        self.lbl_ruta_maestro.configure(
            text=str(self.ruta_maestro),
            text_color=("#1F6AA5", "#60A5FA"),
        )
        self._actualizar_estado_boton()

    def _seleccionar_carpeta(self) -> None:
        ruta = filedialog.askdirectory(
            title="Selecciona la carpeta con las facturas y albaranes de la semana"
        )
        if not ruta:
            return

        self.carpeta_docs = Path(ruta)
        self.lbl_ruta_carpeta.configure(
            text=str(self.carpeta_docs),
            text_color=("#1F6AA5", "#60A5FA"),
        )
        self._actualizar_estado_boton()

    def _actualizar_estado_boton(self) -> None:
        if self.ruta_maestro and self.carpeta_docs and not self.procesando:
            self.btn_generar.configure(state="normal")
            self.lbl_estado.configure(
                text="Todo listo. Pulsa 'Generar resumen' para procesar los documentos.",
                text_color=("#15803D", "#4ADE80"),
            )

    def _set_bloqueo_controles(self, bloqueado: bool) -> None:
        """Bloquea los botones y activa la barra animada mientras trabaja el hilo."""
        self.procesando = bloqueado
        estado = "disabled" if bloqueado else "normal"
        self.btn_maestro.configure(state=estado)
        self.btn_carpeta.configure(state=estado)
        self.btn_generar.configure(
            state=estado,
            text="Procesando documentos..." if bloqueado else "Generar resumen",
        )

        if bloqueado:
            self.barra_progreso.pack(fill="x", pady=(0, 8), before=self.lbl_estado)
            self.barra_progreso.start()
        else:
            self.barra_progreso.stop()
            self.barra_progreso.pack_forget()

    def _iniciar_procesamiento(self) -> None:
        """Lanza el pipeline en un hilo secundario para no congelar la ventana."""
        if not self.ruta_maestro or not self.carpeta_docs or self.procesando:
            return

        nombre_reporte = f"reporte_gastos_semanal_{date.today().isoformat()}.xlsx"
        ruta_salida = self.carpeta_docs.parent / nombre_reporte

        self._set_bloqueo_controles(True)
        self.lbl_estado.configure(
            text="Iniciando proceso...",
            text_color=("#1F6AA5", "#60A5FA"),
        )

        hilo = threading.Thread(
            target=self._ejecutar_en_segundo_plano,
            args=(self.ruta_maestro, self.carpeta_docs, ruta_salida),
            daemon=True,
        )
        hilo.start()

    def _ejecutar_en_segundo_plano(
        self, ruta_maestro: Path, carpeta_docs: Path, ruta_salida: Path
    ) -> None:
        """Corre fuera del hilo visual y envía actualizaciones seguras con self.after."""
        try:
            resultado = ejecutar_pipeline(
                ruta_maestro=ruta_maestro,
                carpeta_docs=carpeta_docs,
                ruta_salida=ruta_salida,
                on_progreso=lambda msg: self.after(0, self._actualizar_progreso, msg),
            )
            self.after(0, self._al_completar, resultado)
        except PermissionError:
            self.after(
                0,
                self._al_fallar,
                f"No se pudo guardar '{ruta_salida.name}' porque está abierto en otro programa.\n"
                "Ciérralo y vuelve a pulsar 'Generar resumen'.",
            )
        except (FileNotFoundError, ValueError) as error:
            self.after(0, self._al_fallar, str(error))
        except Exception as error:
            self.after(0, self._al_fallar, f"Error inesperado al procesar los archivos:\n{error}")

    def _actualizar_progreso(self, mensaje: str) -> None:
        self.lbl_estado.configure(text=mensaje)

    def _al_completar(self, resultado: ResultadoPipeline) -> None:
        """Muestra el cuadro de métricas, alertas visuales y botones para abrir el Excel."""
        self._set_bloqueo_controles(False)
        self.ultimo_reporte = resultado.ruta_salida

        hay_avisos = resultado.incidencias > 0 or resultado.obras_en_alerta > 0
        self.lbl_estado.configure(
            text="Proceso completado con avisos a revisar." if hay_avisos else "Proceso completado sin incidencias.",
            text_color=("#B45309", "#FBBF24") if hay_avisos else ("#15803D", "#4ADE80"),
        )

        self._limpiar_card_resultado()

        # Cabecera del panel de resultados
        lbl_cab = ctk.CTkLabel(
            self.card_resultado,
            text="Resumen de la ejecución",
            font=ctk.CTkFont(size=16, weight="bold"),
        )
        lbl_cab.pack(anchor="w", padx=18, pady=(14, 10))

        # Rejilla de 3 tarjetas de métricas
        grid_metricas = ctk.CTkFrame(self.card_resultado, fg_color="transparent")
        grid_metricas.pack(fill="x", padx=18, pady=(0, 10))
        grid_metricas.grid_columnconfigure((0, 1, 2), weight=1)

        # Métrica 1: Documentos procesados
        self._crear_caja_metrica(
            grid_metricas,
            columna=0,
            titulo="Documentos válidos",
            valor=f"{resultado.gastos_validos} / {resultado.registros_leidos}",
            detalle="Registros imputados",
            color_valor=("#1F6AA5", "#60A5FA"),
        )

        # Métrica 2: Incidencias / duplicados (resaltada en ámbar si > 0)
        color_inc = ("#B45309", "#FBBF24") if resultado.incidencias > 0 else ("#15803D", "#4ADE80")
        borde_inc = ("#D97706", "#F59E0B") if resultado.incidencias > 0 else None
        self._crear_caja_metrica(
            grid_metricas,
            columna=1,
            titulo="Incidencias",
            valor=str(resultado.incidencias),
            detalle=f"{resultado.duplicados} duplicados detectados",
            color_valor=color_inc,
            color_borde=borde_inc,
        )

        # Métrica 3: Obras en alerta presupuestaria (resaltada en rojo si > 0)
        color_alerta = ("#B91C1C", "#F87171") if resultado.obras_en_alerta > 0 else ("#15803D", "#4ADE80")
        borde_alerta = ("#DC2626", "#EF4444") if resultado.obras_en_alerta > 0 else None
        self._crear_caja_metrica(
            grid_metricas,
            columna=2,
            titulo="Obras en alerta",
            valor=str(resultado.obras_en_alerta),
            detalle="Superan el 80% del ppto.",
            color_valor=color_alerta,
            color_borde=borde_alerta,
        )

        # Ruta del archivo generado
        lbl_ruta = ctk.CTkLabel(
            self.card_resultado,
            text=f"Archivo guardado en: {resultado.ruta_salida}",
            font=ctk.CTkFont(size=12),
            text_color=("gray35", "gray70"),
            wraplength=620,
            justify="left",
        )
        lbl_ruta.pack(anchor="w", padx=18, pady=(2, 12))

        # Botones de acción finales
        fila_botones = ctk.CTkFrame(self.card_resultado, fg_color="transparent")
        fila_botones.pack(fill="x", padx=18, pady=(0, 14))

        btn_abrir = ctk.CTkButton(
            fila_botones,
            text="Abrir Excel generado",
            height=38,
            fg_color=("#15803D", "#16A34A"),
            hover_color=("#166534", "#15803D"),
            font=ctk.CTkFont(size=14, weight="bold"),
            command=self._abrir_excel,
        )
        btn_abrir.pack(side="left", fill="x", expand=True, padx=(0, 8))

        btn_carpeta = ctk.CTkButton(
            fila_botones,
            text="Ver en carpeta",
            height=38,
            width=150,
            fg_color=("gray75", "gray30"),
            hover_color=("gray65", "gray40"),
            text_color=("gray10", "gray95"),
            command=self._abrir_carpeta_reporte,
        )
        btn_carpeta.pack(side="right")

    def _crear_caja_metrica(
        self,
        padre: ctk.CTkFrame,
        columna: int,
        titulo: str,
        valor: str,
        detalle: str,
        color_valor: tuple[str, str],
        color_borde: tuple[str, str] | None = None,
    ) -> None:
        caja = ctk.CTkFrame(
            padre,
            corner_radius=10,
            border_width=2 if color_borde else 0,
            border_color=color_borde if color_borde else ("gray80", "gray30"),
        )
        padx = (0, 6) if columna == 0 else ((6, 0) if columna == 2 else (6, 6))
        caja.grid(row=0, column=columna, padx=padx, sticky="nsew")

        ctk.CTkLabel(
            caja,
            text=titulo,
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color=("gray35", "gray70"),
        ).pack(pady=(10, 2))

        ctk.CTkLabel(
            caja,
            text=valor,
            font=ctk.CTkFont(size=24, weight="bold"),
            text_color=color_valor,
        ).pack()

        ctk.CTkLabel(
            caja,
            text=detalle,
            font=ctk.CTkFont(size=11),
            text_color=("gray45", "gray65"),
        ).pack(pady=(2, 10))

    def _al_fallar(self, mensaje: str) -> None:
        """Muestra el error de forma clara y amigable dentro de la tarjeta."""
        self._set_bloqueo_controles(False)
        self.lbl_estado.configure(
            text="No se pudo completar el proceso.",
            text_color=("#B91C1C", "#F87171"),
        )

        self._limpiar_card_resultado()
        ctk.CTkLabel(
            self.card_resultado,
            text="Se ha producido un aviso",
            font=ctk.CTkFont(size=16, weight="bold"),
            text_color=("#B91C1C", "#F87171"),
        ).pack(anchor="w", padx=18, pady=(16, 6))

        ctk.CTkLabel(
            self.card_resultado,
            text=mensaje,
            font=ctk.CTkFont(size=13),
            wraplength=620,
            justify="left",
        ).pack(anchor="w", padx=18, pady=(0, 16))

    def _abrir_excel(self) -> None:
        if not self.ultimo_reporte or not self.ultimo_reporte.exists():
            messagebox.showwarning("Archivo no encontrado", "El archivo Excel ya no existe en esa ruta.")
            return

        try:
            os.startfile(self.ultimo_reporte)  # type: ignore[attr-defined]
        except OSError:
            messagebox.showinfo(
                "Sin visor de Excel instalado",
                "Windows no tiene ningún programa asociado para abrir archivos .xlsx.\n"
                "Se abrirá la carpeta donde se ha guardado para que puedas subirlo a Google Sheets.",
            )
            self._abrir_carpeta_reporte()

    def _abrir_carpeta_reporte(self) -> None:
        if not self.ultimo_reporte or not self.ultimo_reporte.exists():
            return
        subprocess.run(["explorer", "/select,", str(self.ultimo_reporte)], check=False)


def lanzar_app() -> None:
    app = AppReformas()
    app.mainloop()


if __name__ == "__main__":
    lanzar_app()