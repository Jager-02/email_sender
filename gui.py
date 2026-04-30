import json
import os
import queue
import smtplib
import threading
import tkinter as tk
from datetime import datetime
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

import pandas as pd
from dotenv import dotenv_values
from PIL import Image, ImageTk

from main import (
    _buscar_estudiante,
    cargar_estudiantes,
    cargar_multiples_excels,
    generar_cuerpo_html,
    generar_tabla_html,
)

# ── Colores ──────────────────────────────────────────────────────────────────
BG = "#f0f4f8"
PANEL = "#ffffff"
HEADER_BG = "#003366"
HEADER_FG = "#ffffff"
ACCENT = "#003366"
BTN_SEND = "#16a34a"
BTN_SEND_ACTIVE = "#15803d"
BTN_PREV = "#2563eb"
BTN_PREV_ACTIVE = "#1d4ed8"
BTN_NEUTRAL = "#64748b"
BTN_NEUTRAL_ACTIVE = "#475569"
LOG_BG = "#0f172a"
LOG_FG = "#e2e8f0"
LOG_OK = "#4ade80"
LOG_WARN = "#fbbf24"
LOG_ERR = "#f87171"
LOG_INFO = "#93c5fd"
BORDER_COLEGIO = "#003366"


def _btn(parent, text, command, bg, active_bg, fg="white", **kwargs):
    kwargs.setdefault("font", ("Segoe UI", 10, "bold"))
    kwargs.setdefault("padx", 14)
    kwargs.setdefault("pady", 7)
    b = tk.Button(
        parent, text=text, command=command,
        bg=bg, activebackground=active_bg,
        fg=fg, activeforeground=fg,
        relief="flat", cursor="hand2",
        **kwargs
    )
    return b


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Notificador Académico — Colegio Mesoamericano")
        self.geometry("800x800")
        self.minsize(700, 720)
        self.configure(bg=BG)
        self.resizable(True, True)

        self.log_queue: queue.Queue = queue.Queue()
        self.sending = False
        self.excel_files: list = []
        self.logo_photo = None

        self._setup_styles()
        self._build_header()
        self._build_files_section()
        self._build_smtp_section()
        self._build_actions()
        self._build_log_section()
        self._build_status_bar()

        self._load_env()
        self._auto_detect_files()
        self.after(100, self._poll_log_queue)

    # ── Estilos ttk ──────────────────────────────────────────────────────────
    def _setup_styles(self):
        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure("TLabelframe", background=PANEL, bordercolor=BORDER_COLEGIO,
                    relief="ridge", borderwidth=2)
        s.configure("TLabelframe.Label",
                    background=PANEL, foreground=BORDER_COLEGIO,
                    font=("Segoe UI", 10, "bold"))
        s.configure("Prog.Horizontal.TProgressbar",
                    troughcolor="#e2e8f0", background=ACCENT, thickness=10)

    # ── Encabezado ────────────────────────────────────────────────────────────
    def _build_header(self):
        hdr = tk.Frame(self, bg=HEADER_BG, pady=12)
        hdr.pack(fill="x")

        # Intentar cargar el logo
        logo_img = None
        logo_path = Path(__file__).parent / "static" / "logo_corto.png"
        if logo_path.exists():
            try:
                img = Image.open(logo_path)
                img.thumbnail((70, 70), Image.Resampling.LANCZOS)
                logo_img = ImageTk.PhotoImage(img)
                self.logo_photo = logo_img
            except Exception:
                pass

        # Frame interior con logo y texto
        inner = tk.Frame(hdr, bg=HEADER_BG)
        inner.pack()

        if logo_img:
            logo_lbl = tk.Label(inner, image=logo_img, bg=HEADER_BG)
            logo_lbl.pack(side="left", padx=(0, 14))

        text_frame = tk.Frame(inner, bg=HEADER_BG)
        text_frame.pack(side="left")
        tk.Label(text_frame, text="Colegio Mesoamericano",
                 bg=HEADER_BG, fg=HEADER_FG,
                 font=("Segoe UI", 16, "bold")).pack(anchor="w")
        tk.Label(text_frame, text="Sistema de Notificación de Tareas Pendientes",
                 bg=HEADER_BG, fg="#93c5fd",
                 font=("Segoe UI", 10)).pack(anchor="w", pady=(2, 0))

    # ── Sección: Archivos ─────────────────────────────────────────────────────
    def _build_files_section(self):
        outer = tk.Frame(self, bg=BG)
        outer.pack(fill="x", padx=16, pady=(14, 0))

        frame = ttk.LabelFrame(outer, text="  Archivos de entrada", padding=(12, 8))
        frame.pack(fill="x")
        frame.columnconfigure(0, weight=1)

        # ── Excel multiarchivo ───────────────────────────────────────────────
        tk.Label(frame, text="Reportes Excel (puedes agregar múltiples archivos):",
                 bg=PANEL, font=("Segoe UI", 9), anchor="w").grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(6, 2))

        list_frame = tk.Frame(frame, bg=PANEL)
        list_frame.grid(row=1, column=0, columnspan=2, sticky="ew")
        list_frame.columnconfigure(0, weight=1)

        self.excel_listbox = tk.Listbox(
            list_frame, height=4, font=("Segoe UI", 8),
            selectmode="extended", relief="solid", borderwidth=1,
            bg="#f8fafc", fg="#1e293b", activestyle="dotbox",
        )
        self.excel_listbox.grid(row=0, column=0, sticky="ew")
        lsb = ttk.Scrollbar(list_frame, orient="vertical",
                             command=self.excel_listbox.yview)
        self.excel_listbox.configure(yscrollcommand=lsb.set)
        lsb.grid(row=0, column=1, sticky="ns")

        self.excel_count_lbl = tk.Label(
            frame, text="0 archivo(s) seleccionado(s)",
            bg=PANEL, fg="#64748b", font=("Segoe UI", 8), anchor="w",
        )
        self.excel_count_lbl.grid(row=2, column=0, sticky="w", pady=(2, 0))

        excel_btn_frame = tk.Frame(frame, bg=PANEL)
        excel_btn_frame.grid(row=2, column=1, sticky="e", pady=(2, 0))
        _btn(excel_btn_frame, "Agregar archivos", self._browse_excel,
             BTN_NEUTRAL, BTN_NEUTRAL_ACTIVE,
             font=("Segoe UI", 9)).pack(side="left", padx=(0, 6))
        _btn(excel_btn_frame, "Limpiar lista", self._clear_excel_files,
             BTN_NEUTRAL, BTN_NEUTRAL_ACTIVE,
             font=("Segoe UI", 9)).pack(side="left")

        # ── JSON ─────────────────────────────────────────────────────────────
        tk.Label(frame, text="Base de datos (estudiantes.json):",
                 bg=PANEL, font=("Segoe UI", 9), anchor="w").grid(
            row=3, column=0, columnspan=2, sticky="w", pady=(10, 2))

        self.json_var = tk.StringVar()
        json_row = tk.Frame(frame, bg=PANEL)
        json_row.grid(row=4, column=0, columnspan=2, sticky="ew")
        json_row.columnconfigure(0, weight=1)
        ttk.Entry(json_row, textvariable=self.json_var,
                  font=("Segoe UI", 9)).grid(
            row=0, column=0, sticky="ew", padx=(0, 6), ipady=4)
        _btn(json_row, "Examinar", self._browse_json,
             BTN_NEUTRAL, BTN_NEUTRAL_ACTIVE,
             font=("Segoe UI", 9)).grid(row=0, column=1, sticky="e")

    # ── Sección: SMTP ─────────────────────────────────────────────────────────
    def _build_smtp_section(self):
        outer = tk.Frame(self, bg=BG)
        outer.pack(fill="x", padx=16, pady=(10, 0))

        frame = ttk.LabelFrame(outer, text="  Configuración SMTP", padding=(12, 8))
        frame.pack(fill="x")

        tk.Label(frame, text="Servidor:", bg=PANEL,
                 font=("Segoe UI", 9)).grid(row=0, column=0, sticky="w", pady=(4, 2))
        self.host_var = tk.StringVar(value="smtp.gmail.com")
        ttk.Entry(frame, textvariable=self.host_var, font=("Segoe UI", 9), width=26).grid(
            row=1, column=0, sticky="ew", padx=(0, 8), ipady=4)

        tk.Label(frame, text="Puerto:", bg=PANEL,
                 font=("Segoe UI", 9)).grid(row=0, column=1, sticky="w")
        self.port_var = tk.StringVar(value="587")
        ttk.Entry(frame, textvariable=self.port_var, font=("Segoe UI", 9), width=6).grid(
            row=1, column=1, sticky="w", padx=(0, 8), ipady=4)

        _btn(frame, "Cargar desde .env", self._load_env,
             BTN_NEUTRAL, BTN_NEUTRAL_ACTIVE,
             font=("Segoe UI", 9)).grid(row=1, column=2, sticky="e", padx=(8, 0))

        tk.Label(frame, text="Usuario (correo remitente):", bg=PANEL,
                 font=("Segoe UI", 9)).grid(row=2, column=0, columnspan=3, sticky="w", pady=(8, 2))
        self.user_var = tk.StringVar()
        ttk.Entry(frame, textvariable=self.user_var, font=("Segoe UI", 9)).grid(
            row=3, column=0, columnspan=3, sticky="ew", ipady=4)

        tk.Label(frame, text="Contraseña de aplicación:", bg=PANEL,
                 font=("Segoe UI", 9)).grid(row=4, column=0, columnspan=3, sticky="w", pady=(8, 2))

        pwd_frame = tk.Frame(frame, bg=PANEL)
        pwd_frame.grid(row=5, column=0, columnspan=3, sticky="ew")
        pwd_frame.columnconfigure(0, weight=1)

        self.pwd_var = tk.StringVar()
        self.pwd_entry = ttk.Entry(pwd_frame, textvariable=self.pwd_var,
                                   font=("Segoe UI", 9), show="●")
        self.pwd_entry.grid(row=0, column=0, sticky="ew", padx=(0, 8), ipady=4)
        self.show_pwd = False
        _btn(pwd_frame, "Mostrar", self._toggle_pwd,
             BTN_NEUTRAL, BTN_NEUTRAL_ACTIVE,
             font=("Segoe UI", 9)).grid(row=0, column=1, sticky="e")

        tk.Label(frame, text="Copia (CC) — coordinadora:", bg=PANEL,
                 font=("Segoe UI", 9)).grid(row=6, column=0, columnspan=3, sticky="w", pady=(8, 2))
        self.cc_var = tk.StringVar()
        ttk.Entry(frame, textvariable=self.cc_var, font=("Segoe UI", 9)).grid(
            row=7, column=0, columnspan=3, sticky="ew", ipady=4)

        frame.columnconfigure(0, weight=1)
        frame.columnconfigure(2, weight=0)

    # ── Botones de acción ─────────────────────────────────────────────────────
    def _build_actions(self):
        frame = tk.Frame(self, bg=BG)
        frame.pack(fill="x", padx=16, pady=12)

        _btn(frame, "Vista Previa", self._preview,
             BTN_PREV, BTN_PREV_ACTIVE, width=18).pack(side="left", padx=(0, 10))
        self.send_btn = _btn(frame, "Enviar Correos", self._send,
                             BTN_SEND, BTN_SEND_ACTIVE, width=18)
        self.send_btn.pack(side="left")

    # ── Log ───────────────────────────────────────────────────────────────────
    def _build_log_section(self):
        outer = tk.Frame(self, bg=BG)
        outer.pack(fill="both", expand=True, padx=16, pady=(0, 4))

        header = tk.Frame(outer, bg=BG)
        header.pack(fill="x", pady=(0, 4))
        tk.Label(header, text="Registro de actividad",
                 bg=BG, fg="#334155",
                 font=("Segoe UI", 10, "bold")).pack(side="left")
        _btn(header, "Limpiar", self._clear_log,
             BTN_NEUTRAL, BTN_NEUTRAL_ACTIVE,
             font=("Segoe UI", 8)).pack(side="right")

        self.log = scrolledtext.ScrolledText(
            outer, bg=LOG_BG, fg=LOG_FG,
            font=("Consolas", 9), state="disabled",
            relief="flat", borderwidth=0,
            insertbackground=LOG_FG, wrap="word",
        )
        self.log.pack(fill="both", expand=True)
        self.log.tag_configure("ok",   foreground=LOG_OK)
        self.log.tag_configure("warn", foreground=LOG_WARN)
        self.log.tag_configure("err",  foreground=LOG_ERR)
        self.log.tag_configure("info", foreground=LOG_INFO)
        self.log.tag_configure("dim",  foreground="#64748b")

    # ── Barra de estado ───────────────────────────────────────────────────────
    def _build_status_bar(self):
        bar = tk.Frame(self, bg=BG)
        bar.pack(fill="x", padx=16, pady=(0, 10))

        self.progress = ttk.Progressbar(bar, style="Prog.Horizontal.TProgressbar",
                                        mode="determinate")
        self.progress.pack(side="left", fill="x", expand=True, padx=(0, 10))

        self.status_lbl = tk.Label(bar, text="Listo", bg=BG,
                                   fg="#64748b", font=("Segoe UI", 9))
        self.status_lbl.pack(side="right")

    # ── Helpers ───────────────────────────────────────────────────────────────
    def _auto_detect_files(self):
        base = Path(__file__).parent
        candidate_excel = base / "tareas.xlsx"
        if candidate_excel.exists():
            self._add_excel_file(str(candidate_excel))
        candidate_json = base / "estudiantes.json"
        if candidate_json.exists():
            self.json_var.set(str(candidate_json))

    def _load_env(self):
        env_path = Path(__file__).parent / ".env"
        if not env_path.exists():
            self._log("INFO  .env no encontrado. Ingresa las credenciales manualmente.", "warn")
            return
        vals = dotenv_values(str(env_path))
        if vals.get("SMTP_HOST"):
            self.host_var.set(vals["SMTP_HOST"])
        if vals.get("SMTP_PORT"):
            self.port_var.set(vals["SMTP_PORT"])
        if vals.get("SMTP_USER"):
            self.user_var.set(vals["SMTP_USER"])
        if vals.get("SMTP_PASSWORD"):
            self.pwd_var.set(vals["SMTP_PASSWORD"])
        self._log("INFO  Credenciales cargadas desde .env", "info")

    def _toggle_pwd(self):
        self.show_pwd = not self.show_pwd
        self.pwd_entry.config(show="" if self.show_pwd else "●")

    def _add_excel_file(self, path):
        if path and path not in self.excel_files:
            self.excel_files.append(path)
            self.excel_listbox.insert("end", Path(path).name)
            self.excel_count_lbl.configure(
                text=f"{len(self.excel_files)} archivo(s) seleccionado(s)"
            )

    def _browse_excel(self):
        paths = filedialog.askopenfilenames(
            title="Seleccionar reportes Excel",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos", "*.*")]
        )
        for path in paths:
            self._add_excel_file(path)

    def _clear_excel_files(self):
        self.excel_files.clear()
        self.excel_listbox.delete(0, "end")
        self.excel_count_lbl.configure(text="0 archivo(s) seleccionado(s)")

    def _browse_json(self):
        path = filedialog.askopenfilename(
            title="Seleccionar base de datos de estudiantes",
            filetypes=[("JSON", "*.json"), ("Todos", "*.*")]
        )
        if path:
            self.json_var.set(path)

    def _clear_log(self):
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")

    def _log(self, msg, tag=None):
        ts = datetime.now().strftime("%H:%M:%S")
        self.log_queue.put((f"[{ts}] {msg}", tag))

    def _poll_log_queue(self):
        while not self.log_queue.empty():
            msg, tag = self.log_queue.get_nowait()
            self.log.configure(state="normal")
            if tag:
                self.log.insert("end", msg + "\n", tag)
            else:
                self.log.insert("end", msg + "\n")
            self.log.see("end")
            self.log.configure(state="disabled")
        self.after(100, self._poll_log_queue)

    def _validate_inputs(self):
        if not self.excel_files:
            messagebox.showerror("Archivos faltantes", "Agrega al menos un archivo Excel.")
            return False
        missing = [p for p in self.excel_files if not Path(p).exists()]
        if missing:
            messagebox.showerror(
                "Archivos no encontrados",
                "No se encontraron:\n" + "\n".join(missing),
            )
            return False
        if not self.json_var.get():
            messagebox.showerror("Archivo faltante", "Selecciona la base de datos JSON.")
            return False
        if not Path(self.json_var.get()).exists():
            messagebox.showerror(
                "Archivo no encontrado", f"No se encontró:\n{self.json_var.get()}"
            )
            return False
        return True

    def _load_data(self):
        por_nombre, por_email = cargar_estudiantes(self.json_var.get())
        df = cargar_multiples_excels(self.excel_files)
        return por_nombre, por_email, df

    # ── Vista Previa ──────────────────────────────────────────────────────────
    def _preview(self):
        if not self._validate_inputs():
            return
        try:
            por_nombre, por_email, df = self._load_data()
        except Exception as e:
            messagebox.showerror("Error al leer archivos", str(e))
            return

        win = tk.Toplevel(self)
        win.title("Vista Previa — Correos a enviar")
        win.geometry("620x480")
        win.configure(bg=PANEL)
        win.grab_set()

        tk.Label(win, text="Vista Previa de Envíos",
                 bg=HEADER_BG, fg=HEADER_FG,
                 font=("Segoe UI", 13, "bold"),
                 pady=12).pack(fill="x")

        info_frame = tk.Frame(win, bg=PANEL, pady=6)
        info_frame.pack(fill="x", padx=16)

        grupos = list(df.groupby("Clave"))
        encontrados = []
        no_encontrados = []
        for clave, grp in grupos:
            nombre_d = grp["Nombre_Completo"].iloc[0]
            info = _buscar_estudiante(por_nombre, por_email, clave, nombre_d)
            if info:
                encontrados.append((clave, grp, info))
            else:
                no_encontrados.append((clave, grp))

        tk.Label(
            info_frame,
            text=(
                f"Archivos: {len(self.excel_files)}   "
                f"Con tareas: {len(grupos)}   "
                f"A enviar: {len(encontrados)}   "
                f"Sin coincidencia: {len(no_encontrados)}"
            ),
            bg=PANEL, fg="#334155", font=("Segoe UI", 9),
        ).pack(anchor="w")

        cols = ("Estudiante", "Grado / Sección", "Tareas", "Cursos", "Email padre")
        tree = ttk.Treeview(win, columns=cols, show="headings", height=14)
        for col in cols:
            tree.heading(col, text=col)
        tree.column("Estudiante", width=160)
        tree.column("Grado / Sección", width=110, anchor="center")
        tree.column("Tareas", width=50, anchor="center")
        tree.column("Cursos", width=130)
        tree.column("Email padre", width=170)

        scrollbar = ttk.Scrollbar(win, orient="vertical", command=tree.yview)
        tree.configure(yscroll=scrollbar.set)

        tree_frame = tk.Frame(win, bg=PANEL)
        tree_frame.pack(fill="both", expand=True, padx=16, pady=8)
        tree.pack(side="left", fill="both", expand=True, in_=tree_frame)
        scrollbar.pack(side="right", fill="y", in_=tree_frame)

        tree.tag_configure("ok",   background="#f0fdf4")
        tree.tag_configure("miss", background="#fff7ed")

        for clave, grp, info in encontrados:
            nombre_d = grp["Nombre_Completo"].iloc[0]
            cursos = (
                ", ".join(grp["Curso"].dropna().unique())
                if "Curso" in grp.columns
                else "—"
            )
            tree.insert("", "end", values=(
                nombre_d,
                f"{info['grado']} {info['seccion']}",
                len(grp),
                cursos or "—",
                info["email_padre"],
            ), tags=("ok",))

        for clave, grp in no_encontrados:
            nombre_d = grp["Nombre_Completo"].iloc[0]
            tree.insert("", "end", values=(
                nombre_d, "No encontrado", len(grp), "—", "—"
            ), tags=("miss",))

        _btn(win, "Cerrar", win.destroy,
             BTN_NEUTRAL, BTN_NEUTRAL_ACTIVE).pack(pady=10)

    # ── Envío ─────────────────────────────────────────────────────────────────
    def _send(self):
        if self.sending:
            return
        if not self._validate_inputs():
            return
        if not self.host_var.get() or not self.user_var.get() or not self.pwd_var.get():
            messagebox.showerror("Credenciales incompletas",
                                 "Completa el servidor SMTP, usuario y contraseña.")
            return

        if not messagebox.askyesno(
            "Confirmar envío",
            "¿Deseas enviar los correos ahora?\n\n"
            "Esta acción enviará correos reales a los padres de familia.",
        ):
            return

        self.sending = True
        self.send_btn.configure(state="disabled", text="Enviando...")
        self.progress["value"] = 0
        self._clear_log()
        threading.Thread(target=self._send_thread, daemon=True).start()

    def _send_thread(self):
        try:
            por_nombre, por_email, df = self._load_data()
        except Exception as e:
            self._log(f"ERR   Error al cargar archivos: {e}", "err")
            self._finish_sending()
            return

        grupos = list(df.groupby("Clave"))
        total = len(grupos)
        enviados = 0
        omitidos = 0

        self._log(
            f"INFO  {len(self.excel_files)} archivo(s) — {total} estudiante(s) con tareas.",
            "info",
        )
        self._log("─" * 52, "dim")

        for idx, (clave, grupo) in enumerate(grupos, 1):
            self.after(0, lambda v=(idx / total * 100): self.progress.configure(value=v))
            self.after(0, lambda t=f"{idx}/{total}": self.status_lbl.configure(text=t))

            nombre_d = grupo["Nombre_Completo"].iloc[0]
            info = _buscar_estudiante(por_nombre, por_email, clave, nombre_d)

            if info is None:
                self._log(f"WARN  '{nombre_d}' ({clave}) no está en JSON — omitido.", "warn")
                omitidos += 1
                continue

            cursos = (
                ", ".join(grupo["Curso"].dropna().unique())
                if "Curso" in grupo.columns
                else ""
            )
            sufijo = f"  [{cursos}]" if cursos else ""
            self._log(f"      {nombre_d}{sufijo} — {len(grupo)} tarea(s)")

            tabla = generar_tabla_html(grupo)
            asunto = (
                f"Colegio Mesoamericano - Tareas Pendientes: "
                f"{nombre_d} - {info['grado']} {info['seccion']}"
            )
            cuerpo = generar_cuerpo_html(
                info["padre_tutor"], nombre_d,
                info["grado"], info["seccion"],
                len(grupo), tabla,
            )

            ok = self._enviar_correo(info["email_padre"], asunto, cuerpo)
            if ok:
                self._log(f"OK    Correo enviado a {info['email_padre']}", "ok")
                enviados += 1
            else:
                omitidos += 1

        self._log("─" * 52, "dim")
        self._log(
            f"INFO  Proceso finalizado — Enviados: {enviados}  |  Con error: {omitidos}",
            "info",
        )
        self.after(0, lambda: self.status_lbl.configure(text=f"Enviados: {enviados} / {total}"))
        self._finish_sending()

    def _finish_sending(self):
        self.sending = False
        self.after(0, lambda: self.send_btn.configure(state="normal", text="Enviar Correos"))

    def _enviar_correo(self, destinatario, asunto, cuerpo_html):
        host = self.host_var.get()
        port = int(self.port_var.get() or 587)
        user = self.user_var.get()
        password = self.pwd_var.get()
        try:
            from pathlib import Path

            msg = MIMEMultipart("related")
            msg_alt = MIMEMultipart("alternative")
            msg.attach(msg_alt)

            msg["Subject"] = asunto
            msg["From"] = user
            msg["To"] = destinatario
            cc = self.cc_var.get().strip()
            if cc:
                msg["Cc"] = cc

            msg_alt.attach(MIMEText(cuerpo_html, "html", "utf-8"))

            if port == 465:
                ctx = smtplib.SMTP_SSL(host, port)
            else:
                ctx = smtplib.SMTP(host, port)
            with ctx as server:
                if port != 465:
                    server.ehlo()
                    server.starttls()
                server.login(user, password)
                recipients = [destinatario] + ([cc] if cc else [])
                server.sendmail(user, recipients, msg.as_string())
            return True
        except smtplib.SMTPAuthenticationError:
            self._log(
                "ERR   Autenticacion fallida. Revisa usuario y contraseña de aplicación.",
                "err",
            )
            return False
        except Exception as e:
            self._log(f"ERR   Fallo al enviar a {destinatario}: {e}", "err")
            return False


if __name__ == "__main__":
    app = App()
    app.mainloop()
