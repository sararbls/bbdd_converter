import sys
import os
import re
import threading
import pandas as pd

from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QFileDialog, QTextEdit, QFrame, QSizePolicy
)
from PyQt6.QtCore import Qt, QThread, pyqtSignal, QObject
from PyQt6.QtGui import QFont, QColor, QTextCharFormat, QTextCursor, QDragEnterEvent, QDropEvent, QIcon

import main as core

# ── Paleta ────────────────────────────────────────────────────────────────────
C_DARK   = "#4d4d4d"
C_BLUE   = "#01a5dd"
C_LIGHT  = "#8fd0e1"
C_MID    = "#51bcdf"
C_BG     = "#f7fafb"
C_WHITE  = "#ffffff"
C_BORDER = "#dde8ec"
C_TEXT   = "#2a2a2a"
C_MUTED  = "#8a9ba8"
C_OK     = "#1db87a"
C_WARN   = "#e0a000"
C_ERR    = "#d94040"

QSS = f"""
QMainWindow, QWidget#root {{
    background: {C_BG};
}}
QLabel#title {{
    color: {C_BLUE};
    font-size: 22px;
    font-weight: 700;
    letter-spacing: 1px;
}}
QLabel#subtitle {{
    color: {C_MUTED};
    font-size: 12px;
}}
QFrame#card {{
    background: {C_WHITE};
    border: 1.5px solid {C_BORDER};
    border-radius: 12px;
}}
QLabel#section {{
    color: {C_DARK};
    font-size: 11px;
    font-weight: 600;
    letter-spacing: 1.5px;
    text-transform: uppercase;
}}
QLabel#fileLabel {{
    color: {C_TEXT};
    font-size: 13px;
    padding: 10px 14px;
    background: {C_BG};
    border: 1.5px dashed {C_BORDER};
    border-radius: 8px;
}}
QLabel#fileLabel[hasFile=true] {{
    border-color: {C_BLUE};
    color: {C_BLUE};
    background: #eef8fd;
}}
QPushButton#btnBrowse {{
    background: {C_BLUE};
    color: {C_WHITE};
    border: none;
    border-radius: 8px;
    padding: 10px 22px;
    font-size: 13px;
    font-weight: 600;
}}
QPushButton#btnBrowse:hover {{
    background: {C_MID};
}}
QPushButton#btnBrowse:pressed {{
    background: {C_LIGHT};
}}
QPushButton#btnRun {{
    background: {C_BLUE};
    color: {C_WHITE};
    border: none;
    border-radius: 10px;
    padding: 13px 0;
    font-size: 14px;
    font-weight: 700;
    letter-spacing: 0.5px;
}}
QPushButton#btnRun:hover {{
    background: {C_MID};
}}
QPushButton#btnRun:pressed {{
    background: {C_LIGHT};
}}
QPushButton#btnRun:disabled {{
    background: {C_BORDER};
    color: {C_MUTED};
}}
QPushButton#btnOpen {{
    background: transparent;
    color: {C_BLUE};
    border: 1.5px solid {C_BLUE};
    border-radius: 8px;
    padding: 8px 18px;
    font-size: 12px;
    font-weight: 600;
}}
QPushButton#btnOpen:hover {{
    background: #eef8fd;
}}
QTextEdit#log {{
    background: #1e2428;
    color: #c9d6df;
    border: none;
    border-radius: 10px;
    padding: 12px;
    font-family: "Consolas", "Courier New", monospace;
    font-size: 12px;
    selection-background-color: {C_BLUE};
}}
QFrame#infoRow {{
    background: #eef8fd;
    border: 1px solid {C_LIGHT};
    border-radius: 8px;
}}
QLabel#infoKey {{
    color: {C_MUTED};
    font-size: 11px;
    font-weight: 600;
    letter-spacing: 1px;
}}
QLabel#infoVal {{
    color: {C_TEXT};
    font-size: 12px;
    font-weight: 500;
}}
QLabel#statusOk  {{ color: {C_OK};   font-size: 12px; font-weight: 600; }}
QLabel#statusErr {{ color: {C_ERR};  font-size: 12px; font-weight: 600; }}
QLabel#statusRun {{ color: {C_BLUE}; font-size: 12px; font-weight: 600; }}
"""


# ── Worker thread ──────────────────────────────────────────────────────────────
class Worker(QObject):
    log     = pyqtSignal(str, str)   # (message, level: ok|warn|err|info)
    done    = pyqtSignal(int, int)   # (generados, omitidas)
    error   = pyqtSignal(str)

    def __init__(self, input_path):
        super().__init__()
        self.input_path = input_path

    def run(self):
        try:
            path = self.input_path
            output_dir = os.path.dirname(os.path.abspath(path))

            xl = pd.ExcelFile(path)
            empresa = core.extraer_empresa(path)

            self.log.emit(f"Empresa detectada: {empresa}", "ok")
            self.log.emit(f"Hojas encontradas: {', '.join(xl.sheet_names)}", "info")
            self.log.emit("", "info")

            generados = 0
            omitidas  = 0

            for hoja in xl.sheet_names:
                df = xl.parse(hoja, dtype=str)
                df_out, col_nombre, col_email = core.procesar_hoja(df, empresa)

                if df_out is None:
                    self.log.emit(f"⚠  Hoja '{hoja}': sin columnas Nombre/Email — omitida", "warn")
                    omitidas += 1
                    continue

                nombre_seguro = re.sub(r'[\\/*?:"<>|]', '_', f"{hoja}_{empresa}")
                out_path = os.path.join(output_dir, f"{nombre_seguro}.xlsx")
                df_out.to_excel(out_path, index=False, engine='openpyxl')

                self.log.emit(f"✓  Hoja '{hoja}'", "ok")
                self.log.emit(f"   Nombre → '{col_nombre}'  |  Email → '{col_email}'", "info")
                self.log.emit(f"   {len(df_out)} registros  →  {os.path.basename(out_path)}", "info")
                self.log.emit("", "info")
                generados += 1

            self.done.emit(generados, omitidas)

        except Exception as e:
            self.error.emit(str(e))


# ── Ventana principal ──────────────────────────────────────────────────────────
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("BBDD Converter")
        self.setMinimumSize(680, 700)
        self.resize(720, 780)
        self.input_path = None
        self.output_dir = None
        self._build_ui()
        self.setAcceptDrops(True)

    def _build_ui(self):
        root = QWidget()
        root.setObjectName("root")
        self.setCentralWidget(root)
        layout = QVBoxLayout(root)
        layout.setContentsMargins(32, 28, 32, 28)
        layout.setSpacing(20)

        # ── Header ──
        header = QVBoxLayout()
        header.setSpacing(4)
        title = QLabel("BBDD Converter")
        title.setObjectName("title")
        subtitle = QLabel("Transforma archivos BBDD [Empresa].xlsx en outputs listos para importar")
        subtitle.setObjectName("subtitle")
        header.addWidget(title)
        header.addWidget(subtitle)
        layout.addLayout(header)

        # ── Card: archivo ──
        file_card = QFrame()
        file_card.setObjectName("card")
        file_layout = QVBoxLayout(file_card)
        file_layout.setContentsMargins(20, 18, 20, 18)
        file_layout.setSpacing(12)

        sec1 = QLabel("ARCHIVO DE ENTRADA")
        sec1.setObjectName("section")
        file_layout.addWidget(sec1)

        self.file_label = QLabel("Arrastra aquí tu archivo  ·  o pulsa Examinar")
        self.file_label.setObjectName("fileLabel")
        self.file_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.file_label.setMinimumHeight(52)
        file_layout.addWidget(self.file_label)

        browse_row = QHBoxLayout()
        browse_row.addStretch()
        self.btn_browse = QPushButton("Examinar archivo")
        self.btn_browse.setObjectName("btnBrowse")
        self.btn_browse.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_browse.clicked.connect(self._browse)
        browse_row.addWidget(self.btn_browse)
        file_layout.addLayout(browse_row)

        layout.addWidget(file_card)

        # ── Card: info ──
        self.info_card = QFrame()
        self.info_card.setObjectName("card")
        self.info_card.setVisible(False)
        info_layout = QVBoxLayout(self.info_card)
        info_layout.setContentsMargins(20, 18, 20, 18)
        info_layout.setSpacing(10)

        sec2 = QLabel("INFORMACIÓN DETECTADA")
        sec2.setObjectName("section")
        info_layout.addWidget(sec2)

        self.info_empresa  = self._info_row("EMPRESA", "—")
        self.info_hojas    = self._info_row("HOJAS", "—")
        self.info_columnas = self._info_row("COLUMNAS ESPERADAS", "Nombre  ·  Email / Correo")
        self.info_output   = self._info_row("SE GUARDARÁ EN", "—")

        info_layout.addWidget(self.info_empresa[0])
        info_layout.addWidget(self.info_hojas[0])
        info_layout.addWidget(self.info_columnas[0])
        info_layout.addWidget(self.info_output[0])

        layout.addWidget(self.info_card)

        # ── Log ──
        log_label = QLabel("LOG DE PROCESO")
        log_label.setObjectName("section")
        layout.addWidget(log_label)

        self.log_box = QTextEdit()
        self.log_box.setObjectName("log")
        self.log_box.setReadOnly(True)
        self.log_box.setMinimumHeight(180)
        layout.addWidget(self.log_box)

        # ── Botones inferiores ──
        bottom = QHBoxLayout()
        self.status_label = QLabel("")
        bottom.addWidget(self.status_label)
        bottom.addStretch()

        self.btn_open = QPushButton("Abrir carpeta")
        self.btn_open.setObjectName("btnOpen")
        self.btn_open.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_open.setVisible(False)
        self.btn_open.clicked.connect(self._open_folder)
        bottom.addWidget(self.btn_open)

        layout.addLayout(bottom)

        self.btn_run = QPushButton("Procesar archivo")
        self.btn_run.setObjectName("btnRun")
        self.btn_run.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_run.setEnabled(False)
        self.btn_run.clicked.connect(self._run)
        layout.addWidget(self.btn_run)

    def _info_row(self, key, val):
        frame = QFrame()
        frame.setObjectName("infoRow")
        row = QHBoxLayout(frame)
        row.setContentsMargins(14, 8, 14, 8)
        lbl_key = QLabel(key)
        lbl_key.setObjectName("infoKey")
        lbl_key.setFixedWidth(160)
        lbl_val = QLabel(val)
        lbl_val.setObjectName("infoVal")
        lbl_val.setWordWrap(True)
        row.addWidget(lbl_key)
        row.addWidget(lbl_val, 1)
        return frame, lbl_val

    # ── Drag & Drop ──
    def dragEnterEvent(self, e: QDragEnterEvent):
        if e.mimeData().hasUrls():
            urls = e.mimeData().urls()
            if urls and urls[0].toLocalFile().endswith('.xlsx'):
                e.acceptProposedAction()

    def dropEvent(self, e: QDropEvent):
        path = e.mimeData().urls()[0].toLocalFile()
        self._load_file(path)

    def _browse(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Seleccionar archivo BBDD", "",
            "Excel (*.xlsx)"
        )
        if path:
            self._load_file(path)

    def _load_file(self, path):
        self.input_path = path
        self.output_dir = os.path.dirname(os.path.abspath(path))

        short = os.path.basename(path)
        self.file_label.setText(f"📄  {short}")
        self.file_label.setProperty("hasFile", True)
        self.file_label.style().unpolish(self.file_label)
        self.file_label.style().polish(self.file_label)

        # Analizar archivo
        try:
            xl = pd.ExcelFile(path)
            empresa = core.extraer_empresa(path)
            hojas   = xl.sheet_names

            self.info_empresa[1].setText(empresa)
            self.info_hojas[1].setText(f"{len(hojas)} hoja{'s' if len(hojas)!=1 else ''}:  " + "  ·  ".join(hojas))

            outputs = []
            for h in hojas:
                nombre_seguro = re.sub(r'[\\/*?:"<>|]', '_', f"{h}_{empresa}")
                outputs.append(f"{nombre_seguro}.xlsx")
            self.info_output[1].setText(self.output_dir + "\n" + "  ·  ".join(outputs))

            self.info_card.setVisible(True)
            self.btn_run.setEnabled(True)
            self._log("Archivo cargado correctamente. Pulsa «Procesar archivo» para continuar.", "ok")

        except Exception as e:
            self._log(f"Error al leer el archivo: {e}", "err")

    def _log(self, msg, level="info"):
        colors = {
            "ok":   C_OK,
            "warn": C_WARN,
            "err":  C_ERR,
            "info": "#c9d6df",
        }
        color = colors.get(level, "#c9d6df")
        cursor = self.log_box.textCursor()
        cursor.movePosition(QTextCursor.MoveOperation.End)
        fmt = QTextCharFormat()
        fmt.setForeground(QColor(color))
        cursor.setCharFormat(fmt)
        cursor.insertText(msg + "\n")
        self.log_box.setTextCursor(cursor)
        self.log_box.ensureCursorVisible()

    def _run(self):
        if not self.input_path:
            return
        self.btn_run.setEnabled(False)
        self.btn_browse.setEnabled(False)
        self.btn_open.setVisible(False)
        self.log_box.clear()
        self.status_label.setObjectName("statusRun")
        self.status_label.setText("Procesando…")
        self._refresh_label(self.status_label)

        self._log(f"Iniciando procesado de: {os.path.basename(self.input_path)}", "info")
        self._log("─" * 50, "info")

        self.thread = QThread()
        self.worker = Worker(self.input_path)
        self.worker.moveToThread(self.thread)
        self.thread.started.connect(self.worker.run)
        self.worker.log.connect(self._log)
        self.worker.done.connect(self._on_done)
        self.worker.error.connect(self._on_error)
        self.worker.done.connect(self.thread.quit)
        self.worker.error.connect(self.thread.quit)
        self.thread.start()

    def _on_done(self, generados, omitidas):
        self._log("─" * 50, "info")
        self._log(f"✓  Proceso completado: {generados} archivo(s) generado(s)", "ok")
        if omitidas:
            self._log(f"⚠  {omitidas} hoja(s) omitida(s) por falta de columnas", "warn")

        self.status_label.setObjectName("statusOk")
        self.status_label.setText(f"✓  {generados} archivo(s) generado(s)")
        self._refresh_label(self.status_label)

        self.btn_run.setEnabled(True)
        self.btn_browse.setEnabled(True)
        self.btn_open.setVisible(True)

    def _on_error(self, msg):
        self._log(f"✗  Error: {msg}", "err")
        self.status_label.setObjectName("statusErr")
        self.status_label.setText("✗  Error al procesar")
        self._refresh_label(self.status_label)
        self.btn_run.setEnabled(True)
        self.btn_browse.setEnabled(True)

    def _open_folder(self):
        if self.output_dir:
            import subprocess, platform
            if platform.system() == "Windows":
                os.startfile(self.output_dir)
            elif platform.system() == "Darwin":
                subprocess.Popen(["open", self.output_dir])
            else:
                subprocess.Popen(["xdg-open", self.output_dir])

    def _refresh_label(self, label):
        label.style().unpolish(label)
        label.style().polish(label)


def main():
    app = QApplication(sys.argv)
    app.setStyleSheet(QSS)
    font = QFont("Segoe UI", 10)
    app.setFont(font)
    icon_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "bbdd_converter.ico")
    if os.path.exists(icon_path):
        app.setWindowIcon(QIcon(icon_path))
    win = MainWindow()
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
