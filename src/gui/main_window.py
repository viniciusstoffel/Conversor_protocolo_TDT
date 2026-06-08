from pathlib import Path

from PySide6.QtCore import QThread, Signal
from PySide6.QtWidgets import (
    QApplication,
    QButtonGroup,
    QFileDialog,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QRadioButton,
    QVBoxLayout,
    QWidget,
)

from src.converters.converter_engine import convert


class ConvertWorker(QThread):
    progress = Signal(str)
    finished = Signal(bool, str, object)

    def __init__(self, source_path, dest_path, conversion_type):
        super().__init__()
        self.source_path = source_path
        self.dest_path = dest_path
        self.conversion_type = conversion_type

    def run(self):
        def callback(msg):
            self.progress.emit(msg)
            QApplication.processEvents()

        success, message, log_file = convert(
            self.source_path,
            self.dest_path,
            self.conversion_type,
            progress_callback=callback,
        )
        self.finished.emit(success, message, log_file)


class MainWindow(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Conversor IEC104 ↔ DNP3")
        self.setMinimumSize(600, 450)
        self.worker = None
        self._setup_ui()

    def _setup_ui(self):
        layout = QVBoxLayout(self)

        conv_group = QGroupBox("Tipo de Conversão")
        conv_layout = QHBoxLayout(conv_group)

        self.radio_iec_to_dnp = QRadioButton("Converter para DNP3")
        self.radio_dnp_to_iec = QRadioButton("Converter para IEC104")
        self.radio_iec_to_dnp.setChecked(True)

        self.radio_group = QButtonGroup(self)
        self.radio_group.addButton(self.radio_iec_to_dnp)
        self.radio_group.addButton(self.radio_dnp_to_iec)

        conv_layout.addWidget(self.radio_iec_to_dnp)
        conv_layout.addWidget(self.radio_dnp_to_iec)
        layout.addWidget(conv_group)

        file_group = QGroupBox("Arquivos")
        file_layout = QVBoxLayout(file_group)

        src_layout = QHBoxLayout()
        src_layout.addWidget(QLabel("Arquivo origem:"))
        self.src_path_edit = QLineEdit()
        self.src_path_edit.setPlaceholderText("Selecione o arquivo XLSX de origem...")
        src_layout.addWidget(self.src_path_edit)
        self.src_browse_btn = QPushButton("Selecionar")
        self.src_browse_btn.clicked.connect(self._browse_source)
        src_layout.addWidget(self.src_browse_btn)
        file_layout.addLayout(src_layout)

        dst_layout = QHBoxLayout()
        dst_layout.addWidget(QLabel("Arquivo destino:"))
        self.dst_path_edit = QLineEdit()
        self.dst_path_edit.setPlaceholderText("Selecione onde salvar...")
        dst_layout.addWidget(self.dst_path_edit)
        self.dst_browse_btn = QPushButton("Salvar Como")
        self.dst_browse_btn.clicked.connect(self._browse_dest)
        dst_layout.addWidget(self.dst_browse_btn)
        file_layout.addLayout(dst_layout)

        layout.addWidget(file_group)

        self.convert_btn = QPushButton("Converter")
        self.convert_btn.clicked.connect(self._start_conversion)
        layout.addWidget(self.convert_btn)

        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 0)
        self.progress_bar.hide()
        layout.addWidget(self.progress_bar)

        status_group = QGroupBox("Status")
        status_layout = QVBoxLayout(status_group)
        self.status_text = QPlainTextEdit()
        self.status_text.setReadOnly(True)
        self.status_text.setPlainText("Pronto")
        status_layout.addWidget(self.status_text)
        layout.addWidget(status_group)

    def _browse_source(self):
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Selecionar arquivo de origem",
            str(Path.home()),
            "Arquivos Excel (*.xlsx *.xlsm)",
        )
        if path:
            self.src_path_edit.setText(path)
            conv_type = "dnp3_to_iec104" if self.radio_dnp_to_iec.isChecked() else "iec104_to_dnp3"
            if conv_type == "dnp3_to_iec104":
                suggested = Path(path).parent / f"{Path(path).stem}_iec104{Path(path).suffix}"
            else:
                suggested = Path(path).parent / f"{Path(path).stem}_dnp3{Path(path).suffix}"
            if not self.dst_path_edit.text():
                self.dst_path_edit.setText(str(suggested))

    def _browse_dest(self):
        path, _ = QFileDialog.getSaveFileName(
            self,
            "Salvar arquivo como",
            self.dst_path_edit.text() or str(Path.home()),
            "Arquivos Excel (*.xlsx *.xlsm)",
        )
        if path:
            self.dst_path_edit.setText(path)

    def _start_conversion(self):
        if self.worker and self.worker.isRunning():
            return

        source = self.src_path_edit.text().strip()
        dest = self.dst_path_edit.text().strip()

        if not source:
            self.status_text.setPlainText("Erro: Selecione o arquivo de origem.")
            return
        if not dest:
            self.status_text.setPlainText("Erro: Selecione o local de destino.")
            return

        if not Path(source).exists():
            self.status_text.setPlainText("Erro: Arquivo de origem não encontrado.")
            return

        if self.radio_iec_to_dnp.isChecked():
            conv_type = "iec104_to_dnp3"
            conv_label = "IEC104 → DNP3"
        else:
            conv_type = "dnp3_to_iec104"
            conv_label = "DNP3 → IEC104"

        self.status_text.setPlainText(f"Iniciando conversão: {conv_label}...")
        self.convert_btn.setEnabled(False)
        self.progress_bar.show()

        self.worker = ConvertWorker(source, dest, conv_type)
        self.worker.progress.connect(self._on_progress)
        self.worker.finished.connect(self._on_finished)
        self.worker.start()

    def _on_progress(self, msg: str):
        self.status_text.appendPlainText(msg)

    def _on_finished(self, success: bool, message: str, log_file):
        self.progress_bar.hide()
        self.convert_btn.setEnabled(True)
        if success:
            self.status_text.appendPlainText("")
            self.status_text.appendPlainText("✓ " + message)
            if log_file:
                self.status_text.appendPlainText(f"Log: {log_file}")
        else:
            self.status_text.appendPlainText("")
            self.status_text.appendPlainText("✗ " + message)
