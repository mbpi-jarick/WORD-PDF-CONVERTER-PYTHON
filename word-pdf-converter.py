import sys
import os
import time
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QListWidget, QListWidgetItem, QFileDialog,
    QProgressBar, QLabel, QLineEdit
)
from PyQt6.QtCore import QObject, QThread, pyqtSignal, Qt
from PyQt6.QtGui import QColor, QIcon


# --- MODIFIED WORKER CLASS STARTS HERE ---
# This version attempts to fix files before converting.

class ConverterWorker(QObject):
    overall_progress = pyqtSignal(int)
    current_file_progress = pyqtSignal(str)
    file_finished = pyqtSignal(int, str, bool)
    batch_finished = pyqtSignal(str)
    fatal_error = pyqtSignal(str)

    def __init__(self, input_paths, output_dir=None):
        super().__init__()
        self.input_paths = input_paths
        self.output_dir = output_dir
        self._is_running = True

    def run(self):
        try:
            import win32com.client
        except ImportError:
            self.fatal_error.emit("Fatal Error: pywin32 is not installed. Please run: pip install pywin32")
            return

        word_app = None
        total_files = len(self.input_paths)
        if total_files == 0:
            self.batch_finished.emit("No files were selected to process.")
            return

        success_count = 0

        try:
            self.current_file_progress.emit("Starting Microsoft Word...")
            word_app = win32com.client.Dispatch("Word.Application")
            word_app.Visible = False

            for i, input_path in enumerate(self.input_paths):
                if not self._is_running: break

                doc = None  # Ensure doc is None at the start of each loop
                file_name = os.path.basename(input_path)
                self.current_file_progress.emit(f"Processing ({i + 1}/{total_files}): {file_name}")
                base_progress = int((i / total_files) * 100)
                self.overall_progress.emit(base_progress)

                try:
                    absolute_input_path = os.path.abspath(input_path)

                    # Open the document with special parameters to handle common issues.
                    doc = word_app.Documents.Open(
                        FileName=absolute_input_path,
                        ConfirmConversions=False,
                        ReadOnly=True,  # Open as read-only to handle read-only files
                        AddToRecentFiles=False,
                        PasswordDocument="",  # Empty string for password
                        Visible=False,
                        OpenAndRepair=True  # The magic parameter to fix corruption and bypass Protected View
                    )
                    self.overall_progress.emit(base_progress + 25)

                    # Accept all tracked changes for a clean final version
                    if doc.Revisions.Count > 0:
                        doc.AcceptAllRevisions()

                    # Determine output path
                    if self.output_dir:
                        pdf_name = os.path.splitext(file_name)[0] + ".pdf"
                        output_path = os.path.join(self.output_dir, pdf_name)
                    else:
                        output_path = os.path.splitext(input_path)[0] + ".pdf"

                    self.overall_progress.emit(base_progress + 50)

                    # Save as PDF
                    wdFormatPDF = 17
                    doc.SaveAs(output_path, FileFormat=wdFormatPDF)
                    self.overall_progress.emit(base_progress + 90)

                    self.file_finished.emit(i, "✅ Converted", True)
                    success_count += 1

                except Exception as e:
                    # Provide much better error messages for common failures
                    error_str = str(e).lower()
                    if "password" in error_str:
                        error_msg = "❌ Error: File is password-protected."
                    elif "sorry, we couldn't find your file" in error_str:
                        error_msg = "❌ Error: File not found. Was it moved?"
                    else:
                        error_msg = "❌ Error: Could not process file. It may be heavily corrupted."
                    self.file_finished.emit(i, error_msg, False)

                finally:
                    # IMPORTANT: Close the document if it was successfully opened
                    if doc:
                        doc.Close(0)  # 0 = wdDoNotSaveChanges

            self.overall_progress.emit(100)
            final_message = f"Batch complete. {success_count} of {total_files} files converted successfully."
            self.batch_finished.emit(final_message)

        except Exception as e:
            self.fatal_error.emit(f"A fatal error occurred: {e}\nEnsure MS Word is installed and not blocked.")

        finally:
            if word_app:
                word_app.Quit()

    def stop(self):
        self._is_running = False


# --- MODIFIED WORKER CLASS ENDS HERE ---


# --- The Main Application Window ---

class WordToPdfConverter(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Batch Word to PDF Converter")
        self.setGeometry(100, 100, 600, 500)

        self.central_widget = QWidget()
        self.setCentralWidget(self.central_widget)
        self.main_layout = QVBoxLayout(self.central_widget)

        # --- UI Widgets ---
        self.main_layout.addWidget(QLabel("1. Add Word files to the list."))

        button_layout = QHBoxLayout()
        self.add_button = QPushButton("Add Files...")
        self.clear_button = QPushButton("Clear List")
        button_layout.addWidget(self.add_button)
        button_layout.addWidget(self.clear_button)
        button_layout.addStretch()
        self.main_layout.addLayout(button_layout)

        self.file_list_widget = QListWidget()
        self.main_layout.addWidget(self.file_list_widget)

        # New UI for selecting output directory
        self.main_layout.addWidget(
            QLabel("2. (Optional) Select an output folder. If empty, PDFs save next to originals."))
        output_dir_layout = QHBoxLayout()
        self.output_dir_edit = QLineEdit()
        self.output_dir_edit.setPlaceholderText("Select an output folder...")
        self.output_dir_edit.setReadOnly(True)
        self.output_dir_button = QPushButton("Browse...")
        output_dir_layout.addWidget(self.output_dir_edit)
        output_dir_layout.addWidget(self.output_dir_button)
        self.main_layout.addLayout(output_dir_layout)

        self.main_layout.addWidget(QLabel("3. Start the conversion."))
        self.convert_button = QPushButton("Convert All to PDF")
        self.convert_button.setEnabled(False)
        self.main_layout.addWidget(self.convert_button)

        self.current_file_label = QLabel("Ready to start.")
        self.main_layout.addWidget(self.current_file_label)

        self.progress_bar = QProgressBar()
        self.main_layout.addWidget(self.progress_bar)

        self.statusBar().showMessage("Ready")

        # --- Connect Signals ---
        self.add_button.clicked.connect(self.add_files)
        self.clear_button.clicked.connect(self.clear_list)
        self.output_dir_button.clicked.connect(self.select_output_folder)
        self.convert_button.clicked.connect(self.start_conversion)

        self.thread = None
        self.worker = None

    def add_files(self):
        file_paths, _ = QFileDialog.getOpenFileNames(self, "Select Word Documents", "", "Word Files (*.doc *.docx)")
        if file_paths:
            for path in file_paths:
                if not self.file_list_widget.findItems(path, Qt.MatchFlag.MatchExactly):
                    self.file_list_widget.addItem(path)
            self.update_ui_state()

    def select_output_folder(self):
        folder_path = QFileDialog.getExistingDirectory(self, "Select Output Folder")
        if folder_path:
            self.output_dir_edit.setText(folder_path)

    def start_conversion(self):
        paths_to_process = [self.file_list_widget.item(i).text() for i in range(self.file_list_widget.count())]
        output_dir = self.output_dir_edit.text()

        if not paths_to_process: return

        self.set_ui_for_processing(True)

        self.thread = QThread()
        self.worker = ConverterWorker(paths_to_process, output_dir)
        self.worker.moveToThread(self.thread)

        self.thread.started.connect(self.worker.run)
        self.worker.overall_progress.connect(self.progress_bar.setValue)
        self.worker.current_file_progress.connect(self.current_file_label.setText)
        self.worker.file_finished.connect(self.on_file_finished)
        self.worker.batch_finished.connect(self.on_batch_finished)
        self.worker.fatal_error.connect(self.on_fatal_error)
        self.thread.finished.connect(self.thread.deleteLater)
        self.worker.batch_finished.connect(self.thread.quit)
        self.worker.fatal_error.connect(self.thread.quit)

        self.thread.start()

    def clear_list(self):
        self.file_list_widget.clear()
        self.reset_list_visuals()
        self.update_ui_state()

    def update_ui_state(self):
        has_items = self.file_list_widget.count() > 0
        self.convert_button.setEnabled(has_items)
        self.clear_button.setEnabled(has_items)
        if not has_items:
            self.current_file_label.setText("Ready to start.")
            self.progress_bar.setValue(0)
            self.statusBar().showMessage("Ready")

    def set_ui_for_processing(self, processing: bool):
        self.add_button.setEnabled(not processing)
        self.clear_button.setEnabled(not processing)
        self.convert_button.setEnabled(not processing)
        self.output_dir_button.setEnabled(not processing)
        self.file_list_widget.setEnabled(not processing)

    def on_file_finished(self, index: int, message: str, success: bool):
        item = self.file_list_widget.item(index)
        if item:
            original_text = item.text().split(" --- ")[0]
            item.setText(f"{original_text} --- {message}")
            color = QColor("lightgreen") if success else QColor("#FFCCCB")
            item.setBackground(color)

    def on_batch_finished(self, message: str):
        self.statusBar().showMessage("Batch conversion complete.", 5000)
        self.current_file_label.setText(message)
        self.set_ui_for_processing(False)

    def on_fatal_error(self, message: str):
        self.statusBar().showMessage("A fatal error occurred!", 5000)
        self.current_file_label.setText(message)
        self.progress_bar.setValue(0)
        self.set_ui_for_processing(False)

    def reset_list_visuals(self):
        for i in range(self.file_list_widget.count()):
            item = self.file_list_widget.item(i)
            if item:
                original_path = item.text().split(" --- ")[0]
                item.setText(original_path)
                item.setBackground(QColor("white"))


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = WordToPdfConverter()
    window.show()
    sys.exit(app.exec())