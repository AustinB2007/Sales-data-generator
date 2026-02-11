import sys
import os
import re
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QLabel, QPushButton,
    QFileDialog, QMessageBox, QWidget,
    QVBoxLayout, QHBoxLayout, QFrame, QInputDialog
)
from PyQt5.QtGui import QFont, QIcon
from PyQt5.QtCore import Qt

from Generator import generate


def resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)


icon = resource_path("pfp.png")


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()

        self.folder_path = None

        self.setWindowTitle("Sales Data Generator v1.03")
        self.setGeometry(700, 250, 520, 420)
        self.setWindowIcon(QIcon(icon))

        # ---------- Central Widget ----------
        central = QWidget()
        self.setCentralWidget(central)

        layout = QVBoxLayout()
        layout.setAlignment(Qt.AlignCenter)
        layout.setSpacing(20)
        central.setLayout(layout)

        # ---------- Card Frame ----------
        card = QFrame()
        card.setFixedWidth(420)
        card.setStyleSheet("""
            QFrame {
                background-color: #1E1E1E;
                border-radius: 16px;
            }
        """)

        card_layout = QVBoxLayout()
        card_layout.setContentsMargins(30, 30, 30, 30)
        card_layout.setSpacing(18)
        card.setLayout(card_layout)

        layout.addWidget(card)

        # ---------- Header ----------
        header = QLabel("Excel Sales Data Generator v1.03")
        header.setFont(QFont("Segoe UI", 16, QFont.Bold))
        header.setAlignment(Qt.AlignCenter)
        header.setStyleSheet("color: white;")
        card_layout.addWidget(header)

        # ---------- Path label ----------
        self.path_label = QLabel("No folder selected")
        self.path_label.setWordWrap(True)
        self.path_label.setAlignment(Qt.AlignCenter)
        self.path_label.setStyleSheet("color: #AAAAAA; font-size: 12px;")
        card_layout.addWidget(self.path_label)

        # ---------- Buttons ----------
        btn_layout = QHBoxLayout()

        self.choose_btn = QPushButton("Choose Folder")
        self.name_btn = QPushButton("Name File")
        self.generate_btn = QPushButton("Generate File")
        self.reset_btn = QPushButton("Reset")
        self.name_btn.setEnabled(False)
        self.generate_btn.setEnabled(False)
        self.reset_btn.setEnabled(False)

        for b in (self.choose_btn, self.name_btn, self.generate_btn):
            b.setCursor(Qt.PointingHandCursor)
            b.setFixedHeight(45)
            b.setStyleSheet("""
                QPushButton {
                    background-color: #00B050;
                    color: white;
                    border-radius: 10px;
                    font-size: 13px;
                }
                QPushButton:hover {
                    background-color: #00d060;
                }
                QPushButton:disabled {
                    background-color: #444444;
                    color: #888888;
                }
            """)
            self.reset_btn.setCursor(Qt.PointingHandCursor)
            self.reset_btn.setFixedHeight(45)
            self.reset_btn.setStyleSheet("""
                QPushButton {
                    background-color: #f54242;
                    color: white;
                    border-radius: 10px;
                    font-size: 13px;
                }
                QPushButton:hover {
                    background-color: #f76565;
                }
                QPushButton:disabled {
                    background-color: #444444;
                    color: #888888;
                }
            """)

        btn_layout.addWidget(self.choose_btn)
        btn_layout.addWidget(self.name_btn)
        btn_layout.addWidget(self.generate_btn)
        card_layout.addLayout(btn_layout)
        card_layout.addWidget(self.reset_btn)

        # ---------- App background ----------
        self.setStyleSheet("QMainWindow { background-color: #121212; }")

        # ---------- Signals ----------
        self.choose_btn.clicked.connect(self.choose_folder)
        self.name_btn.clicked.connect(self.name_file)
        self.generate_btn.clicked.connect(self.generate_file)
        self.reset_btn.clicked.connect(self.reset_path)

    # ----------------------------------------------------

    def choose_folder(self):
        self.folder = QFileDialog.getExistingDirectory(self, "Select Folder")
        if self.folder:
            self.name_btn.setEnabled(True)
            self.reset_btn.setEnabled(True)
            self.path_label.setText(self.folder)

    # ----------------------------------------------------

    def name_file(self):
        name, ok = QInputDialog.getText(self, "File Name", "Enter file name:")

        if ok and name.strip():

            name = name.strip()

            # remove illegal/path chars
            name = re.sub(r'[<>:"/\\|?*]', '', name)

            if not name.lower().endswith(".xlsx"):
                name += ".xlsx"

            name = os.path.basename(name)

            self.folder_path = os.path.join(self.folder, name)

            self.path_label.setText(self.folder_path)
            self.generate_btn.setEnabled(True)

        # ----------------------------------------------------

    def generate_file(self):
        try:
            if os.path.exists(self.folder_path):
                reply = QMessageBox.question(
                    self,
                    "File Exists",
                    "This file already exists.\nDo you want to overwrite it?",
                    QMessageBox.Yes | QMessageBox.No,
                    QMessageBox.No
                )

                if reply == QMessageBox.No:
                    return  # stop generation

            generate(self.folder_path)

            QMessageBox.information(self, "Success", "Excel file generated!")
            os.startfile(self.folder_path)

        except Exception as e:
            QMessageBox.critical(self, "Error", "Failed to generate file.")
            print(e)

    def reset_path(self):
        self.path_label.setText("No folder selected")
        self.name_btn.setEnabled(False)
        self.generate_btn.setEnabled(False)
        self.reset_btn.setEnabled(False)


