"""QGIS UI wrapper for G703 CSV & Attribute Table Reconciler."""

import os
from qgis.PyQt.QtGui import QIcon
from qgis.PyQt.QtWidgets import QAction, QFileDialog, QMessageBox
from .auditor import reconcile_g703_csv


class G703CsvReconcilePlugin:
    def __init__(self, iface):
        self.iface = iface
        self.action = None
        self.plugin_dir = os.path.dirname(__file__)

    def initGui(self):
        icon_path = os.path.join(self.plugin_dir, "icon.png")
        self.action = QAction(QIcon(icon_path), "Reconcile G703 / OCR CSV Table", self.iface.mainWindow())
        self.action.triggered.connect(self.run)
        self.iface.addPluginToVectorMenu("&G703 CSV Reconciler", self.action)

    def unload(self):
        if self.action:
            self.iface.removePluginToVectorMenu("&G703 CSV Reconciler", self.action)

    def run(self):
        path, _ = QFileDialog.getOpenFileName(
            self.iface.mainWindow(),
            "Select Exported G703 / Attribute CSV",
            "",
            "CSV Files (*.csv);;All Files (*)",
        )
        if not path:
            return
        with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
            rep = reconcile_g703_csv(f.read())
        msg = (
            f"Rows audited: {rep.total_rows}\n"
            f"Column-drift rows: {rep.drifted_rows}\n"
            f"Math/numeric variance rows: {rep.variance_rows}\n"
            f"Scheduled Value Sum: ${rep.sum_scheduled:,.2f}\n"
            f"Completed & Stored Sum: ${rep.sum_completed:,.2f}"
        )
        QMessageBox.information(self.iface.mainWindow(), "G703 CSV Audit Report", msg)
