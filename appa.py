# -*- coding: utf-8 -*-
# RMA Finder — lean & fluent (date-only + clean reload)
# ------------------------------------------------------------
# ✅ Shows all rows for a given RMA
# ✅ "Date de partage" strictly shows a date (jj/mm/aaaa) or stays blank
# ✅ Clean file reload: no stale rows from previous file
# ✅ Soft/flat modern UI
# ✅ Fast search via precomputed key column
# ------------------------------------------------------------
# Install:  pip install PySide6 pandas openpyxl
# Run:     python rma_search_ui.py

import sys, os
import pandas as pd
from PySide6 import QtCore, QtGui, QtWidgets

APP_TITLE = "RMA Finder"
DEFAULT_XLSX = "RMA_Template.xlsx"
EXPECTED_COLUMNS = [
    "N° RMA", "Client", "Part Number", "Qté",
    "Emplacement", "Statut", "Commentaires", "Date de partage"
]

# ------------------------------------------------------------
# Data model
# ------------------------------------------------------------
class RMAData:
    def __init__(self, path=None):
        self.path = path or self._default_path()
        self.df = pd.DataFrame(columns=EXPECTED_COLUMNS)
        self._key_col = "__key_rma__"  # cached lowercased search key
        self.load()

    def _default_path(self):
        here = os.getcwd()
        p = os.path.join(here, DEFAULT_XLSX)
        return p if os.path.exists(p) else os.path.join(os.path.dirname(os.path.abspath(sys.argv[0])), DEFAULT_XLSX)

    @staticmethod
    def _normalize_columns(cols):
        aliases = {
            # RMA
            "rma": "N° RMA", "no rma": "N° RMA", "n rma": "N° RMA", "n° rma": "N° RMA",
            # Client / PN / Qty
            "client": "Client", "part number": "Part Number", "pn": "Part Number",
            "qte": "Qté", "qté": "Qté", "qty": "Qté",
            # Others
            "emplacement": "Emplacement", "statut": "Statut", "status": "Statut",
            "commentaires": "Commentaires", "comments": "Commentaires",
            # Date variants
            "date de partage des rapports": "Date de partage", "date de partage": "Date de partage",
            "date rapport": "Date de partage", "date du rapport": "Date de partage",
        }
        return [aliases.get(str(c).strip().lower(), c) for c in cols]

    def _coerce_date_only(self, val: str) -> str:
        """Return dd/mm/YYYY if value is a valid date/time/serial; else blank."""
        if not val:
            return ""
        # Try pandas parsing (handles excel serials, many formats)
        parsed = pd.to_datetime(val, errors="coerce", dayfirst=False)
        if pd.notna(parsed):
            return parsed.strftime("%d/%m/%Y")
        # Extra: handle dd-mm-yy, dd/mm/yy strings that sometimes fail
        for fmt in ("%d/%m/%y", "%d-%m-%y", "%d.%m.%Y", "%Y-%m-%d"):
            try:
                return pd.to_datetime(val, format=fmt).strftime("%d/%m/%Y")
            except Exception:
                pass
        return ""  # strictly blank when not a date

    def load(self, path=None):
        # Fresh state to avoid stale mixes when reloading a different file
        if path:
            self.path = path
        if not os.path.exists(self.path):
            self.df = pd.DataFrame(columns=EXPECTED_COLUMNS)
            return

        try:
            df = pd.read_excel(self.path, dtype=str)
        except Exception as e:
            raise RuntimeError(f"Impossible de lire le fichier Excel: {e}")

        df.columns = self._normalize_columns(df.columns)
        # Ensure all expected columns exist
        for col in EXPECTED_COLUMNS:
            if col not in df.columns:
                df[col] = ""
        # Keep only expected columns and trim strings
        df = df[EXPECTED_COLUMNS].fillna("").applymap(lambda x: str(x).strip())

        # Date column: keep date only or blank
        df["Date de partage"] = df["Date de partage"].apply(self._coerce_date_only)

        # Forward-fill for merged-cell style data
        for col in ["N° RMA", "Client", "Statut", "Commentaires", "Date de partage"]:
            df[col].replace("", None, inplace=True)
            df[col].fillna(method="ffill", inplace=True)
            df[col].fillna("", inplace=True)

        # Build cached search key (faster lookups)
        df[self._key_col] = df["N° RMA"].fillna("").astype(str).str.strip().str.casefold()

        # Assign fresh DF (replace entirely)
        self.df = df

    def find(self, query: str) -> pd.DataFrame:
        if not query:
            return pd.DataFrame(columns=EXPECTED_COLUMNS)
        key = str(query).strip().casefold()
        res = self.df.loc[self.df[self._key_col] == key, EXPECTED_COLUMNS]
        return res.copy()

# ------------------------------------------------------------
# Qt table model (visual dedup of repeating group values)
# ------------------------------------------------------------
class FrameModel(QtGui.QStandardItemModel):
    def __init__(self, parent=None):
        super().__init__(0, len(EXPECTED_COLUMNS), parent)
        self.setHorizontalHeaderLabels(EXPECTED_COLUMNS)

    def load_from_df(self, df: pd.DataFrame):
        self.setRowCount(0)
        # Reset group tracking every load
        previous_values = {col: None for col in ["N° RMA", "Client", "Statut", "Commentaires", "Date de partage"]}
        for r in df.itertuples(index=False):
            row_items = []
            for i, v in enumerate(r):
                col_name = self.horizontalHeaderItem(i).text()
                text = "" if v is None else str(v)
                if col_name in previous_values:
                    if text == previous_values[col_name]:
                        text = ""
                    else:
                        previous_values[col_name] = text
                item = QtGui.QStandardItem(text)
                item.setEditable(False)
                row_items.append(item)
            self.appendRow(row_items)

# ------------------------------------------------------------
# Main window
# ------------------------------------------------------------
class MainWindow(QtWidgets.QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_TITLE)
        self.resize(1100, 620)
        self.setWindowIcon(self._app_icon())

        self.data = RMAData()
        self.model = FrameModel(self)

        self._build_ui()
        self._apply_style()
        self._connect()
        self._populate_table(self.data.df.head(0))

    def _build_ui(self):
        w = QtWidgets.QWidget(); self.setCentralWidget(w)
        root = QtWidgets.QVBoxLayout(w)
        root.setContentsMargins(20, 20, 20, 20)
        root.setSpacing(14)

        # Search bar card
        self.card = QtWidgets.QFrame(); self.card.setObjectName("card")
        card_l = QtWidgets.QHBoxLayout(self.card)
        card_l.setContentsMargins(20, 14, 20, 14); card_l.setSpacing(12)

        self.le_rma = QtWidgets.QLineEdit(); self.le_rma.setPlaceholderText("🔍 Rechercher par N° RMA…")
        self.le_rma.setClearButtonEnabled(True); self.le_rma.setMinimumWidth(260)
        self.le_rma.setStyleSheet("font-size: 14px;")

        self.btn_search = QtWidgets.QPushButton("Rechercher")
        self.btn_clear  = QtWidgets.QPushButton("Effacer")
        self.btn_reload = QtWidgets.QPushButton("📂 Ouvrir Excel…")

        self.status = QtWidgets.QLabel("Prêt"); self.status.setObjectName("muted")
        self.status.setAlignment(QtCore.Qt.AlignRight | QtCore.Qt.AlignVCenter)
        self.status.setMinimumWidth(220)

        for b in [self.btn_search, self.btn_clear, self.btn_reload]:
            b.setCursor(QtCore.Qt.PointingHandCursor); b.setMinimumHeight(38)

        card_l.addWidget(self.le_rma)
        card_l.addWidget(self.btn_search)
        card_l.addWidget(self.btn_clear)
        card_l.addStretch(1)
        card_l.addWidget(self.btn_reload)
        card_l.addWidget(self.status)

        # Table card
        self.table_card = QtWidgets.QFrame(); self.table_card.setObjectName("card")
        table_l = QtWidgets.QVBoxLayout(self.table_card)
        table_l.setContentsMargins(14, 14, 14, 14)

        self.table = QtWidgets.QTableView(); self.table.setModel(self.model)
        self.table.setSelectionBehavior(QtWidgets.QAbstractItemView.SelectRows)
        self.table.setAlternatingRowColors(True)
        self.table.setSortingEnabled(True)
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.horizontalHeader().setSectionResizeMode(QtWidgets.QHeaderView.Stretch)
        table_l.addWidget(self.table)

        root.addWidget(self.card)
        root.addWidget(self.table_card, 1)

    def _apply_style(self):
        QtWidgets.QApplication.setStyle("Fusion")
        self.setStyleSheet(
            """
            QWidget { font-family: 'Segoe UI'; font-size: 13px; color: #222; }
            QMainWindow { background: #f4f5f8; }
            QFrame#card {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
                stop:0 #ffffff, stop:1 #f3f4ff);
                border-radius: 14px; border: 1px solid #d9d9e7;
            }
            QLineEdit { border-radius: 10px; border: 1px solid #d0d0e2; padding: 8px 12px; background: #ffffff; }
            QLineEdit:focus { border: 1px solid #8093ff; background: #fafaff; }
            QPushButton { border-radius: 10px; border: none; padding: 8px 16px;
                          background: qlineargradient(x1:0, y1:0, x2:0, y2:1, stop:0 #7e8cff, stop:1 #5f70ff);
                          color: white; font-weight: 500; }
            QPushButton:hover { background: #4e5eff; }
            QPushButton:pressed { background: #2d3cff; }
            QLabel#muted { color: #6b6b7a; }
            QHeaderView::section { background: #e9eaff; padding: 8px; border: none; font-weight: 600; }
            QTableView { background: white; gridline-color: #e1e1ef; border-radius: 10px; }
            QTableView::item:selected { background: #dfe3ff; }
            """
        )

    def _connect(self):
        self.btn_search.clicked.connect(self._do_search)
        self.btn_clear.clicked.connect(self._do_clear)
        self.btn_reload.clicked.connect(self._pick_file)
        self.le_rma.returnPressed.connect(self._do_search)

    def _populate_table(self, df: pd.DataFrame):
        # Always replace the entire view; no stale rows
        self.model.load_from_df(df)
        self.status.setText(f"{len(df)} ligne(s)")

    def _do_search(self):
        q = self.le_rma.text().strip()
        res = self.data.find(q)
        self._populate_table(res)
        if q and res.empty:
            self.status.setText(f"Aucune correspondance pour: {q}")

    def _do_clear(self):
        self.le_rma.clear()
        # Show empty state, not previous file content
        self._populate_table(self.data.df.head(0))

    def _pick_file(self):
        base_dir = os.path.dirname(self.data.path) if self.data.path else os.getcwd()
        path, _ = QtWidgets.QFileDialog.getOpenFileName(
            self, "Choisir un fichier Excel", base_dir, "Excel (*.xlsx)"
        )
        if not path:
            return
        # Load new data and reset table to empty until user searches
        try:
            self.data.load(path)
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, APP_TITLE, str(e))
            return
        self._populate_table(self.data.df.head(0))
        self.status.setText(f"Fichier chargé: {os.path.basename(self.data.path)} — {len(self.data.df)} lignes")

    def _app_icon(self):
        pix = QtGui.QPixmap(64, 64); pix.fill(QtCore.Qt.transparent)
        p = QtGui.QPainter(pix); p.setRenderHint(QtGui.QPainter.Antialiasing)
        p.setBrush(QtGui.QColor("#5f70ff")); p.setPen(QtCore.Qt.NoPen)
        p.drawRoundedRect(0, 0, 64, 64, 14, 14)
        p.setPen(QtGui.QPen(QtGui.QColor("white"), 6))
        p.drawLine(18, 32, 46, 32); p.drawLine(32, 18, 32, 46); p.end()
        return QtGui.QIcon(pix)

# ------------------------------------------------------------
# Entry point
# ------------------------------------------------------------
def main():
    app = QtWidgets.QApplication(sys.argv)
    mw = MainWindow(); mw.show()
    sys.exit(app.exec())

if __name__ == "__main__":
    main()
