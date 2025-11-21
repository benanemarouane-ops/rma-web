# -*- coding: utf-8 -*-
"""
RMA Finder
----------
- Search all lines linked to a given "N° RMA"
- Normalizes Excel header names (tolerant to small variations)
- Cleans datetime column to show only date (dd/mm/YYYY)
- Modern, flat UI with PySide6
"""

import os
import sys
import pandas as pd
from PySide6 import QtCore, QtGui, QtWidgets

APP_TITLE = "RMA Finder"
DEFAULT_XLSX = "RMA_Template.xlsx"

EXPECTED_COLUMNS = [
    "N° RMA",
    "Client",
    "Part Number",
    "Qté",
    "Emplacement",
    "Statut",
    "Commentaires",
    "Date de partage",
]

# ============================================================
# Data layer: load / normalize / search
# ============================================================
class RMAData:
    def __init__(self, path: str | None = None) -> None:
        self.path = path or self._default_path()
        self.df = pd.DataFrame(columns=EXPECTED_COLUMNS)
        self.load()

    def _default_path(self) -> str:
        """Try current working dir first, then script dir."""
        here = os.getcwd()
        candidate = os.path.join(here, DEFAULT_XLSX)
        if os.path.exists(candidate):
            return candidate
        return os.path.join(os.path.dirname(os.path.abspath(sys.argv[0])), DEFAULT_XLSX)

    @staticmethod
    def _normalize_columns(cols) -> list[str]:
        """
        Make column names more robust.
        e.g. "date de partage des rapports" -> "Date de partage"
        """
        aliases = {
            "rma": "N° RMA",
            "no rma": "N° RMA",
            "n rma": "N° RMA",
            "n° rma": "N° RMA",

            "client": "Client",

            "part number": "Part Number",
            "pn": "Part Number",

            "qte": "Qté",
            "qté": "Qté",
            "qty": "Qté",

            "emplacement": "Emplacement",

            "statut": "Statut",
            "status": "Statut",

            "commentaires": "Commentaires",
            "comments": "Commentaires",

            "date de partage des rapports": "Date de partage",
            "date de partage": "Date de partage",
        }

        normalized = []
        for c in cols:
            key = str(c).strip().lower()
            normalized.append(aliases.get(key, c))
        return normalized

    def load(self, path: str | None = None) -> None:
        """Load and normalize Excel data into self.df."""
        if path:
            self.path = path

        if not os.path.exists(self.path):
            # File not found → keep empty df with proper columns
            self.df = pd.DataFrame(columns=EXPECTED_COLUMNS)
            return

        # Read everything as string to keep it simple
        df = pd.read_excel(self.path, dtype=str)

        # Normalize headers
        df.columns = self._normalize_columns(df.columns)

        # Ensure all expected columns exist
        for col in EXPECTED_COLUMNS:
            if col not in df.columns:
                df[col] = ""

        # Keep only expected columns, strip spaces
        df = df[EXPECTED_COLUMNS].fillna("")
        for col in df.columns:
            df[col] = df[col].astype(str).str.strip()

        # --- Clean the date column (keep only date) ---
        def clean_date(val: str) -> str:
            if not val or val.lower() in ("nan", "nat"):
                return ""
            parsed = pd.to_datetime(val, errors="coerce")
            if pd.notna(parsed):
                return parsed.strftime("%d/%m/%Y")
            return val

        df["Date de partage"] = df["Date de partage"].map(clean_date)

        # --- Forward-fill merged-like values (RMA, client, status, comments, date) ---
        fill_cols = ["N° RMA", "Client", "Statut", "Commentaires", "Date de partage"]
        # Replace empty strings with NA, then forward-fill, then back to ""
        df[fill_cols] = df[fill_cols].replace("", pd.NA).ffill().fillna("")

        self.df = df

    def find(self, query: str) -> pd.DataFrame:
        """
        Return all rows that match the given RMA (case-insensitive string match).
        If `query` is empty, return empty DataFrame with expected columns.
        """
        if not query:
            return pd.DataFrame(columns=EXPECTED_COLUMNS)

        q = query.strip().casefold()
        series = (
            self.df["N° RMA"]
            .fillna("")
            .astype(str)
            .str.strip()
            .str.casefold()
        )
        mask = series == q
        return self.df.loc[mask].copy()


# ============================================================
# Qt model for the table
# ============================================================
class FrameModel(QtGui.QStandardItemModel):
    """
    Simple QStandardItemModel backed by a pandas DataFrame.
    Optional cosmetic feature: hide repeated values vertically
    for some columns (RMA, client, etc.) to get a "grouped" look.
    """

    _merge_columns = ["N° RMA", "Client", "Statut", "Commentaires", "Date de partage"]

    def __init__(self, parent=None) -> None:
        super().__init__(0, len(EXPECTED_COLUMNS), parent)
        self.setHorizontalHeaderLabels(EXPECTED_COLUMNS)

    def load_from_df(self, df: pd.DataFrame) -> None:
        self.setRowCount(0)
        previous_values: dict[str, str | None] = {c: None for c in self._merge_columns}

        for row in df.itertuples(index=False):
            items: list[QtGui.QStandardItem] = []

            for i, value in enumerate(row):
                col_name = self.horizontalHeaderItem(i).text()
                text = str(value)

                # Hide consecutive duplicates for some columns
                if col_name in previous_values:
                    if text == previous_values[col_name]:
                        text = ""
                    else:
                        previous_values[col_name] = str(value)

                item = QtGui.QStandardItem(text)
                item.setEditable(False)
                items.append(item)

            self.appendRow(items)


# ============================================================
# Main window / UI
# ============================================================
class MainWindow(QtWidgets.QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle(APP_TITLE)
        self.resize(1100, 620)
        self.setWindowIcon(self._app_icon())

        self.data = RMAData()
        self.model = FrameModel(self)

        self._build_ui()
        self._apply_style()
        self._connect()
        # Start with empty table (0 lines, headers only)
        self._populate_table(self.data.df.head(0))

    # ---------- UI construction ----------
    def _build_ui(self) -> None:
        central = QtWidgets.QWidget()
        self.setCentralWidget(central)

        root = QtWidgets.QVBoxLayout(central)
        root.setContentsMargins(20, 20, 20, 20)
        root.setSpacing(14)

        # --- Top card: search bar + buttons ---
        self.card = QtWidgets.QFrame()
        self.card.setObjectName("card")

        card_l = QtWidgets.QHBoxLayout(self.card)
        card_l.setContentsMargins(20, 14, 20, 14)
        card_l.setSpacing(12)

        self.le_rma = QtWidgets.QLineEdit()
        self.le_rma.setPlaceholderText("🔍 Rechercher par N° RMA…")
        self.le_rma.setClearButtonEnabled(True)
        self.le_rma.setMinimumWidth(260)
        self.le_rma.setStyleSheet("font-size: 14px;")

        self.btn_search = QtWidgets.QPushButton("Rechercher")
        self.btn_clear = QtWidgets.QPushButton("Effacer")
        self.btn_reload = QtWidgets.QPushButton("📂 Ouvrir Excel…")

        self.status = QtWidgets.QLabel("Prêt")
        self.status.setObjectName("muted")
        self.status.setAlignment(QtCore.Qt.AlignRight | QtCore.Qt.AlignVCenter)
        self.status.setMinimumWidth(180)

        for b in (self.btn_search, self.btn_clear, self.btn_reload):
            b.setCursor(QtCore.Qt.PointingHandCursor)
            b.setMinimumHeight(38)

        card_l.addWidget(self.le_rma)
        card_l.addWidget(self.btn_search)
        card_l.addWidget(self.btn_clear)
        card_l.addStretch(1)
        card_l.addWidget(self.btn_reload)
        card_l.addWidget(self.status)

        # --- Table card ---
        self.table_card = QtWidgets.QFrame()
        self.table_card.setObjectName("card")
        table_l = QtWidgets.QVBoxLayout(self.table_card)
        table_l.setContentsMargins(14, 14, 14, 14)

        self.table = QtWidgets.QTableView()
        self.table.setModel(self.model)
        self.table.setSelectionBehavior(QtWidgets.QAbstractItemView.SelectRows)
        self.table.setAlternatingRowColors(True)
        self.table.setSortingEnabled(True)
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.horizontalHeader().setSectionResizeMode(QtWidgets.QHeaderView.Stretch)

        table_l.addWidget(self.table)

        root.addWidget(self.card)
        root.addWidget(self.table_card, 1)

    # ---------- Style ----------
    def _apply_style(self) -> None:
        QtWidgets.QApplication.setStyle("Fusion")
        self.setStyleSheet("""
            QWidget {
                font-family: 'Segoe UI';
                font-size: 13px;
                color: #222;
            }
            QMainWindow {
                background: #f4f5f8;
            }
            QFrame#card {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
                                            stop:0 #ffffff, stop:1 #f3f4ff);
                border-radius: 14px;
                border: 1px solid #d9d9e7;
            }
            QLineEdit {
                border-radius: 10px;
                border: 1px solid #d0d0e2;
                padding: 8px 12px;
                background: #ffffff;
            }
            QLineEdit:focus {
                border: 1px solid #8093ff;
                background: #fafaff;
            }
            QPushButton {
                border-radius: 10px;
                border: none;
                padding: 8px 16px;
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                                            stop:0 #7e8cff, stop:1 #5f70ff);
                color: white;
                font-weight: 500;
            }
            QPushButton:hover { background: #4e5eff; }
            QPushButton:pressed { background: #2d3cff; }

            QLabel#muted { color: #7c7c8a; }

            QHeaderView::section {
                background: #e9eaff;
                padding: 8px;
                border: none;
                font-weight: 600;
            }
            QTableView {
                background: white;
                gridline-color: #e1e1ef;
                border-radius: 10px;
            }
            QTableView::item:selected {
                background: #dfe3ff;
            }
        """)

    # ---------- Signals ----------
    def _connect(self) -> None:
        self.btn_search.clicked.connect(self._do_search)
        self.btn_clear.clicked.connect(self._do_clear)
        self.btn_reload.clicked.connect(self._pick_file)
        self.le_rma.returnPressed.connect(self._do_search)

    # ---------- Helpers ----------
    def _populate_table(self, df: pd.DataFrame) -> None:
        self.model.load_from_df(df)
        self.status.setText(f"{len(df)} ligne(s)")

    def _do_search(self) -> None:
        query = self.le_rma.text().strip()
        results = self.data.find(query)
        self._populate_table(results)

        if query and results.empty:
            self.status.setText("Aucune correspondance")
        elif query:
            # show small info: how many lines for this RMA
            self.status.setText(f"{len(results)} ligne(s) pour RMA {query}")

    def _do_clear(self) -> None:
        self.le_rma.clear()
        self._populate_table(self.data.df.head(0))

    def _pick_file(self) -> None:
        start_dir = os.path.dirname(self.data.path) if self.data.path else os.getcwd()
        path, _ = QtWidgets.QFileDialog.getOpenFileName(
            self,
            "Choisir un fichier Excel",
            start_dir,
            "Excel (*.xlsx);;Tous les fichiers (*.*)",
        )
        if not path:
            return

        self.data.load(path)
        self._populate_table(self.data.df.head(0))
        self.status.setText(
            f"Fichier chargé : {os.path.basename(self.data.path)} – "
            f"{len(self.data.df)} ligne(s)"
        )

    def _app_icon(self) -> QtGui.QIcon:
        # Simple "+" icon in a rounded blue square
        pix = QtGui.QPixmap(64, 64)
        pix.fill(QtCore.Qt.transparent)

        p = QtGui.QPainter(pix)
        p.setRenderHint(QtGui.QPainter.Antialiasing)
        p.setBrush(QtGui.QColor("#5f70ff"))
        p.setPen(QtCore.Qt.NoPen)
        p.drawRoundedRect(0, 0, 64, 64, 14, 14)

        p.setPen(QtGui.QPen(QtGui.QColor("white"), 6))
        p.drawLine(18, 32, 46, 32)
        p.drawLine(32, 18, 32, 46)
        p.end()

        return QtGui.QIcon(pix)


# ============================================================
# Main entry
# ============================================================
def main() -> None:
    app = QtWidgets.QApplication(sys.argv)
    mw = MainWindow()
    mw.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()