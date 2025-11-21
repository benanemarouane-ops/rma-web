import os
from functools import lru_cache
from typing import List, Dict, Any

import pandas as pd
from fastapi import FastAPI, Query, Request
from fastapi.responses import HTMLResponse, JSONResponse
from fastapi.templating import Jinja2Templates
from fastapi.staticfiles import StaticFiles

APP_TITLE = "RMA Finder (Web)"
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


# ------------- Data loading / normalization -------------

def _normalize_columns(cols):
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
    out = []
    for c in cols:
        key = str(c).strip().lower()
        out.append(aliases.get(key, c))
    return out


def _clean_date(val: str) -> str:
    if not val or str(val).lower() in ("nan", "nat"):
        return ""
    parsed = pd.to_datetime(val, errors="coerce")
    if pd.notna(parsed):
        return parsed.strftime("%d/%m/%Y")
    return str(val)


def _load_dataframe(path: str) -> pd.DataFrame:
    if not os.path.exists(path):
        return pd.DataFrame(columns=EXPECTED_COLUMNS)

    df = pd.read_excel(path, dtype=str)

    df.columns = _normalize_columns(df.columns)

    for col in EXPECTED_COLUMNS:
        if col not in df.columns:
            df[col] = ""

    df = df[EXPECTED_COLUMNS].fillna("")
    for col in df.columns:
        df[col] = df[col].astype(str).str.strip()

    df["Date de partage"] = df["Date de partage"].map(_clean_date)

    fill_cols = ["N° RMA", "Client", "Statut", "Commentaires", "Date de partage"]
    df[fill_cols] = df[fill_cols].replace("", pd.NA).ffill().fillna("")

    return df


@lru_cache(maxsize=1)
def get_dataframe() -> pd.DataFrame:
    here = os.getcwd()
    xlsx_path = os.path.join(here, DEFAULT_XLSX)
    return _load_dataframe(xlsx_path)


def search_rma(rma: str) -> List[Dict[str, Any]]:
    df = get_dataframe()
    if not rma:
        return []

    q = str(rma).strip().casefold()
    series = (
        df["N° RMA"]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.casefold()
    )
    mask = series == q
    if not mask.any():
        return []

    subset = df.loc[mask].copy()
    return subset.to_dict(orient="records")


# ------------- FastAPI app -------------

app = FastAPI(title=APP_TITLE)

templates = Jinja2Templates(directory="templates")

# static folder (even if empty)
app.mount("/static", StaticFiles(directory="static"), name="static")


@app.get("/", response_class=HTMLResponse)
async def index(request: Request):
    return templates.TemplateResponse(
        "index.html",
        {
            "request": request,
            "title": APP_TITLE,
        },
    )


@app.get("/search")
async def search(rma: str = Query("", description="N° RMA à rechercher")):
    rows = search_rma(rma)
    return JSONResponse(content={"count": len(rows), "rows": rows})