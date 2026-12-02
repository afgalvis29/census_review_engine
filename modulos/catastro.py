"""Catastro de SISCOM: el .bz2 más reciente de regional_a\\datos\\catastro\\actual (si no hay, el del histórico)."""
import bz2
from datetime import datetime

import pandas as pd

import config

COLS = ["CUENTA_CONTRATO", "DESCRIPCION_TIPOPRODUCTOR", "TIPO_PRODUCTOR", "ESTRATO", "ESTADO", "CICLO",
        "UH", "UNH", "UHD", "UNHD"]


def _candidatos():
    c = []
    for carpeta in (config.CATASTRO_ACTUAL, config.CATASTRO_HISTORICO):
        if carpeta.exists():
            c += sorted([p for p in carpeta.glob("Planoestructuracatastroaldia*")
                         if p.suffix.lower() in (".bz2", ".txt", "")],
                        key=lambda p: p.name, reverse=True)
    return c


def _fecha_del_nombre(ruta):
    """Planoestructuracatastroaldia20261117....bz2 → 17/11/2026."""
    num = "".join(ch for ch in ruta.stem if ch.isdigit())
    try:
        return datetime.strptime(num[:8], "%Y%m%d")
    except ValueError:
        return datetime.fromtimestamp(ruta.stat().st_mtime)


def cargar(avisar=print):
    """Devuelve (tabla indexada por cuenta, texto con el archivo usado, fecha del catastro)."""
    errores = []
    for ruta in _candidatos():
        try:
            avisar(f"   leyendo catastro {ruta.name} (tarda menos de 1 minuto)...")
            abrir = bz2.open if ruta.suffix.lower() == ".bz2" else open
            with abrir(ruta, "rt", encoding="latin-1") as fh:
                df = pd.read_csv(fh, sep="|", dtype=str, keep_default_na=False, usecols=COLS)
        except Exception as e:  # archivo a medio sincronizar, etc.
            errores.append(f"{ruta.name}: {e}")
            continue
        df["CUENTA_CONTRATO"] = df["CUENTA_CONTRATO"].str.strip().str.lstrip("0")
        for c in ("UH", "UNH", "UHD", "UNHD"):
            df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0).astype(int)
        df = df.drop_duplicates("CUENTA_CONTRATO").set_index("CUENTA_CONTRATO")
        fecha = _fecha_del_nombre(ruta)
        return df, f"{ruta.name} ({fecha:%d/%m/%Y})", fecha
    raise FileNotFoundError("No pude leer ningún catastro.\n  Deja el plano de catastro de SISCOM (.bz2) en:\n  "
                            f"{config.CATASTRO_ACTUAL}\n" + "\n".join(errores))
