"""Lee el Excel de el Proveedor / del proveedor. Sirve para el formato corto (23 columnas, devoluciones) y para el
Anexo A completo (66 columnas): busca cada columna por su TÍTULO, no por su letra."""
import re
import unicodedata

import openpyxl


def _norm(t):
    t = unicodedata.normalize("NFKD", str(t or "")).encode("ascii", "ignore").decode().lower()
    return re.sub(r"\s+", " ", t).strip()


# clave → función que reconoce el título (ya normalizado)
COLUMNAS = {
    "cuenta": lambda h: h.startswith("cuenta contrato servicio") and "asociad" not in h,
    "tipo": lambda h: h.startswith("tipo de productor"),
    "tipificacion": lambda h: h.startswith("tipificacion"),
    "ur_base": lambda h: h.startswith("ur actual/catastro"),
    "unr_base": lambda h: h.startswith("unr actual/catastro"),
    "ur_rep": lambda h: h.startswith("ur reportada"),
    "unr_rep": lambda h: h.startswith("unr reportada"),
    "ur_des": lambda h: h.startswith("ur desocupado/visita"),
    "unr_des": lambda h: h.startswith("unr desocupado/visita"),
    "uso": lambda h: h.startswith("uso general"),
    "observacion": lambda h: h == "observacion",
    "direccion": lambda h: h.startswith("direccion catastro"),
    "estrato": lambda h: h == "estrato",
}
# Columna de resultado de la validación (en los formatos de Entrega 3 y 4 se llama resultado_revision /
# RESULTADO_VALIDACION). Las filas con estas categorías NO se analizan: ya vienen resueltas por quien validó.
ES_RESULTADO = lambda h: h.startswith(("resultado", "estado")) or "aprobad" in h   # noqa: E731 (se mira el VALOR; las observaciones libres no cuentan)


def motivo_omitida(texto):
    """Devuelve la categoría ('NO APLICA ENTREGA' / 'ALGUNAS NO APROBADAS') o '' si la fila sí se analiza."""
    t = _norm(texto)
    if "no aplica entrega" in t:
        return "NO APLICA ENTREGA"
    if re.search(r"alguna\w*\s+no\s+aprobad", t):
        return "ALGUNAS NO APROBADAS"
    return ""


OBLIGATORIAS = ["cuenta", "tipo", "tipificacion", "ur_base", "unr_base", "ur_rep", "unr_rep"]


def _num(v):
    if v is None or (isinstance(v, str) and v.strip() == ""):
        return 0
    if isinstance(v, str) and v.startswith("="):
        return None   # fórmula sin valor guardado
    try:
        return int(round(float(str(v).replace(",", "."))))
    except ValueError:
        return None


def _cuenta(v):
    if v is None:
        return ""
    s = str(v).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s.lstrip("0")


def _tipificacion(v):
    s = str(v or "").strip()
    return s[0] if s[:1] in ("0", "1", "2") else ""


def leer(ruta):
    """Devuelve (filas, nombre_hoja) con las filas que SÍ se analizan (sin NO APLICA ENTREGA / ALGUNAS NO APROBADAS)."""
    filas, _omitidas, hoja = leer_todo(ruta)
    return filas, hoja


def leer_todo(ruta):
    """Devuelve (filas, omitidas, nombre_hoja). 'filas' = las que se analizan; 'omitidas' = las que traen en la columna
    de resultado 'NO APLICA ENTREGA' o 'ALGUNAS NO APROBADAS' (no se analizan, solo se cuentan y se listan)."""
    wb = openpyxl.load_workbook(ruta, data_only=True, read_only=True)
    for ws in wb.worksheets:
        filas_hoja = ws.iter_rows(min_row=1, max_row=12, values_only=True)
        for n_fila, encabezado in enumerate(filas_hoja, start=1):
            titulos = [_norm(c) for c in encabezado]
            idx = {}
            for clave, es in COLUMNAS.items():
                for i, h in enumerate(titulos):
                    if es(h):
                        idx[clave] = i
                        break
            if all(k in idx for k in OBLIGATORIAS):
                col_res = [i for i, h in enumerate(titulos) if h and ES_RESULTADO(h)]
                filas, omitidas = [], []
                for n, r in enumerate(ws.iter_rows(min_row=n_fila + 1, values_only=True), start=n_fila + 1):
                    r = list(r) + [None] * 80
                    cta = _cuenta(r[idx["cuenta"]])
                    if not cta:
                        continue
                    motivo = ""
                    for i in col_res:
                        motivo = motivo_omitida(r[i])
                        if motivo:
                            break
                    if motivo:
                        omitidas.append({"fila": n, "cuenta": cta, "motivo": motivo,
                                         "tipo_rep": str(r[idx["tipo"]] or "").strip(),
                                         "resultado": str(r[i]).strip()})
                        continue
                    d = {"fila": n, "cuenta": cta,
                         "tipo_rep": str(r[idx["tipo"]] or "").strip(),
                         "tipificacion": _tipificacion(r[idx["tipificacion"]]),
                         "tipificacion_txt": str(r[idx["tipificacion"]] or "").strip()}
                    for k in ("ur_base", "unr_base", "ur_rep", "unr_rep", "ur_des", "unr_des"):
                        d[k] = _num(r[idx[k]]) if k in idx else 0
                    for k in ("uso", "observacion", "direccion", "estrato"):
                        d[k] = str(r[idx[k]] or "").strip() if k in idx else ""
                    filas.append(d)
                wb.close()
                return filas, omitidas, ws.title
    wb.close()
    raise ValueError(f"{ruta.name}: no encontré la hoja con los títulos del censo "
                     f"(Cuenta contrato servicio, Tipo de productor, UR actual/catastro ALDC, UR reportada...).")
