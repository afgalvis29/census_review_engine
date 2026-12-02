"""Cuentas que ya salieron en revisiones anteriores (carpetas censo\\revision*). Solo informa, no bloquea."""
import openpyxl

import config

from .lector import _cuenta, _norm


def cargar(excluir=None):
    mapa = {}
    for carpeta in sorted(config.CENSO.glob("revision*")):
        if not carpeta.is_dir() or (excluir and carpeta.resolve() == excluir.resolve()):
            continue
        for x in carpeta.glob("*.xls*"):
            if x.name.startswith("~$"):
                continue
            try:
                wb = openpyxl.load_workbook(x, read_only=True, data_only=True)
                ws = wb.worksheets[0]
                filas = ws.iter_rows(values_only=True)
                enc = [_norm(c) for c in next(filas)]
                if not enc or not enc[0].startswith("cuenta contrato servicio"):
                    wb.close()
                    continue
                for r in filas:
                    c = _cuenta(r[0] if r else None)
                    if c:
                        lst = mapa.setdefault(c, [])
                        if carpeta.name not in lst:
                            lst.append(carpeta.name)
                wb.close()
            except Exception:
                continue
    return mapa
