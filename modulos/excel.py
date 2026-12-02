"""Excel de revisión: hoja 'Revisión' (mismas 15 columnas de la revisión manual + estado y observaciones),
hoja 'Para cargue' (solo las OK) y hoja 'Resumen'."""
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from . import reglas

COLORES = {reglas.OK: "C6EFCE", reglas.REVISAR: "FFEB9C", reglas.DEVOLVER: "FFC7CE"}
ENC = PatternFill("solid", fgColor="1F4E78")

# (título, clave)  — las 15 primeras son idénticas a revision_devoluciones_*.xlsx / revision_sexta_18_11_2026.xlsx
COLUMNAS = [
    ("Cuenta contrato servicio", "cuenta_num"),
    ("Tipo productor", "tipo"),
    ("UR actual/catastro ALDC", "ur_cat"),
    ("Total UR Serinformacion", "ur_tot"),
    ("Diferencia UR", "dif_ur"),
    ("UNR actual/catastro ALDC", "unr_cat"),
    ("Total UNR Serinformacion", "unr_tot"),
    ("Diferencia UNR", "dif_unr"),
    ("Validador de Unidades", "val_unidades"),
    ("Clase de Uso actual/catastro ALDC", "clase_cat"),
    ("Validador de Clase de Uso", "val_clase"),
    ("Alerta", "alerta"),
    ("UR desocupado/catastro o ALDC", "urd_cat"),
    ("UNR desocupado/catastro o ALDC", "unrd_cat"),
    ("Tipo cambio", "tipificacion_txt"),
    # --- nuevas
    ("Estado revisión", "estado"),
    ("Observaciones", "observaciones"),
    ("Neto unidades (UR+UNR)", "neto"),
    ("Novedad según unidades", "novedad_calc"),
    ("Clase según unidades finales", "clase_final"),
    ("Cambio de clase (por unidades)", "cambio_clase"),
    ("Tipo productor reportado (original)", "tipo_rep"),
    ("UR base del proveedor", "ur_base"),
    ("UNR base del proveedor", "unr_base"),
    ("UR reportada", "ur_rep"),
    ("UNR reportada", "unr_rep"),
    ("UR desocupado reportado", "ur_des"),
    ("UNR desocupado reportado", "unr_des"),
    ("Clase de uso SISCOM", "clase_uso_cat"),
    ("Código clase actual", "codigo_cat"),
    ("Código clase para cargue", "codigo_cargue"),
    ("Nota código clase", "nota_codigo"),
    ("Ciclo", "ciclo"),
    ("Fila en archivo origen", "fila"),
]
ANCHOS = {"Observaciones": 90, "Clase de uso SISCOM": 30, "Tipo cambio": 24, "Nota código clase": 45,
          "Clase para cargue (descripción)": 26, "Nota clase de uso": 45}
CODIGOS = {"codigo_cat", "codigo_cargue"}   # se escriben como TEXTO para no perder el 0 inicial (012, 0201)


def _valor(r, k):
    if k == "cuenta_num":
        return int(r["cuenta"]) if r["cuenta"].isdigit() else r["cuenta"]
    return r.get(k)


def _hoja(ws, columnas, filas, colorear=True):
    ws.append([t for t, _ in columnas])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = ENC
        c.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[1].height = 45
    for r in filas:
        ws.append([_valor(r, k) for _, k in columnas])
        for i, (_, k) in enumerate(columnas, start=1):
            if k in CODIGOS:
                ws.cell(ws.max_row, i).number_format = "@"
        if colorear and r.get("estado") in COLORES:
            fill = PatternFill("solid", fgColor=COLORES[r["estado"]])
            for c in ws[ws.max_row]:
                c.fill = fill
    for i, (t, _) in enumerate(columnas, start=1):
        ws.column_dimensions[get_column_letter(i)].width = ANCHOS.get(t, max(12, min(22, len(t) + 2)))
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = ws.dimensions


def escribir(ruta, nombre_entrega, filas, res, catastro_txt, origen):
    wb = Workbook()
    ws = wb.active
    ws.title = "Revisión"
    _hoja(ws, COLUMNAS, filas)

    ok = [r for r in filas if r["estado"] == reglas.OK]
    cargue_cols = [("Cuenta contrato servicio", "cuenta_num"), ("UR final", "ur_tot"), ("UNR final", "unr_tot"),
                   ("Clase final (por unidades)", "clase_final"),
                   ("Clase de uso actual (código)", "codigo_cat"), ("Clase de uso para cargue (código)", "codigo_cargue"),
                   ("Clase para cargue (descripción)", "desc_cargue"), ("¿Cambia la clase?", "cambia_codigo"),
                   ("Nota clase de uso", "nota_codigo"), ("Tipo productor", "tipo"),
                   ("Diferencia UR", "dif_ur"), ("Diferencia UNR", "dif_unr"), ("Novedad", "novedad_calc"),
                   ("UR desocupado reportado", "ur_des"), ("UNR desocupado reportado", "unr_des"), ("Ciclo", "ciclo")]
    _hoja(wb.create_sheet("Para cargue"), cargue_cols, ok, colorear=False)

    omitidas = res.get("omitidas") or []
    if omitidas:
        wo = wb.create_sheet("No analizadas")
        wo.append(["Cuenta contrato servicio", "Motivo (columna de resultado)", "Valor en el archivo",
                   "Tipo productor reportado", "Fila en archivo origen"])
        for c in wo[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = ENC
        for o in omitidas:
            wo.append([int(o["cuenta"]) if o["cuenta"].isdigit() else o["cuenta"], o["motivo"], o["resultado"],
                       o["tipo_rep"], o["fila"]])
        for col, w in zip("ABCDE", (22, 30, 30, 24, 22)):
            wo.column_dimensions[col].width = w
        wo.freeze_panes = "A2"

    rs = wb.create_sheet("Resumen")
    lineas = [
        ("Entrega", nombre_entrega), ("Archivo origen", origen), ("Catastro usado", catastro_txt), ("", ""),
        ("Cuentas analizadas", res["cuentas"]),
        ("No analizadas (NO APLICA ENTREGA / ALGUNAS NO APROBADAS)", len(omitidas)),
        ("OK para cargue", res["ok"]),
        ("Revisar (amarillo)", res["revisar"]), ("Devolver (rojo)", res["devolver"]), ("", ""),
        ("UR a incorporar (solo OK)", res["ur_ok"]), ("UNR a incorporar (solo OK)", res["unr_ok"]),
        ("Unidades netas (solo OK)", res["neto_ok"]), ("", ""),
        ("UR reportadas (todas)", res["ur_todo"]), ("UNR reportadas (todas)", res["unr_todo"]), ("", ""),
        ("Cambios de tipo productor solicitados", res["cambios_tipo"]),
        ("   residencial → mixto/comercial", res["cambios_sube"]),
        ("   mixto/comercial → residencial", res["cambios_baja"]),
        ("Cambios de tipo productor aplicables (OK)", res["cambios_aplicables"]), ("", ""),
        ("Hallazgos (cuentas por tipo)", ""),
    ]
    for c, n in sorted(res["por_categoria"].items(), key=lambda x: -x[1]):
        lineas.append((f"   [{reglas.NIVEL[c]}] {c}", n))
    for a, b in lineas:
        rs.append([a, b])
    rs.column_dimensions["A"].width = 62
    rs.column_dimensions["B"].width = 60
    for c in rs["A"]:
        if c.value and not str(c.value).startswith("   "):
            c.font = Font(bold=True)
    wb.move_sheet("Resumen", offset=-(len(wb.sheetnames) - 1))
    wb.active = 1
    wb.save(ruta)
