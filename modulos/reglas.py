"""Reglas de la revisión del censo (las mismas del validador manual de Analista, verificadas fila por fila con las
revisiones del 10-11-2026 y del 18-11-2026) + las alertas que antes se buscaban a mano.

Columnas iguales a la revisión manual:
  Total UR del proveedor  = UR actual (base del proveedor) + UR reportada   (si reportan -1 queda la resta)
  Diferencia UR             = Total UR del proveedor - UR del catastro
  Validador de Unidades     = "Si Cambio" si cambia UR o UNR
  Clase de uso catastro     = "Mixto" si el catastro tiene UNR > 0; si no, "Residencial"
  Tipo productor            = el que reporta del proveedor, con Comercial → Mixto (criterio acordado)
  Validador de Clase de Uso = "Cambio" si Tipo productor ≠ Clase de uso catastro
  Alerta                    = "Baja" si pasa de Mixto (catastro) a Residencial (reportado): baja la facturación
"""
import config

OK, REVISAR, DEVOLVER, AVISO = "OK para cargue", "Revisar", "Devolver", "Aviso"
NOMBRE_TIPIF = {"0": "Cambio de uso", "1": "Incorporación", "2": "Ambas"}

# categorías (para el resumen y el correo)
C_NO_CATASTRO = "No está en el catastro"
C_REPETIDA = "Cuenta repetida en el archivo"
C_BASE = "Base del proveedor distinta al catastro"
C_NEGATIVO = "Total negativo"
C_FORMULA = "Unidades vacías o con fórmula sin valor"
C_BAJA = "Pasa de comercial a residencial (baja la facturación)"
C_TIPIF = "Tipificación no cuadra con las unidades"
C_MIXTO_SIN_UNR = "Mixto/comercial que queda sin UNR"
C_SIN_CAMBIO = "Novedad que no cambia ninguna unidad"
C_DESOCUPADO = "Reporta desocupados"
C_RES_CON_UNR = "Residencial que queda con UNR"
C_RES_SIN_UR = "Residencial que queda sin UR"
C_INACTIVA = "Cuenta inactiva en el catastro"
C_YA_REVISADA = "Ya estaba en una revisión anterior"
C_RECLASIFICADA = "Incorporación de UNR reportada como residencial: pasa a comercial (0201)"

NIVEL = {C_NO_CATASTRO: DEVOLVER, C_NEGATIVO: DEVOLVER, C_FORMULA: DEVOLVER,
         C_REPETIDA: REVISAR, C_BASE: REVISAR, C_BAJA: REVISAR, C_TIPIF: REVISAR, C_MIXTO_SIN_UNR: DEVOLVER, C_SIN_CAMBIO: DEVOLVER,
         C_DESOCUPADO: AVISO, C_RES_CON_UNR: DEVOLVER, C_RES_SIN_UR: DEVOLVER, C_INACTIVA: AVISO, C_YA_REVISADA: AVISO,
         C_RECLASIFICADA: AVISO}


def tipo_productor(txt):
    return config.MAPA_TIPO.get(txt.strip().lower(), txt.strip().title() or "(vacío)")


def clase(unr):
    return "Mixto" if unr > 0 else "Residencial"


# (23-11-2026) Código de clase de uso para el cargue en SISCOM (SISCOM solo acepta el CÓDIGO, no el texto).
# TIPO_PRODUCTOR del catastro ya viene con el código y el 0 inicial (012, 0201, 073, 0801...).
# Residencial 011-016 · Multiusuario residencial 071-076 · Pequeño productor 0201-0203 · Gran productor 05xx ·
# Multiusuario no residencial 08xx (homologacion_actualizaciones.xlsx).
DESC_CLASE = {"011": "Residencial Estrato 1", "012": "Residencial Estrato 2", "013": "Residencial Estrato 3",
              "014": "Residencial Estrato 4", "015": "Residencial Estrato 5", "016": "Residencial Estrato 6",
              "0201": "Pequ. Prod. Comercial", "0202": "Pequ. Prod. Industrial", "0203": "Pequ. Prod. Oficial"}


def _familia(codigo):
    n = codigo.lstrip("0")
    if not n:
        return ""
    if n[0] == "1":
        return "residencial"
    if n[0] == "7":
        return "multi_res"
    if n[0] == "8":
        return "multi_nores"
    if n[0] in "25":
        return "no_residencial"
    return ""


def codigo_para_cargue(actual, desc_actual, estrato, clase_final):
    """Devuelve (código, descripción, nota). clase_final = 'Mixto' (queda con UNR) o 'Residencial'.
    Regla igual a NÚCLEO: con UNR -> no residencial (0201 si era residencial); sin UNR -> 01 + estrato.
    Si la cuenta ya es no residencial y sigue con UNR, se respeta su código (no se baja un 0501 o un 0202 a 0201)."""
    actual = (actual or "").strip()
    estrato = (estrato or "").strip()
    fam = _familia(actual)
    if clase_final == "Mixto":
        if fam in ("no_residencial", "multi_nores"):
            return actual, desc_actual, ""
        if fam == "multi_res":
            return "", "", "Multiusuario residencial que queda con UNR: no va por cargue masivo (uno a uno en SISCOM)"
        return "0201", DESC_CLASE["0201"], "Pasa de residencial a comercial"
    # queda residencial (UNR = 0)
    if fam == "multi_res":
        return actual, desc_actual, ""
    if fam == "multi_nores":
        return "", "", "Multiusuario no residencial que queda sin UNR: no va por cargue masivo (uno a uno en SISCOM)"
    if estrato not in tuple("123456"):
        return "", "", f"Estrato '{estrato}' en el catastro: no se puede armar la clase residencial (definir a mano)"
    nuevo = "01" + estrato
    if fam == "residencial" and actual == nuevo:
        return actual, desc_actual, ""
    nota = "Pasa de comercial a residencial" if fam in ("no_residencial", "") else "Clase residencial ajustada al estrato"
    return nuevo, DESC_CLASE[nuevo], nota


def novedad_calculada(dur, dunr):
    neto = dur + dunr
    if dur == 0 and dunr == 0:
        return "Sin cambio"
    if neto > 0 and (dur < 0 or dunr < 0):
        return "Ambas"
    if neto > 0:
        return "Incorporación"
    if neto == 0:
        return "Cambio de uso"
    return "Retiro"


def _tipif_cuadra(rep, calc):
    if rep == "0":
        return calc == "Cambio de uso"
    if rep == "1":
        return calc in ("Incorporación", "Ambas")
    if rep == "2":
        return calc in ("Ambas", "Incorporación")
    return False


def _texto_tipif(rep, calc, r):
    nombre = NOMBRE_TIPIF.get(rep, f"'{r['tipificacion_txt'] or 'vacío'}'")
    if calc == "Sin cambio":
        return f"Marcada como {nombre} pero no cambia ninguna unidad frente al catastro."
    if rep == "0" and calc in ("Incorporación", "Ambas"):
        return (f"Marcada como cambio de uso pero suma {r['neto']:+d} unidad(es) neta(s): en la práctica es una "
                f"incorporación. Si fuera solo cambio de uso, las UR que pasan a comercio deberían restarse.")
    if calc == "Retiro":
        return f"Marcada como {nombre} pero se pierden {abs(r['neto'])} unidad(es) neta(s) (retiro sin soporte)."
    if rep in ("1", "2") and calc == "Cambio de uso":
        return f"Marcada como {nombre} pero el neto es 0: es solo un cambio de uso, no incorpora unidades."
    return f"Marcada como {nombre} pero las unidades muestran: {calc}."


def revisar(filas, cat, historial=None):
    """Aplica las reglas a las filas leídas. Devuelve la lista de filas con todos los campos calculados."""
    historial = historial or {}
    vistas = {}
    for r in filas:
        vistas.setdefault(r["cuenta"], []).append(r["fila"])

    salida = []
    for r in filas:
        r = dict(r)
        r["tipo"] = tipo_productor(r["tipo_rep"])
        hall = []   # (categoría, texto)

        if None in (r["ur_base"], r["unr_base"], r["ur_rep"], r["unr_rep"]):
            hall.append((C_FORMULA, "Alguna columna de unidades viene con fórmula sin valor o texto: no se puede validar."))
            for k in ("ur_base", "unr_base", "ur_rep", "unr_rep"):
                r[k] = r[k] or 0
        r["ur_des"] = r["ur_des"] or 0
        r["unr_des"] = r["unr_des"] or 0

        r["ur_tot"] = r["ur_base"] + r["ur_rep"]
        r["unr_tot"] = r["unr_base"] + r["unr_rep"]

        en_cat = r["cuenta"] in cat.index
        r["en_catastro"] = en_cat
        if en_cat:
            c = cat.loc[r["cuenta"]]
            r["ur_cat"], r["unr_cat"] = int(c["UH"]), int(c["UNH"])
            r["urd_cat"], r["unrd_cat"] = int(c["UHD"]), int(c["UNHD"])
            r["clase_uso_cat"] = c["DESCRIPCION_TIPOPRODUCTOR"]
            r["codigo_cat"] = str(c["TIPO_PRODUCTOR"]).strip()
            r["estrato_cat"] = str(c["ESTRATO"]).strip()
            r["estado_cat"], r["ciclo"] = c["ESTADO"], c["CICLO"]
        else:
            r["ur_cat"] = r["unr_cat"] = r["urd_cat"] = r["unrd_cat"] = None
            r["clase_uso_cat"] = r["estado_cat"] = r["ciclo"] = ""
            r["codigo_cat"] = r["estrato_cat"] = ""
            hall.append((C_NO_CATASTRO, "La cuenta no existe en el catastro actual de SISCOM."))

        if en_cat:
            r["dif_ur"] = r["ur_tot"] - r["ur_cat"]
            r["dif_unr"] = r["unr_tot"] - r["unr_cat"]
            r["neto"] = r["dif_ur"] + r["dif_unr"]
            r["val_unidades"] = "Si Cambio" if (r["dif_ur"] or r["dif_unr"]) else "No Cambio"
            # (23-11-2026, regla de Analista) Si es INCORPORACIÓN (tipificación 1 o 2, y las unidades lo confirman) y
            # agregan UNR pero la dejan como Residencial, no se devuelve: es un error de etiqueta y la clase se corrige
            # sola a comercial (0201). Solo el CAMBIO DE USO (0) con UR/UNR que no cuadran con la clase se devuelve.
            r["reclasificada"] = False
            if (r["tipo"] == "Residencial" and r["unr_tot"] > 0 and r["dif_unr"] > 0
                    and r["tipificacion"] in ("1", "2")
                    and novedad_calculada(r["dif_ur"], r["dif_unr"]) in ("Incorporación", "Ambas")):
                r["tipo"] = "Mixto"
                r["reclasificada"] = True
                hall.append((C_RECLASIFICADA, f"La reportan como Residencial pero incorporan {r['dif_unr']} UNR (queda con "
                                              f"{r['unr_tot']} UNR): se carga como comercial (0201), no se devuelve."))
            r["clase_cat"] = clase(r["unr_cat"])
            r["val_clase"] = "Cambio" if r["tipo"] != r["clase_cat"] else "No Cambio"
            r["alerta"] = "Baja" if (r["tipo"] == "Residencial" and r["clase_cat"] == "Mixto") else "Bueno"
            r["clase_final"] = clase(r["unr_tot"])
            r["novedad_calc"] = novedad_calculada(r["dif_ur"], r["dif_unr"])
            if r["clase_final"] != r["clase_cat"]:
                r["cambio_clase"] = f"{r['clase_cat']} → {r['clase_final']}"
            else:
                r["cambio_clase"] = ""
            r["codigo_cargue"], r["desc_cargue"], r["nota_codigo"] = codigo_para_cargue(
                r["codigo_cat"], r["clase_uso_cat"], r["estrato_cat"], r["clase_final"])
            r["cambia_codigo"] = "Sí" if r["codigo_cargue"] and r["codigo_cargue"] != r["codigo_cat"] else "No"

            if r["ur_base"] != r["ur_cat"] or r["unr_base"] != r["unr_cat"]:
                hall.append((C_BASE, f"Su base dice {r['ur_base']} UR / {r['unr_base']} UNR y nuestro catastro tiene "
                                     f"{r['ur_cat']} UR / {r['unr_cat']} UNR; el total reportado no es confiable."))
            if r["ur_tot"] < 0 or r["unr_tot"] < 0:
                hall.append((C_NEGATIVO, f"Al sumar lo reportado queda {r['ur_tot']} UR / {r['unr_tot']} UNR: "
                                         f"restan más unidades de las que tiene la cuenta."))
            if r["alerta"] == "Baja":
                hall.append((C_BAJA, "Pasa de comercial (mixto) a residencial: afecta negativamente la facturación."))
            if not _tipif_cuadra(r["tipificacion"], r["novedad_calc"]):
                categoria = C_SIN_CAMBIO if (r["novedad_calc"] == "Sin cambio" and r["tipificacion"] in ("0", "1", "2")) else C_TIPIF
                hall.append((categoria, _texto_tipif(r["tipificacion"], r["novedad_calc"], r)))
            if r["tipo"] == "Mixto" and r["unr_tot"] <= 0 and r["ur_tot"] >= 0:
                hall.append((C_MIXTO_SIN_UNR, f"La reportan como {r['tipo_rep'] or 'Mixto'} pero el catastro actual no tiene UNR y no reportan "
                                              f"incorporación de UNR (queda con 0). Se devuelve: como no residencial SISCOM no la acepta sin UNR."))
            # (20-11-2026) SISCOM rechaza: "Cuenta reportada como residencial no puede tener unidades no residenciales"
            #             y "Cuenta reportada como residencial sin unidades residenciales". Se DEVUELVEN.
            #             (23-11) Las incorporaciones de UNR ya se reclasificaron arriba: aquí solo llegan cambios de uso.
            if r["tipo"] == "Residencial" and r["unr_tot"] > 0:
                hall.append((C_RES_CON_UNR, f"La reportan como Residencial pero queda con {r['unr_tot']} UNR. SISCOM no "
                                            f"acepta una cuenta residencial con unidades no residenciales: confirmar si "
                                            f"es mixta (comercial) o si sobra la UNR."))
            if r["tipo"] == "Residencial" and r["ur_tot"] == 0:
                hall.append((C_RES_SIN_UR, f"La reportan como Residencial pero queda con 0 UR ({r['unr_tot']} UNR). SISCOM "
                                           f"no acepta una cuenta residencial sin unidades residenciales."))
            if r["estado_cat"] and r["estado_cat"] != "S":
                hall.append((C_INACTIVA, f"En el catastro la cuenta está inactiva (ESTADO = {r['estado_cat']})."))
        else:
            for k in ("dif_ur", "dif_unr", "neto"):
                r[k] = None
            r["val_unidades"] = r["clase_cat"] = r["val_clase"] = r["alerta"] = ""
            r["clase_final"] = clase(r["unr_tot"])
            r["novedad_calc"] = r["cambio_clase"] = ""
            r["codigo_cargue"] = r["desc_cargue"] = r["cambia_codigo"] = ""
            r["nota_codigo"] = "La cuenta no está en el catastro"

        if len(vistas[r["cuenta"]]) > 1:
            otras = [str(f) for f in vistas[r["cuenta"]] if f != r["fila"]]
            hall.append((C_REPETIDA, f"La cuenta aparece también en la(s) fila(s) {', '.join(otras)} del archivo."))
        if r["ur_des"] or r["unr_des"]:
            hall.append((C_DESOCUPADO, f"Reporta desocupados: {r['ur_des']} UR / {r['unr_des']} UNR."))
        if r["cuenta"] in historial:
            hall.append((C_YA_REVISADA, "Ya estaba en: " + ", ".join(historial[r["cuenta"]]) + "."))

        niveles = {NIVEL[c] for c, _ in hall}
        r["estado"] = DEVOLVER if DEVOLVER in niveles else REVISAR if REVISAR in niveles else OK
        r["hallazgos"] = hall
        r["categorias"] = [c for c, _ in hall]
        r["observaciones"] = " | ".join(t for _, t in hall)
        salida.append(r)
    return salida


def resumen(filas):
    """Cifras para el correo y la hoja Resumen. 'Aplicable' = solo filas OK para cargue."""
    ok = [r for r in filas if r["estado"] == OK]

    def s(lst, k):
        return sum((r[k] or 0) for r in lst)

    def cambios(lst):
        sube = sum(1 for r in lst if r.get("val_clase") == "Cambio" and r["tipo"] == "Mixto")
        baja = sum(1 for r in lst if r.get("val_clase") == "Cambio" and r["tipo"] == "Residencial")
        return sube, baja

    sube_t, baja_t = cambios(filas)
    sube_ok, baja_ok = cambios(ok)
    cat_cuenta = {}
    for r in filas:
        for c in set(r["categorias"]):
            cat_cuenta[c] = cat_cuenta.get(c, 0) + 1
    return {
        "cuentas": len(filas), "ok": len(ok),
        "revisar": sum(1 for r in filas if r["estado"] == REVISAR),
        "devolver": sum(1 for r in filas if r["estado"] == DEVOLVER),
        "ur_ok": s(ok, "dif_ur"), "unr_ok": s(ok, "dif_unr"), "neto_ok": s(ok, "neto"),
        "ur_todo": s(filas, "dif_ur"), "unr_todo": s(filas, "dif_unr"),
        "cambios_tipo": sube_t + baja_t, "cambios_sube": sube_t, "cambios_baja": baja_t,
        "cambios_aplicables": sube_ok + baja_ok,
        "por_categoria": cat_cuenta,
    }
