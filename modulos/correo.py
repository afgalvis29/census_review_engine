"""Correo de respuesta a el Proveedor (mismo estilo del 10-11-2026) y conexión con Outlook.
Nunca envía: deja el borrador abierto para que lo revises."""
import subprocess
import sys
from datetime import datetime, timedelta
from html import escape

import config

from . import reglas

P = 'font-family:Calibri,Arial,sans-serif;font-size:11pt;margin:0 0 10px 0;'
TABLA = 'border-collapse:collapse;font-family:Calibri,Arial,sans-serif;font-size:10pt;margin:0 0 12px 0;'
TH = 'border:1px solid #9BC2E6;background:#1F4E78;color:#fff;padding:3px 6px;text-align:center;'
TD = 'border:1px solid #9BC2E6;padding:3px 6px;text-align:center;'
TDL = 'border:1px solid #9BC2E6;padding:3px 6px;text-align:left;'


def _p(t, extra=""):
    return f'<p style="{P}{extra}">{t}</p>'


def _n(x):
    return f"{x:,}".replace(",", ".")


def _tabla(encabezado, filas, izq=()):
    h = "".join(f'<th style="{TH}">{escape(str(c))}</th>' for c in encabezado)
    cuerpo = ""
    for f in filas:
        cuerpo += "<tr>" + "".join(
            f'<td style="{TDL if i in izq else TD}">{escape(str(v))}</td>' for i, v in enumerate(f)) + "</tr>"
    return f'<table style="{TABLA}"><tr>{h}</tr>{cuerpo}</table>'


ENC_CUENTAS = ["Cuenta contrato servicio", "Tipo productor", "UR catastro ALDC", "UR del proveedor",
               "UNR catastro ALDC", "UNR del proveedor", "Clase de uso catastro", "Novedad"]


def _tabla_cuentas(lista, texto_de):
    tope = config.MAX_FILAS_TABLA_CORREO
    filas = [[r["cuenta"], r["tipo"], "" if r["ur_cat"] is None else r["ur_cat"], r["ur_tot"],
              "" if r["unr_cat"] is None else r["unr_cat"], r["unr_tot"], r["clase_cat"] or "-", texto_de(r)]
             for r in lista[:tope]]
    t = _tabla(ENC_CUENTAS, filas, izq=(7,))
    if len(lista) > tope:
        t += _p(f"<i>… y {len(lista) - tope} cuenta(s) más en el Excel adjunto (hoja Revisión).</i>")
    return t


def _texto(cat):
    """Texto de la sección + las otras novedades que bloquean esa cuenta (cada cuenta sale una sola vez)."""
    def f(r):
        principal = [t for c, t in r["hallazgos"] if c == cat]
        otras = [t for c, t in r["hallazgos"] if c != cat and reglas.NIVEL[c] != reglas.AVISO]
        return " ".join(principal + [f"Además: {t}" for t in otras])
    return f


# orden y título de cada punto del correo (solo salen los que tienen cuentas)
SECCIONES = [
    (reglas.C_NO_CATASTRO, "Cuentas que no existen en nuestro catastro",
     "Estas cuentas no aparecen en el catastro actual; no se pueden cargar."),
    (reglas.C_NEGATIVO, "Totales negativos",
     "Al sumar lo reportado a la base, la cuenta queda con unidades negativas. Se devuelven para corrección."),
    (reglas.C_FORMULA, "Unidades sin valor",
     "Las columnas de unidades vienen vacías o con fórmulas sin calcular."),
    (reglas.C_SIN_CAMBIO, "Novedad que no cambia ninguna unidad",
     "Vienen marcadas como incorporación/cambio de uso, pero las unidades reportadas no cambian nada frente a "
     "nuestro catastro actual. Se devuelven."),
    (reglas.C_MIXTO_SIN_UNR, "Reportadas como mixto/comercial sin unidades no residenciales",
     "Las reportan como mixto/comercial, pero el catastro actual no tiene UNR y tampoco reportan incorporación de "
     "UNR (SISCOM no acepta un no residencial sin UNR). Se devuelven."),
    (reglas.C_RES_CON_UNR, "Reportadas como residenciales con unidades no residenciales",
     "Son cambios de uso reportados como residenciales, pero quedan con UNR. SISCOM no acepta una cuenta residencial "
     "con unidades no residenciales. Agradezco confirmar si son mixtas (comerciales) o si sobra la UNR. Se devuelven."),
    (reglas.C_RES_SIN_UR, "Reportadas como residenciales sin unidades residenciales",
     "Las reportan como residenciales, pero quedan con 0 UR. SISCOM no acepta una cuenta residencial sin unidades "
     "residenciales. Se devuelven."),
    (reglas.C_BASE, "Inconsistencia con el catastro actual",
     "La base que usó del proveedor (UR/UNR actual) no coincide con nuestro catastro, así que el total reportado "
     "no es confiable. No se incluyen en el cargue hasta que se valide."),
    (reglas.C_BAJA, "Cambio de comercial a residencial",
     "Pasan de mixto/comercial a residencial. Aplicar lo reportado afectaría negativamente la facturación, por eso "
     "no se incluyen en el cargue hasta que se valide."),
    (reglas.C_TIPIF, "Tipificación que no cuadra con las unidades",
     "La tipificación (0 = cambio de uso, 1 = incorporación, 2 = ambas) no coincide con lo que realmente cambia en "
     "las unidades frente a nuestro catastro."),
    (reglas.C_REPETIDA, "Cuentas repetidas", "La misma cuenta aparece más de una vez en el archivo."),
    # (23-11-2026) informativo: NO se devuelven, se cargan como comerciales
    (reglas.C_RECLASIFICADA, "Incorporaciones de UNR reportadas como residenciales",
     "Son incorporaciones que agregan unidades no residenciales, pero vienen marcadas como residenciales. No se "
     "devuelven: se cargan con clase de uso comercial (0201). Solo para su conocimiento."),
]


def html_respuesta(entregas, catastro_fecha):
    """entregas: lista de (nombre, filas, resumen)."""
    saludo = "Buenos días" if datetime.now().hour < 12 else "Buenas tardes"
    nombres = " y ".join(n for n, _, _ in entregas) if len(entregas) <= 3 else "las entregas adjuntas"
    h = _p(f"{saludo} {config.CORREO['saludo']},")
    h += _p(f"Una vez revisada la información reportada por del proveedor contra nuestro catastro actual "
            f"(SISCOM, corte {catastro_fecha:%d/%m/%Y}), presento el siguiente resumen de {escape(nombres)}.")

    h += _p("<b>Resumen general</b>")
    filas, tot = [], dict.fromkeys(["c", "ok", "ur", "unr", "neto", "cam", "camok", "rev", "dev"], 0)
    for n, _, s in entregas:
        filas.append([n, s["cuentas"], s["ok"], s["ur_ok"], s["unr_ok"], s["neto_ok"],
                      f"{s['cambios_tipo']} ({s['cambios_aplicables']} aplicables)", s["revisar"], s["devolver"]])
        for k, v in (("c", s["cuentas"]), ("ok", s["ok"]), ("ur", s["ur_ok"]), ("unr", s["unr_ok"]),
                     ("neto", s["neto_ok"]), ("cam", s["cambios_tipo"]), ("camok", s["cambios_aplicables"]),
                     ("rev", s["revisar"]), ("dev", s["devolver"])):
            tot[k] += v
    if len(entregas) > 1:
        filas.append(["Total", tot["c"], tot["ok"], tot["ur"], tot["unr"], tot["neto"],
                      f"{tot['cam']} ({tot['camok']} aplicables)", tot["rev"], tot["dev"]])
    h += _tabla(["", "Cuentas recibidas", "Cuentas para cargue", "UR", "UNR", "Unidades netas",
                 "Cambios de tipo productor", "Para revisar", "Para devolver"], filas)
    h += _p("<i>(Las cifras de cargue ya excluyen las cuentas para revisar o devolver descritas abajo.)</i>")

    hay_hallazgos = False
    for i, (n, fs, s) in enumerate(entregas, start=1):
        h += _p(f"<b>{i}. {escape(n)}</b>")
        sub = 0
        ya = set()
        for cat, titulo, intro in SECCIONES:
            lista = [r for r in fs if cat in r["categorias"] and r["fila"] not in ya]
            ya |= {r["fila"] for r in lista}
            if not lista:
                continue
            sub += 1
            if reglas.NIVEL[cat] != reglas.AVISO:
                hay_hallazgos = True
            h += _p(f"<b>{i}.{sub} {titulo}</b> ({len(lista)} cuenta{'s' if len(lista) != 1 else ''}). {intro}")
            h += _tabla_cuentas(lista, _texto(cat))
        sub += 1
        h += _p(f"<b>{i}.{sub} Unidades a incorporar.</b> Sin las cuentas anteriores, el cargue queda así: "
                f"{_n(s['ok'])} cuentas, con {_n(s['ur_ok'])} UR y {_n(s['unr_ok'])} UNR, para un total de "
                f"{_n(s['neto_ok'])} unidades netas.")
        sub += 1
        if s["cambios_tipo"]:
            h += _p(f"<b>{i}.{sub} Cambios de tipo productor.</b> del proveedor solicita {s['cambios_tipo']} "
                    f"cambio(s): {s['cambios_sube']} de residencial a mixto/comercial y {s['cambios_baja']} de "
                    f"mixto/comercial a residencial. Descontando las cuentas en revisión, los cambios aplicables "
                    f"son {s['cambios_aplicables']}.")
        else:
            h += _p(f"<b>{i}.{sub} Cambios de tipo productor.</b> No se solicitan cambios de tipo productor.")

    if hay_hallazgos:
        h += _p("<b>Solicitud:</b> agradezco su apoyo para validar con del proveedor las cuentas señaladas en los "
                "puntos anteriores. El detalle completo está en el Excel adjunto (hoja <i>Revisión</i>, columnas "
                "<i>Estado revisión</i> y <i>Observaciones</i>).")
        h += _p("Quedo atento a sus indicaciones para proceder con el cargue después de las correcciones.")
    else:
        h += _p("No se encontraron inconsistencias. Quedo atento a sus indicaciones para proceder con el cargue.")
    h += _p("Cordialmente,")
    return h


# ------------------------------------------------------------------ Outlook
def _outlook():
    try:
        import win32com.client  # noqa: F401
    except ImportError:
        subprocess.run([sys.executable, "-m", "pip", "install", "-q", "pywin32"], check=False)
        raise RuntimeError("se instaló el conector de Outlook: CIERRA el menú, ábrelo otra vez y repite la opción")
    import win32com.client
    return win32com.client.Dispatch("Outlook.Application")


def _remitente(item):
    t = ""
    for attr in ("SenderEmailAddress", "SenderName"):
        try:
            t += " " + str(getattr(item, attr) or "")
        except Exception:
            pass
    return t.lower()


def buscar_correos():
    """Correos recientes de el Proveedor (bandeja de entrada) con Excel adjunto. Devuelve lista de (item, fecha, asunto, adjuntos)."""
    ol = _outlook()
    bandeja = ol.GetNamespace("MAPI").GetDefaultFolder(6)
    items = bandeja.Items
    items.Sort("[ReceivedTime]", True)
    desde = datetime.now() - timedelta(days=config.DIAS_BUSCAR)
    encontrados = []
    for it in items:
        try:
            recibido = it.ReceivedTime
            if datetime(recibido.year, recibido.month, recibido.day) < desde:
                break
            if not any(x in _remitente(it) for x in config.REMITENTES):
                continue
            adj = [it.Attachments.Item(i).FileName for i in range(1, it.Attachments.Count + 1)]
            excel = [a for a in adj if a.lower().endswith(config.EXTENSIONES)]
            if excel:
                encontrados.append((it, recibido, it.Subject, excel))
        except Exception:
            continue
        if len(encontrados) >= 10:
            break
    return encontrados


def guardar_adjuntos(item, carpeta):
    rutas = []
    for i in range(1, item.Attachments.Count + 1):
        a = item.Attachments.Item(i)
        if a.FileName.lower().endswith(config.EXTENSIONES):
            destino = carpeta / a.FileName
            a.SaveAsFile(str(destino))
            rutas.append(destino)
    return rutas


def buscar_original_por_adjunto(nombres):
    """Para la opción 2: busca el correo de el Proveedor que traía esos mismos archivos."""
    try:
        objetivo = {n.lower() for n in nombres}
        for it, _, _, excel in buscar_correos():
            if objetivo & {e.lower() for e in excel}:
                return it
    except Exception:
        pass
    return None


def _insertar(m, html):
    m.Display(False)
    cuerpo = m.HTMLBody or ""
    i = cuerpo.lower().find("<body")
    if i >= 0:
        j = cuerpo.find(">", i) + 1
        m.HTMLBody = cuerpo[:j] + html + cuerpo[j:]
    else:
        m.HTMLBody = html + cuerpo


def borrador_respuesta(original, html, adjuntos):
    """Responder a todos al correo de el Proveedor (conserva el hilo, el asunto RE: y los CC)."""
    m = original.ReplyAll()
    for a in adjuntos:
        m.Attachments.Add(str(a))
    _insertar(m, html)
    m.Save()
    return m


def borrador_nuevo(asunto, html, adjuntos):
    ol = _outlook()
    m = ol.CreateItem(0)
    m.To, m.CC, m.Subject = config.CORREO["para"], config.CORREO["cc"], asunto
    for a in adjuntos:
        m.Attachments.Add(str(a))
    _insertar(m, html)
    m.Save()
    return m
