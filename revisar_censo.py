"""
Revisión de censo del proveedor (correo de el Proveedor con las entregas / devoluciones).

Antes (a mano): abrir los Excel → copiar cuentas → Formato Revision Censo (validador contra el catastro) → arreglar
los -1 de los cambios de uso → Comercial a Mixto → buscar inconsistencias → armar tablas → escribir el correo.

Ahora:
  1. Busca el correo de el Proveedor en Outlook, guarda los Excel y deja la respuesta en Borradores (Responder a todos).
  2. Lo mismo, pero con los Excel que dejes en regional_a\\censo\\entrada.
  3. Solo revisar (Excel, sin correo) — para mirar antes de responder.
Siempre usa el catastro más reciente de regional_a\\datos\\catastro\\actual.
"""
import os
import re
import shutil
import sys
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))

import config  # noqa: E402
from modulos import catastro, correo, excel, historial, lector, reglas  # noqa: E402


def linea():
    print("-" * 78)


def preguntar(txt, defecto="s"):
    r = input(f"{txt} [{'S/n' if defecto == 's' else 's/N'}]: ").strip().lower()
    return (r or defecto).startswith("s")


def nombre_entrega(ruta):
    m = re.search(r"entrega\s*[-_ ]?\s*(\d+)", ruta.stem, re.I)
    base = f"Entrega {m.group(1)}" if m else ruta.stem
    if re.search(r"devoluci|devuelt", ruta.stem, re.I):
        base += " (devoluciones)"
    return base


def slug(t):
    t = re.sub(r"[^\w]+", "_", t.lower(), flags=re.UNICODE).strip("_")
    return t[:60] or "entrega"


def carpeta_nueva(sufijo=""):
    base = config.CENSO / f"revision{sufijo}_{date.today():%d_%m_%Y}"
    c, n = base, 2
    while c.exists():
        c = Path(f"{base}_{n}")
        n += 1
    (c / "archivos_origen").mkdir(parents=True)
    return c


def procesar(rutas, carpeta, cat, cat_txt):
    hist = historial.cargar(excluir=carpeta)
    entregas, salidas = [], []
    for ruta in rutas:
        print(f"\n   {ruta.name}")
        try:
            filas, omitidas, hoja = lector.leer_todo(ruta)
        except Exception as e:
            print(f"   ❌ {e}")
            continue
        fs = reglas.revisar(filas, cat, hist)
        res = reglas.resumen(fs)
        res["omitidas"] = omitidas
        nombre = nombre_entrega(ruta)
        salida = carpeta / f"revision_{slug(nombre)}.xlsx"
        excel.escribir(salida, nombre, fs, res, cat_txt, ruta.name)
        entregas.append((nombre, fs, res))
        salidas.append(salida)
        if omitidas:
            por = {}
            for o in omitidas:
                por[o["motivo"]] = por.get(o["motivo"], 0) + 1
            print("   ⏭️  No se analizan (ya vienen categorizadas): " +
                  " · ".join(f"{n} {m}" for m, n in por.items()) + "  → hoja 'No analizadas' del Excel")
        print(f"   hoja '{hoja}': {res['cuentas']} cuentas → ✅ {res['ok']} OK · 🟡 {res['revisar']} revisar · "
              f"🔴 {res['devolver']} devolver")
        print(f"   cargue (solo OK): UR {res['ur_ok']:+d} · UNR {res['unr_ok']:+d} · neto {res['neto_ok']:+d} · "
              f"cambios de tipo productor {res['cambios_tipo']} ({res['cambios_aplicables']} aplicables)")
        for c, n in sorted(res["por_categoria"].items(), key=lambda x: -x[1]):
            print(f"      [{reglas.NIVEL[c]}] {c}: {n}")
        print(f"   → {salida.name}")
    return entregas, salidas


def cargar_catastro():
    cat, txt, fecha = catastro.cargar()
    print(f"   catastro: {txt} · {len(cat):,} cuentas".replace(",", "."))
    if (date.today() - fecha.date()).days > 10:
        print(f"   ⚠️  El catastro tiene {(date.today() - fecha.date()).days} días. Si puedes, descarga uno nuevo de SISCOM.")
        if not preguntar("¿Sigo con este catastro?", "s"):
            return None
    return cat, txt, fecha


def guardar_html(carpeta, html):
    (carpeta / "correo_respuesta.html").write_text(
        f'<html><head><meta charset="utf-8"></head><body>{html}</body></html>', encoding="utf-8")


# ---------------------------------------------------------------- opción 1
def desde_outlook():
    print("1/4 Buscando correos de el Proveedor con Excel adjunto (últimos "
          f"{config.DIAS_BUSCAR} días)...")
    try:
        lista = correo.buscar_correos()
    except Exception as e:
        print(f"   No pude leer Outlook: {e}")
        return
    if not lista:
        print("   No encontré correos. Guarda los Excel en la carpeta entrada y usa la opción 2.")
        return
    for i, (_, f, asunto, adj) in enumerate(lista, start=1):
        print(f"   {i}. {f:%d/%m %H:%M}  {asunto}")
        for a in adj:
            print(f"        📎 {a}")
    r = input("¿Cuál reviso? (número, Enter = 1, 0 = ninguno): ").strip() or "1"
    if not r.isdigit() or not (1 <= int(r) <= len(lista)):
        return
    item, _, asunto, _ = lista[int(r) - 1]

    print("2/4 Leyendo catastro...")
    c = cargar_catastro()
    if not c:
        return
    cat, cat_txt, cat_fecha = c
    carpeta = carpeta_nueva()
    rutas = correo.guardar_adjuntos(item, carpeta / "archivos_origen")
    print(f"3/4 Revisando {len(rutas)} archivo(s) → {carpeta.name}")
    entregas, salidas = procesar(rutas, carpeta, cat, cat_txt)
    if not entregas:
        return
    html = correo.html_respuesta(entregas, cat_fecha)
    guardar_html(carpeta, html)
    print("4/4 Creando la respuesta (Responder a todos) en Borradores...")
    correo.borrador_respuesta(item, html, salidas)
    print("   ✅ Borrador listo y abierto. REVÍSALO antes de enviar (no se envía solo).")
    print(f"   Carpeta: {carpeta}")


# ---------------------------------------------------------------- opción 2 y 3
def desde_carpeta(con_correo=True):
    config.ENTRADA.mkdir(parents=True, exist_ok=True)
    rutas = [p for p in sorted(config.ENTRADA.iterdir())
             if p.suffix.lower() in config.EXTENSIONES and not p.name.startswith("~$")]
    if not rutas:
        print(f"No hay Excel en:\n   {config.ENTRADA}\nDeja ahí los archivos de el Proveedor y repite.")
        return
    print("Archivos a revisar:")
    for p in rutas:
        print(f"   📎 {p.name}")
    print("1/3 Leyendo catastro...")
    c = cargar_catastro()
    if not c:
        return
    cat, cat_txt, cat_fecha = c
    carpeta = carpeta_nueva("" if con_correo else "_prueba")
    movidos = []
    for p in rutas:
        destino = carpeta / "archivos_origen" / p.name
        shutil.copy2(p, destino) if not con_correo else shutil.move(str(p), destino)
        movidos.append(destino)
    print(f"2/3 Revisando → {carpeta.name}")
    entregas, salidas = procesar(movidos, carpeta, cat, cat_txt)
    if not entregas:
        return
    html = correo.html_respuesta(entregas, cat_fecha)
    guardar_html(carpeta, html)
    if not con_correo:
        print(f"3/3 Listo (sin correo). Mira el Excel y 'correo_respuesta.html' en:\n   {carpeta}")
        print("   Los archivos de entrada se quedaron en la carpeta entrada (solo se copiaron).")
        return
    print("3/3 Creando el borrador en Outlook...")
    original = correo.buscar_original_por_adjunto([p.name for p in rutas])
    try:
        if original is not None:
            correo.borrador_respuesta(original, html, salidas)
            print("   ✅ Encontré el correo de el Proveedor: respuesta (Responder a todos) en Borradores.")
        else:
            asunto = "RE: Revisión censo del proveedor - " + ", ".join(n for n, _, _ in entregas)
            correo.borrador_nuevo(asunto, html, salidas)
            print("   ✅ No encontré el correo original: correo nuevo en Borradores (revisa el asunto).")
    except Exception as e:
        print(f"   ❌ No pude crear el borrador: {e}\n   El texto quedó en {carpeta / 'correo_respuesta.html'}")
    print(f"   Carpeta: {carpeta}")


def main():
    while True:
        linea()
        print("REVISIÓN DE CENSO DEL PROVEEDOR")
        print("  1. Desde el correo de el Proveedor (Outlook) → Excel + respuesta en Borradores")
        print("  2. Desde la carpeta censo\\entrada  → Excel + respuesta en Borradores")
        print("  3. Solo revisar los de censo\\entrada (sin correo, no mueve nada)")
        print("  4. Abrir la carpeta de censo")
        print("  0. Salir")
        op = input("Opción: ").strip()
        linea()
        try:
            if op == "1":
                desde_outlook()
            elif op == "2":
                desde_carpeta(True)
            elif op == "3":
                desde_carpeta(False)
            elif op == "4":
                os.startfile(config.CENSO)  # noqa
            elif op == "0":
                return
        except PermissionError as e:
            print(f"❌ Archivo abierto o bloqueado: {e}\n   Cierra el Excel y repite.")
        except Exception as e:
            print(f"❌ Error: {e}")


if __name__ == "__main__":
    main()
