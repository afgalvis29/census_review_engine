"""
config.py — Revisión de censo del proveedor (devoluciones / entregas que manda el Proveedor).

Réplica de las revisiones del 10-11-2026 (Entregas 1 y 2) y del 18-11-2026 (Entrega 6).
Solo cambia algo aquí si cambia el proceso.
"""
from pathlib import Path


def _raiz_onedrive():
    for p in Path(__file__).resolve().parents:
        if p.name.lower().startswith("onedrive"):
            return p
    return Path(r"C:\Users\usuario\OneDrive - Empresa")


RAIZ = _raiz_onedrive()
CENSO = RAIZ / "regional_a" / "censo"
ENTRADA = CENSO / "entrada"            # opción 2: aquí dejas los Excel de el Proveedor
# Cada corrida crea: censo\revision_DD_MM_AAAA\  (archivos_origen\ + revision_*.xlsx)

# Catastro: el MISMO que usan todas las herramientas de Regional A (solo el último .bz2 en "actual").
CATASTRO_ACTUAL = RAIZ / "regional_a" / "datos" / "catastro" / "actual"
CATASTRO_HISTORICO = RAIZ / "regional_a" / "datos" / "catastro" / "historico"

# Criterio manual acordado: la herramienta de Desarrollo usa "Mixto" como la definición de unidad comercial.
# Por eso "Comercial" se vuelve "Mixto" antes de comparar con el catastro.
MAPA_TIPO = {"comercial": "Mixto", "comercio": "Mixto", "mixto": "Mixto", "residencial": "Residencial"}   # (23-11) el Proveedor también escribe "Comercio"

# Correo de respuesta (igual al del 10-11-2026). Si la herramienta encuentra el correo original en Outlook,
# usa "Responder a todos" y estos datos no se usan.
CORREO = {
    "para": "usuario@empresa.com",
    "cc": "desarrollo@empresa.com; gerencia@empresa.com; jefe@empresa.com",
    "saludo": "el Proveedor",
}

# Para encontrar el correo de el Proveedor en Outlook (opción 1)
REMITENTES = ["proveedor_censo", "proveedor censo"]   # parte del correo o del nombre, en minúscula
DIAS_BUSCAR = 20
EXTENSIONES = (".xlsx", ".xlsm", ".xls")

MAX_FILAS_TABLA_CORREO = 25   # en el correo; el detalle completo va en el Excel
