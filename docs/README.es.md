# Revisión de censo Contratista de censo (`auto_revision_censo`)

Hace por ti la revisión de los Excel de censo que manda el proveedor (entregas y devoluciones de Contratista de censo) y deja
la respuesta en **Borradores** de Outlook. **Nunca envía nada sola.**

## Primera vez
1. Doble clic en `instalar.bat` (crea el Python de la herramienta, fuera de OneDrive).
2. Después, siempre: doble clic en `menu.bat`.

## Menú
| Opción | Qué hace |
|---|---|
| 1 | Busca en Outlook el correo de el proveedor con Excel (últimos 20 días), guarda los adjuntos, revisa y crea **Responder a todos** con los Excel de revisión adjuntos. |
| 2 | Igual, pero con los Excel que dejes en `regional_a\censo\entrada` (los mueve a la carpeta de la revisión). Si encuentra el correo original, responde en el mismo hilo; si no, crea un correo nuevo. |
| 3 | Solo revisar (sin correo, no mueve nada). Para mirar antes de responder. |
| 4 | Abre la carpeta de censo. |

Cada corrida crea `regional_a\censo\revision_DD_MM_AAAA\` con:
- `archivos_origen\` → los Excel que llegaron.
- `revision_entrega_N.xlsx` → uno por archivo. Hojas: **Resumen**, **Revisión** (verde = OK, amarillo = revisar,
  rojo = devolver; columna *Observaciones*) y **Para cargue** (solo las OK, con UR/UNR finales).
  Desde el 23-11-2026 **Para cargue** trae la clase de uso en **código** (el que acepta SISCOM): *Clase de uso actual
  (código)*, *Clase de uso para cargue (código)*, su descripción, *¿Cambia la clase?* y una nota. Regla (igual a NÚCLEO):
  queda con UNR → no residencial (de residencial pasa a **0201**; si ya era 0201, 0202, 05xx… se respeta);
  queda sin UNR → **01 + estrato** (012, 013…). Multiusuario o sin estrato → código vacío y nota (va a mano en SISCOM).
- `correo_respuesta.html` → copia del texto del correo.

## Catastro
Usa siempre el último `Planoestructuracatastroaldia*.bz2` de `regional_a\datos\catastro\actual` (el mismo de todas las
herramientas). Si tiene más de 10 días, avisa.

## Reglas (las mismas de la revisión manual, verificadas con 1.255 cuentas: Entregas 1, 2 y 6 = 100 % iguales)
- Total UR = UR actual (base de Contratista de censo) + UR reportada. Si reportan -1 (cambio de uso), queda la resta.
- Diferencia = Total − catastro. Validador de unidades: "Si Cambio" / "No Cambio".
- Clase de uso catastro: Mixto si el catastro tiene UNR > 0; si no, Residencial.
- Tipo productor: el reportado, con **Comercial → Mixto** (criterio acordado; se cambia en `config.py`, `MAPA_TIPO`).
- Validador de clase: "Cambio" si tipo productor ≠ clase del catastro. Alerta **Baja** = de Mixto a Residencial.

## Lo que marca (antes se buscaba a mano)
| Estado | Caso |
|---|---|
| 🔴 Devolver | No está en el catastro · total negativo (restan más de lo que hay) · unidades vacías/fórmula sin valor · incorporación/cambio de uso que no cambia ninguna unidad · reportada Mixto/Comercial sin UNR en catastro ni incorporada |
| 🟡 Revisar | Base de Contratista de censo ≠ catastro · baja de comercial a residencial · tipificación (0/1/2) que no cuadra con las unidades · cuenta repetida |
| Aviso (no bloquea) | Reporta desocupados · cuenta inactiva · ya estaba en una revisión anterior · **incorporación de UNR reportada como residencial** (se carga como comercial 0201) |

Para que un caso deje de bloquear, cambia su nivel en `modulos\reglas.py` (diccionario `NIVEL`).

## Residencial con UNR (regla del 23-11-2026)
- **Incorporación** (tipificación 1 o 2, las unidades lo confirman y agregan UNR) reportada como *Residencial*: NO se
  devuelve. Es un error de etiqueta: la herramienta la pasa a **Mixto** y en *Para cargue* sale con **0201**.
- **Cambio de uso** (tipificación 0) que queda Residencial con UNR, o Residencial sin UR: se **devuelve** (ahí sí las
  UR/UNR no cuadran con la clase).

## Si algo falla
- "Archivo abierto": cierra el Excel y repite.
- "se instaló el conector de Outlook": cierra el menú, ábrelo otra vez y repite.
- No encuentra el correo: guarda los Excel en `censo\entrada` y usa la opción 2.