"""
Scraper de vacantes MEP (v2): https://apps.mep.go.cr/formulario/

Cambios respecto a la v1:
  - Espera a que la tabla REALMENTE cambie después de elegir cada región
    (la v1 leía la tabla vieja y por eso repetía las mismas filas).
  - Detección del botón de página siguiente más fiable.
  - Mensajes que dicen por qué se detiene la paginación.

Instalación (una sola vez):
    python -m pip install playwright openpyxl
    python -m playwright install chromium

Uso:
    python scraper_vacantes_mep_v2.py --limite-regiones 3     # prueba
    python scraper_vacantes_mep_v2.py --headless              # todo
    python scraper_vacantes_mep_v2.py --salida todas.xlsx --ordenar-por Especialidad
"""
import argparse
import sys
import time

from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from playwright.sync_api import TimeoutError as PWTimeout
from playwright.sync_api import sync_playwright

URL = "https://apps.mep.go.cr/formulario/"
COLUMNAS = [
    "Vacante", "Dirección Regional", "Clase de Puesto", "Especialidad",
    "Institución", "Lecciones", "Rige", "Vence",
]

JS_FILAS = """
() => {
  const texto = el => (el.innerText || '').trim().replace(/\\s+/g, ' ');
  let filas = [...document.querySelectorAll('table tbody tr')]
      .map(tr => [...tr.querySelectorAll('td')].map(texto));
  if (!filas.length) {
    filas = [...document.querySelectorAll('[role=row]')]
      .map(r => [...r.querySelectorAll('[role=cell],[role=gridcell]')].map(texto));
  }
  return filas.filter(c => c.length >= 8 && /^\\d+$/.test(c[0]));
}
"""

# Botón "siguiente": primero por estructura (último botón del grupo donde está
# el número de página), luego por atributos/clases.
JS_SIGUIENTE = """
() => {
  const botones = [...document.querySelectorAll('button,a,[role=button]')];
  const num = botones.find(e => /^\\d+$/.test((e.innerText || '').trim()));
  if (num) {
    let cont = num.parentElement;
    for (let i = 0; i < 3 && cont; i++, cont = cont.parentElement) {
      const grupo = [...cont.querySelectorAll('button,a,[role=button]')];
      if (grupo.length >= 3) return grupo[grupo.length - 1];
    }
  }
  const sel = [
    '[aria-label*="iguiente" i]', '[aria-label*="next" i]',
    '[title*="iguiente" i]', '[title*="next" i]',
    'li.next', '.page-item.next', 'button.next',
  ];
  for (const s of sel) {
    const el = document.querySelector(s);
    if (el) return el;
  }
  return null;
}
"""

JS_DESHABILITADO = """
el => el.disabled === true
   || el.getAttribute('aria-disabled') === 'true'
   || /disabled/i.test(el.className || '')
   || (el.closest('li') && /disabled/i.test(el.closest('li').className || ''))
"""

JS_FORZAR_CAMBIO = """
v => {
  const s = document.querySelector('select');
  s.value = v;
  s.dispatchEvent(new Event('input', {bubbles: true}));
  s.dispatchEvent(new Event('change', {bubbles: true}));
}
"""


def guardar_debug(page):
    page.screenshot(path="debug_pagina.png", full_page=True)
    with open("debug_pagina.html", "w", encoding="utf-8") as f:
        f.write(page.content())
    print("  (guardé debug_pagina.png y debug_pagina.html)")


def leer_filas(page):
    return page.evaluate(JS_FILAS)


def firma(filas):
    return "|".join(f[0] for f in filas)


def esperar_cambio(page, firma_previa, espera):
    """Espera hasta que la tabla sea distinta a la anterior. Devuelve (filas, cambio)."""
    fin = time.time() + espera
    while time.time() < fin:
        page.wait_for_timeout(500)
        filas = leer_filas(page)
        if firma(filas) != firma_previa:
            page.wait_for_timeout(800)  # dejar que termine de dibujar
            return leer_filas(page), True
    return leer_filas(page), False


def seleccionar_region(page, valor, espera):
    previa = firma(leer_filas(page))
    page.select_option("select", value=valor)
    filas, cambio = esperar_cambio(page, previa, espera)
    if not cambio:
        # Reintento forzando los eventos que Blazor escucha
        page.evaluate(JS_FORZAR_CAMBIO, valor)
        filas, cambio = esperar_cambio(page, previa, espera)
    return filas, cambio


def pasar_pagina(page, firma_actual, espera):
    """Intenta ir a la página siguiente. Devuelve (ok, motivo)."""
    handle = page.evaluate_handle(JS_SIGUIENTE).as_element()
    if handle is None:
        return False, "no encontré el botón de página siguiente"
    if handle.evaluate(JS_DESHABILITADO):
        return False, "última página"
    try:
        handle.scroll_into_view_if_needed()
        handle.click(timeout=3000)
    except Exception:
        return False, "no pude hacer clic en página siguiente"
    filas, cambio = esperar_cambio(page, firma_actual, espera)
    if not cambio:
        return False, "el clic no cambió la tabla"
    return True, ""


def obtener_regiones(page):
    opciones = page.evaluate(
        """() => {
            const s = document.querySelector('select');
            return s ? [...s.options].map(o => ({v: o.value, t: o.text.trim()})) : null;
        }"""
    )
    if not opciones:
        raise RuntimeError("No encontré el desplegable de Dirección Regional.")
    return [o for o in opciones if o["v"] and not o["t"].lower().startswith("seleccione")]


def scrapear(headless, limite_regiones, espera):
    todas = {}
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=headless)
        page = browser.new_page(viewport={"width": 1400, "height": 900})
        page.goto(URL, wait_until="networkidle")
        try:
            page.wait_for_selector("select", timeout=20000)
        except PWTimeout:
            guardar_debug(page)
            browser.close()
            raise RuntimeError("La página no mostró el desplegable a tiempo.")

        regiones = obtener_regiones(page)
        if limite_regiones:
            regiones = regiones[:limite_regiones]
        print(f"Direcciones Regionales a recorrer: {len(regiones)}\n")

        for i, reg in enumerate(regiones, start=1):
            print(f"[{i}/{len(regiones)}] {reg['t']}")
            filas, cambio = seleccionar_region(page, reg["v"], espera)

            if not cambio and filas:
                print("   AVISO: la tabla no cambió al elegir esta región; la omito")
                continue
            if not filas:
                print("   sin vacantes")
                continue

            pagina = 1
            while True:
                nuevas = 0
                for f in filas:
                    if f[0] not in todas:
                        todas[f[0]] = f[:8]
                        nuevas += 1
                print(f"   página {pagina}: {len(filas)} filas ({nuevas} nuevas)")
                ok, motivo = pasar_pagina(page, firma(filas), espera)
                if not ok:
                    print(f"   fin ({motivo})")
                    break
                filas = leer_filas(page)
                pagina += 1
                if pagina > 200:
                    break

        if not todas:
            guardar_debug(page)
        browser.close()
    return list(todas.values())


def guardar_excel(filas, salida, ordenar_por):
    if ordenar_por:
        if ordenar_por not in COLUMNAS:
            print(f"Columna '{ordenar_por}' no existe; opciones: {', '.join(COLUMNAS)}")
        else:
            k = COLUMNAS.index(ordenar_por)
            filas.sort(key=lambda r: r[k].casefold())

    wb = Workbook()
    ws = wb.active
    ws.title = "Vacantes"
    ws.append(COLUMNAS)
    for f in filas:
        ws.append(f)
    for j, col in enumerate(COLUMNAS, start=1):
        ancho = max([len(col)] + [len(r[j - 1]) for r in filas])
        ws.column_dimensions[get_column_letter(j)].width = min(ancho + 2, 60)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(salida)


def main():
    ap = argparse.ArgumentParser(description="Scraper de vacantes MEP (v2)")
    ap.add_argument("--headless", action="store_true", help="sin ventana del navegador")
    ap.add_argument("--salida", default="vacantes_mep.xlsx")
    ap.add_argument("--ordenar-por", default="Especialidad", help="nombre de columna; vacío = sin ordenar")
    ap.add_argument("--limite-regiones", type=int, default=0, help="probar con N regiones")
    ap.add_argument("--espera", type=int, default=10, help="segundos máximos de espera por carga (defecto 10)")
    a = ap.parse_args()

    try:
        filas = scrapear(a.headless, a.limite_regiones, a.espera)
    except Exception as e:
        print(f"\nError: {e}")
        sys.exit(1)

    if not filas:
        print("\nNo se extrajo ninguna vacante. Revisa debug_pagina.png / debug_pagina.html.")
        sys.exit(1)

    guardar_excel(filas, a.salida, a.ordenar_por)
    print(f"\nListo: {len(filas)} vacantes guardadas en {a.salida}")


if __name__ == "__main__":
    main()
