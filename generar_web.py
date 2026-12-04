"""
Convierte el Excel de vacantes del MEP en una página web bonita
(un solo archivo .html, sin internet ni servidor).

Uso:
    python generar_web.py                      # usa el Excel más reciente de la carpeta
    python generar_web.py vacantes.xlsx        # usa ese Excel
    python generar_web.py vacantes.xlsx --salida mi_pagina.html --no-abrir

Requiere: openpyxl  (ya lo instalaste con el scraper)
"""
import argparse
import glob
import json
import os
import re
import sys
from datetime import datetime

from openpyxl import load_workbook

PLANTILLA = r"""<!doctype html>
<html lang="es">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Vacantes MEP</title>
<style>
:root{
  --bg:#f5f3ee; --surface:#ffffff; --ink:#1b2234; --muted:#667085; --line:#e5e1d7;
  --accent:#0b5cad; --accent-soft:#e6f0fb;
  --warn:#a14a07; --warn-soft:#fdeedb; --ok:#0f6b4f; --ok-soft:#e1f4ea; --bad:#8a1f1f; --bad-soft:#fbe4e4;
  --shadow:0 1px 2px rgba(20,24,40,.05),0 8px 24px rgba(20,24,40,.06);
}
@media (prefers-color-scheme:dark){
  :root{
    --bg:#11141b; --surface:#1a1f2d; --ink:#eceff6; --muted:#98a2b8; --line:#2a3145;
    --accent:#7ab4f5; --accent-soft:#1d2b45;
    --warn:#f2b266; --warn-soft:#3a2b17; --ok:#6fd1a9; --ok-soft:#163427; --bad:#f08c8c; --bad-soft:#3b1d1d;
    --shadow:none;
  }
}
*{box-sizing:border-box}
html{background:var(--bg)}
body{margin:0;background:var(--bg);color:var(--ink);
  font:16px/1.5 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;-webkit-font-smoothing:antialiased}
.wrap{max-width:1120px;margin:0 auto;padding:32px 16px 64px}
header h1{font:600 clamp(28px,5vw,40px)/1.1 Georgia,"Iowan Old Style",serif;margin:0 0 6px;letter-spacing:-.01em}
header p{margin:0;color:var(--muted)}
.stats{display:flex;flex-wrap:wrap;gap:12px;margin:24px 0}
.stat{flex:1 1 140px;background:var(--surface);border:1px solid var(--line);border-radius:14px;padding:14px 16px;box-shadow:var(--shadow)}
.stat b{display:block;font:600 28px/1.1 Georgia,serif}
.stat span{color:var(--muted);font-size:14px}
.tools{position:sticky;top:0;z-index:5;background:var(--bg);padding:10px 0 14px;
  display:grid;gap:10px;grid-template-columns:2fr 1fr 1fr 1fr}
.tools input,.tools select{width:100%;padding:11px 12px;border:1px solid var(--line);border-radius:10px;
  background:var(--surface);color:var(--ink);font:inherit;min-width:0}
.tools input:focus,.tools select:focus{outline:2px solid var(--accent);outline-offset:1px}
.meta{display:flex;justify-content:space-between;align-items:center;gap:12px;color:var(--muted);font-size:14px;margin:4px 0 14px}
.meta button{border:0;background:none;color:var(--accent);font:inherit;cursor:pointer;padding:4px 6px;border-radius:6px}
.meta button:hover{text-decoration:underline}
.grid{display:grid;gap:14px;grid-template-columns:repeat(auto-fill,minmax(330px,1fr))}
.card{background:var(--surface);border:1px solid var(--line);border-radius:16px;padding:18px;
  box-shadow:var(--shadow);display:flex;flex-direction:column;gap:10px}
.top{display:flex;justify-content:space-between;align-items:flex-start;gap:10px}
.tag{background:var(--accent-soft);color:var(--accent);font-size:13px;font-weight:600;padding:3px 10px;border-radius:999px;line-height:1.4}
.num{font:12px ui-monospace,Consolas,monospace;color:var(--muted);white-space:nowrap;padding-top:4px}
.card h2{font-size:17px;line-height:1.3;margin:0;font-weight:600}
.inst{margin:0;font-weight:500}
.reg{margin:0;color:var(--muted);font-size:14px}
.foot{margin-top:auto;padding-top:10px;border-top:1px dashed var(--line);
  display:flex;flex-wrap:wrap;gap:6px 14px;align-items:center;font-size:13.5px;color:var(--muted)}
.badge{font-weight:600;padding:2px 9px;border-radius:999px;font-size:12.5px}
.b-ok{background:var(--ok-soft);color:var(--ok)}
.b-warn{background:var(--warn-soft);color:var(--warn)}
.b-bad{background:var(--bad-soft);color:var(--bad)}
.vacio{grid-column:1/-1;text-align:center;color:var(--muted);padding:56px 12px;
  background:var(--surface);border:1px dashed var(--line);border-radius:16px}
footer{margin-top:36px;color:var(--muted);font-size:13px;text-align:center}
@media (max-width:820px){.tools{grid-template-columns:1fr 1fr}.tools input{grid-column:1/-1}}
@media (max-width:420px){.grid{grid-template-columns:1fr}.tools{grid-template-columns:1fr}}
@media print{.tools,.meta button{display:none}.card{break-inside:avoid;box-shadow:none}}
</style>
</head>
<body>
<div class="wrap">
  <header>
    <h1>Vacantes docentes MEP</h1>
    <p>Datos obtenidos el __FECHA__ · Fuente: apps.mep.go.cr/formulario</p>
  </header>

  <section class="stats" id="stats"></section>

  <section class="tools">
    <input id="q" type="search" placeholder="Buscar por institución, puesto, especialidad…" aria-label="Buscar">
    <select id="fEsp" aria-label="Especialidad"></select>
    <select id="fReg" aria-label="Dirección Regional"></select>
    <select id="orden" aria-label="Ordenar por">
      <option value="esp">Orden: Especialidad</option>
      <option value="vence">Orden: Vence pronto</option>
      <option value="rige">Orden: Rige más reciente</option>
      <option value="inst">Orden: Institución</option>
      <option value="reg">Orden: Dirección Regional</option>
    </select>
  </section>

  <div class="meta"><span id="cuenta"></span><button id="limpiar" type="button">Limpiar filtros</button></div>
  <main class="grid" id="lista"></main>
  <footer>Las vacantes cambian a diario: confirma la disponibilidad en el sitio oficial del MEP antes de postularte.</footer>
</div>

<script>
const FILAS = __DATOS__;
const K = ["id","reg","puesto","esp","inst","lec","rige","vence"];
const DATOS = FILAS.map(r => Object.fromEntries(K.map((k,i) => [k, r[i] || ""])));

const parseFecha = s => { const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(s); return m ? new Date(+m[3], +m[2]-1, +m[1]) : null; };
const plano = s => s.normalize("NFD").replace(/[̀-ͯ]/g,"").toLowerCase();
const fmt = d => d.toLocaleDateString("es-CR",{day:"numeric",month:"short",year:"numeric"});
const hoy = new Date(); hoy.setHours(0,0,0,0);

DATOS.forEach(d => { d.dRige = parseFecha(d.rige); d.dVence = parseFecha(d.vence);
  d.buscar = plano([d.id,d.reg,d.puesto,d.esp,d.inst].join(" ")); });

const $ = id => document.getElementById(id);
const unicos = k => [...new Set(DATOS.map(d => d[k]).filter(Boolean))].sort((a,b)=>a.localeCompare(b,"es"));

function llenar(sel, etiqueta, valores){
  sel.innerHTML = "";
  const o = document.createElement("option"); o.value = ""; o.textContent = etiqueta; sel.appendChild(o);
  valores.forEach(v => { const op = document.createElement("option"); op.value = v; op.textContent = v; sel.appendChild(op); });
}
llenar($("fEsp"), "Todas las especialidades", unicos("esp"));
llenar($("fReg"), "Todas las regiones", unicos("reg"));

function stat(n, txt){ const d = document.createElement("div"); d.className = "stat";
  const b = document.createElement("b"); b.textContent = n; const s = document.createElement("span"); s.textContent = txt;
  d.append(b, s); return d; }
const pronto = DATOS.filter(d => d.dVence && (d.dVence - hoy)/864e5 <= 30 && d.dVence >= hoy).length;
$("stats").append(
  stat(DATOS.length, "vacantes"), stat(unicos("esp").length, "especialidades"),
  stat(unicos("reg").length, "regiones"), stat(pronto, "vencen en 30 días"));

const ORDEN = {
  esp:(a,b)=>a.esp.localeCompare(b.esp,"es")||a.inst.localeCompare(b.inst,"es"),
  inst:(a,b)=>a.inst.localeCompare(b.inst,"es"),
  reg:(a,b)=>a.reg.localeCompare(b.reg,"es")||a.esp.localeCompare(b.esp,"es"),
  vence:(a,b)=>(a.dVence||8.64e15)-(b.dVence||8.64e15),
  rige:(a,b)=>(b.dRige||0)-(a.dRige||0),
};

function tarjeta(d){
  const c = document.createElement("article"); c.className = "card";
  const top = document.createElement("div"); top.className = "top";
  const tag = document.createElement("span"); tag.className = "tag"; tag.textContent = d.esp || "Sin especialidad";
  const num = document.createElement("span"); num.className = "num"; num.textContent = "N.º " + d.id;
  top.append(tag, num);
  const h = document.createElement("h2"); h.textContent = d.puesto;
  const i = document.createElement("p"); i.className = "inst"; i.textContent = d.inst;
  const r = document.createElement("p"); r.className = "reg"; r.textContent = d.reg;
  const f = document.createElement("div"); f.className = "foot";
  const b = document.createElement("span"); b.className = "badge";
  if (d.dVence){
    const dias = Math.round((d.dVence - hoy)/864e5);
    if (dias < 0){ b.classList.add("b-bad"); b.textContent = "Vencida"; }
    else if (dias <= 30){ b.classList.add("b-warn"); b.textContent = dias === 0 ? "Vence hoy" : "Vence en " + dias + (dias===1?" día":" días"); }
    else { b.classList.add("b-ok"); b.textContent = "Vence " + fmt(d.dVence); }
  } else { b.classList.add("b-ok"); b.textContent = d.vence || "Sin fecha"; }
  const rg = document.createElement("span"); rg.textContent = "Rige " + (d.dRige ? fmt(d.dRige) : (d.rige || "—"));
  const l = document.createElement("span"); l.textContent = "Lecciones: " + (d.lec || "0");
  f.append(b, rg, l);
  c.append(top, h, i, r, f);
  return c;
}

function render(){
  const q = plano($("q").value.trim()), esp = $("fEsp").value, reg = $("fReg").value;
  const lista = DATOS.filter(d => (!q || d.buscar.includes(q)) && (!esp || d.esp === esp) && (!reg || d.reg === reg))
                     .sort(ORDEN[$("orden").value]);
  const cont = $("lista"); cont.innerHTML = "";
  if (!lista.length){ const v = document.createElement("div"); v.className = "vacio";
    v.textContent = "No hay vacantes que coincidan con esos filtros."; cont.appendChild(v); }
  lista.forEach(d => cont.appendChild(tarjeta(d)));
  $("cuenta").textContent = "Mostrando " + lista.length + " de " + DATOS.length + " vacantes";
}
["q","fEsp","fReg","orden"].forEach(id => $(id).addEventListener(id==="q"?"input":"change", render));
$("limpiar").addEventListener("click", () => { $("q").value=""; $("fEsp").value=""; $("fReg").value=""; $("orden").value="esp"; render(); });
render();
</script>
</body>
</html>
"""


def limpiar(txt):
    txt = re.sub(r"\s+", " ", str(txt or "")).strip()
    txt = re.sub(r"\s+\.", ".", txt)
    if "/" in txt:
        a, _, b = txt.partition("/")
        if a.strip().casefold() == b.strip().casefold():
            txt = a.strip()
    return txt


def leer_excel(ruta):
    wb = load_workbook(ruta, read_only=True, data_only=True)
    ws = wb.active
    filas = []
    for i, fila in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:
            continue  # encabezados
        celdas = [limpiar(c) for c in list(fila)[:8]]
        celdas += [""] * (8 - len(celdas))
        if celdas[0]:
            filas.append(celdas)
    wb.close()
    return filas


def excel_mas_reciente(carpeta):
    candidatos = []
    for patron in ("vacantes_mep*.xlsx", "todas_las_vacantes*.xlsx", "*vacantes*.xlsx"):
        candidatos += glob.glob(os.path.join(carpeta, patron))
    candidatos = [c for c in set(candidatos) if not os.path.basename(c).startswith("~$")]
    return max(candidatos, key=os.path.getmtime) if candidatos else None


def main():
    ap = argparse.ArgumentParser(description="Genera una página web a partir del Excel de vacantes")
    ap.add_argument("excel", nargs="?", help="archivo .xlsx (por defecto, el más reciente de la carpeta)")
    ap.add_argument("--salida", help="nombre del .html (por defecto, mismo nombre que el Excel)")
    ap.add_argument("--no-abrir", action="store_true", help="no abrir la página al terminar")
    a = ap.parse_args()

    carpeta = os.path.dirname(os.path.abspath(__file__))
    ruta = a.excel or excel_mas_reciente(carpeta)
    if not ruta or not os.path.exists(ruta):
        print("No encontré ningún Excel de vacantes. Indica uno: python generar_web.py archivo.xlsx")
        sys.exit(1)

    filas = leer_excel(ruta)
    if not filas:
        print("El Excel no tiene vacantes.")
        sys.exit(1)

    salida = a.salida or os.path.splitext(ruta)[0] + ".html"
    datos = json.dumps(filas, ensure_ascii=False).replace("</", "<\\/")
    html = PLANTILLA.replace("__DATOS__", datos).replace(
        "__FECHA__", datetime.now().strftime("%d/%m/%Y %H:%M"))
    with open(salida, "w", encoding="utf-8") as f:
        f.write(html)

    print(f"Listo: {len(filas)} vacantes -> {salida}")
    if not a.no_abrir and hasattr(os, "startfile"):
        os.startfile(salida)


if __name__ == "__main__":
    main()
