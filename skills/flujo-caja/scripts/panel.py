"""Panel HTML en un solo archivo: se abre con doble clic y no necesita internet."""
import base64
import json
import math
from collections import defaultdict
from decimal import Decimal
from html import escape as h
from pathlib import Path

from comun import CERO, MESES_CORTOS, PLANTILLAS, POOL, TIENDA, euros, fecha_es, pct
from prever import HORIZONTE

COLORES = ["#00B0F0", "#FFB300", "#C00000", "#00AA48", "#7B68EE", "#5E6270"]
FUENTES = (("Texto", "inter", "normal", "400 700"),)
FILA = {"No llega": "no", "Con póliza": "poliza"}
MARCA = {"No llega": "⚠️ NO LLEGA", "Con póliza": "⚡ PÓLIZA", "Justo": "⚡ JUSTO", "Bien": "✅ BIEN"}

CSS = """
:root{--tinta:#1A1A2E;--suave:#5E6270;--linea:#E1E4E8;--azul:#00B0F0;--verde:#00AA48;--rojo:#C00000;--ambar:#FFB300;--morado:#7B68EE;color-scheme:light}
*{box-sizing:border-box;margin:0;min-width:0}
body{font:15px/1.5 Texto,Arial,sans-serif;color:var(--tinta);background:#fff}
.w{max-width:1240px;margin:auto;padding:30px 28px 0}
h1{font-size:clamp(25px,3.6vw,38px);line-height:1.1;font-weight:700;color:var(--azul);letter-spacing:-.01em}
.sub{color:var(--suave);margin:8px 0 22px}
.tarjetas{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:16px}
.tarjeta{border:2px solid var(--c);text-align:center;background:#fff}
.tarjeta h2{background:var(--c);color:#fff;font-size:13px;font-weight:700;padding:7px 6px}
.tarjeta b{display:block;font-size:clamp(24px,3vw,36px);line-height:1.2;color:var(--c);padding:14px 6px;white-space:nowrap}
.tarjeta p{background:var(--t);color:var(--suave);font-size:13px;padding:5px 6px}
.azul{--c:var(--azul);--o:#0090D0;--t:#F0F9FF}.verde{--c:var(--verde);--o:#00803A;--t:#F0FFF4}.rojo{--c:var(--rojo);--o:#9B0000;--t:#FFF5F5}.ambar{--c:var(--ambar);--o:#D99400;--t:#FFFBF0}.morado{--c:var(--morado);--o:#5B4AC4;--t:#F6F4FF}
.par{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:24px 16px;margin-top:24px}.uno{margin-top:24px}
.bloque{display:flex;flex-direction:column}
.bloque>h2{background:var(--c);color:#fff;font-size:16px;font-weight:700;padding:8px 14px}
.bloque h3{font-size:15px;font-weight:700;text-align:center;margin:22px 0 10px}
.ancha{overflow-x:auto}
table{width:100%;border-collapse:collapse;font-size:14px;font-variant-numeric:tabular-nums}
th{background:var(--o);color:#fff;font-size:12px;font-weight:700;text-align:left}th,td{padding:7px 12px;white-space:nowrap}
td small{display:block;color:var(--suave);font-size:12px}tr:nth-child(odd) td{background:#F8F8F8}
.n{text-align:right}.m{text-align:center}.libre{color:#008A3A}.alto{color:var(--rojo);font-weight:700}.medio{color:#9A5B00;font-weight:700}
tr.t td{font-weight:700;background:var(--t);border-top:1px solid var(--c);border-bottom:2px solid var(--c)}
tr.vencida td{background:#FFE1E1;color:var(--rojo)}tr.proxima td{background:#FFF3D6;color:#8A5300}
.nota{font-size:12.5px;color:var(--suave);margin-top:8px}
.avisos{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px;margin-top:12px}
.aviso{border-left:4px solid var(--ambar);background:#FFFBF0;padding:12px 14px}.aviso.critico{border-color:var(--rojo);background:#FFE1E1}.aviso.info{border-color:var(--azul);background:#F0F9FF}
.aviso h3{font-size:16px;text-align:left;margin:0 0 1px}.aviso p{font-size:13.5px}.aviso .d{color:var(--suave);margin-bottom:4px}
.barras{display:grid;grid-template-columns:auto 1fr;gap:12px;align-items:center;font-size:13.5px}.apilada{display:flex;gap:2px;height:26px}.apilada i{min-width:2px}
.leyenda{display:flex;gap:18px;justify-content:center;font-size:13px;margin:12px 0 0;flex-wrap:wrap}.punto{display:inline-block;width:11px;height:11px;margin-right:6px}
.rosco{display:flex;align-items:center;justify-content:center;gap:28px;flex-wrap:wrap}.rosco svg{width:190px;flex:none}.rosco ul{list-style:none;padding:0;font-size:13.5px}.rosco li{padding:3px 0}.rosco b{margin-left:4px}
.cifras{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));text-align:center}.cifras span{background:var(--o);color:#fff;font-size:12px;font-weight:700;padding:7px 4px}.cifras b{grid-row:2;font-size:clamp(17px,2.1vw,24px);padding:12px 4px;white-space:nowrap}
.tienda{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px;margin-top:10px}.tienda a{border:1px solid var(--linea);padding:12px 14px;text-decoration:none;color:var(--tinta)}.tienda a:hover{border-color:var(--azul)}
.tienda b{display:block;color:#0077AD}.tienda span{font-size:13.5px;color:var(--suave)}.tienda.articulo{grid-template-columns:minmax(0,1fr)}.articulo a{background:#FEF9E7}.tienda .toda{background:#F0F9FF;border-color:var(--azul)}
svg{display:block;width:100%;height:auto}.ancha svg{min-width:560px}
svg .e{font:400 12px Texto,Arial,sans-serif;fill:var(--suave)}svg .v{font:700 13px Texto,Arial,sans-serif;fill:var(--tinta)}
[data-t]:focus-visible{outline:2px solid var(--tinta);outline-offset:2px}
#tip{position:fixed;pointer-events:none;background:var(--tinta);color:#fff;padding:8px 11px;font-size:13px;white-space:pre-line;opacity:0;max-width:280px;z-index:9}
footer{margin-top:36px;border-top:1px solid var(--linea);padding:16px 0 32px;color:var(--suave);font-size:12.5px}footer a{color:inherit}
.veredicto{border-left:6px solid var(--c);background:var(--t);padding:14px 18px;margin:16px 0 0;font-size:17px}.veredicto b{color:var(--o)}
.ajusta{white-space:normal}.sem th,.sem td{padding:7px 9px}.tablas{display:flex;flex-direction:column;gap:24px}.bien{color:#008A3A;font-weight:700}.ancha svg#linea{min-width:680px}
tr.no td{background:#FFE1E1!important;color:var(--rojo)}tr.poliza td{background:#FFF3D6!important;color:#8A5300}
@media(max-width:940px){.par{grid-template-columns:minmax(0,1fr)}.tarjetas,.avisos,.tienda{grid-template-columns:repeat(2,minmax(0,1fr))}}
@media(max-width:560px){.sem td:nth-child(2),.sem th:nth-child(2),.sem td:nth-child(3),.sem th:nth-child(3){display:none}td{white-space:normal}td.n{white-space:nowrap}.w{padding:20px 14px 0}.tarjetas{gap:10px}.avisos,.tienda{grid-template-columns:minmax(0,1fr)}th,td{padding:7px 8px}.tarjeta h2{font-size:11.5px}}
@media print{body{font-size:11px}.bloque,.aviso{break-inside:avoid}*{-webkit-print-color-adjust:exact;print-color-adjust:exact}}
"""

JS = """
const tip=document.getElementById('tip');
function ver(t,x,y){tip.textContent=t;tip.style.opacity=1;const r=tip.getBoundingClientRect();
tip.style.left=Math.max(8,Math.min(x+12,innerWidth-r.width-8))+'px';tip.style.top=(y-r.height-10<8?y+16:y-r.height-10)+'px'}
const quita=()=>tip.style.opacity=0;
document.querySelectorAll('[data-t]').forEach(e=>{e.addEventListener('pointermove',v=>ver(e.dataset.t,v.clientX,v.clientY));
e.addEventListener('pointerleave',quita);e.addEventListener('blur',quita);
e.addEventListener('focus',()=>{const r=e.getBoundingClientRect();ver(e.dataset.t,r.left+r.width/2,r.top)})});
const g=document.getElementById('linea');
if(g){const p=JSON.parse(g.dataset.p),cx=g.querySelector('.cx'),pt=g.querySelector('.pt');
g.addEventListener('pointermove',v=>{const r=g.getBoundingClientRect(),x=(v.clientX-r.left)/r.width*g.viewBox.baseVal.width;
let m=p[0];for(const q of p)if(Math.abs(q[0]-x)<Math.abs(m[0]-x))m=q;
cx.setAttribute('x1',m[0]);cx.setAttribute('x2',m[0]);pt.setAttribute('cx',m[0]);pt.setAttribute('cy',m[1]);cx.style.opacity=pt.style.opacity=1;ver(m[2],v.clientX,v.clientY)});
const c=g.parentElement;c.scrollLeft=+g.dataset.i*g.clientWidth-c.clientWidth/2;
g.addEventListener('pointerleave',()=>{quita();cx.style.opacity=pt.style.opacity=0})}
"""


def e0(x):
    return euros(x, 0) + " €"


def _fuentes():
    carpeta = Path(__file__).resolve().parent / "fuentes"
    t = ""
    for familia, archivo, estilo, peso in FUENTES:
        ruta = carpeta / f"{archivo}.woff2"
        if ruta.is_file():  # sin ellas, el panel usa las del sistema
            t += (f"@font-face{{font-family:{familia};font-style:{estilo};font-weight:{peso};"
                  f"src:url(data:font/woff2;base64,{base64.b64encode(ruta.read_bytes()).decode()}) format('woff2')}}")
    return t


def _bloque(color, titulo, *partes):
    return f'<section class="bloque {color}"><h2>{titulo}</h2>{"".join(partes)}</section>'


def _tabla(cabecera, filas, total=None):
    """cabecera: [(texto, clase)]. filas: [(clase de la fila, [(html, clase extra)])]"""
    def tr(clase, celdas):
        return f'<tr class="{clase}">' + "".join(f'<td class="{c} {extra}">{v}</td>' for (v, extra), (_, c) in zip(celdas, cabecera)) + "</tr>"
    cuerpo = "".join(tr(c, f) for c, f in filas) + (tr("t", [(v, "") for v in total]) if total else "")
    return f'<div class="ancha"><table><thead><tr>{"".join(f"""<th class="{c}">{t}</th>""" for t, c in cabecera)}</tr></thead><tbody>{cuerpo}</tbody></table></div>'


def _avisos(avisos):
    if not avisos:
        return ""
    t = "".join(f'<div class="aviso {a.nivel}"><h3>{h(a.titulo)}</h3><p class="d">{h(a.doc)}</p><p>{h(a.texto)}</p></div>' for a in avisos)
    return f'<div class="uno">{_bloque("rojo", f"⚠️ QUÉ MIRAR ({len(avisos)})")}<div class="avisos">{t}</div></div>'


def _rosco(titulo, partes):
    total = sum(v for _, v in partes)
    if not total:
        return ""
    largo, giro, arcos, ley = 2 * math.pi * 72, 0.0, "", ""
    for i, (n, v) in enumerate(partes):
        x, color = float(v / total), COLORES[i % 6]
        # Dos píxeles blancos entre porciones
        arcos += (f'<circle cx="100" cy="100" r="72" fill="none" stroke="{color}" stroke-width="42" stroke-dasharray="{max(1, x * largo - (2 if len(partes) > 1 else 0)):.1f} {largo:.1f}" '
                  f'stroke-dashoffset="{-giro * largo:.1f}" transform="rotate(-90 100 100)" tabindex="0" data-t="{h(n)}&#10;{e0(v)}"/>')
        ley += f'<li><i class="punto" style="background:{color}"></i>{h(n)} <b>{pct(v / total * 100, 0)}</b></li>'
        giro += x
    return f'<h3>{titulo}</h3><div class="rosco"><svg viewBox="0 0 200 200" role="img" aria-label="{titulo}">{arcos}</svg><ul>{ley}</ul></div>'


def _cifras(*pares):
    return f'<div class="cifras">{"".join(f"<span>{n}</span><b>{v}</b>" for n, v in pares)}</div>'


def corta(d):
    return f"{d.day} {MESES_CORTOS[d.month - 1]}"


def semana(a, b):
    return f"{a.day}–{corta(b)}" if a.month == b.month else f"{corta(a)}–{corta(b)}"


def veredicto(p):
    """(color, frase) con lo más importante."""
    m = p.peor
    if p.falta:
        return "rojo", f"<b>El {fecha_es(m.fecha)} te faltan {e0(p.falta)}</b>, aunque uses toda la póliza." if p.libre else f"<b>El {fecha_es(m.fecha)} te faltan {e0(p.falta)}.</b>"
    if m.estado == "Con póliza":
        return "ambar", f"<b>Llegas, pero con la póliza.</b> El {fecha_es(m.fecha)} necesitas {e0(-m.saldo)} de ella."
    if m.estado == "Justo":
        return "ambar", f"<b>Llegas justo.</b> El {fecha_es(m.fecha)} bajas a {e0(m.saldo)}, menos que tu colchón."
    return "verde", f"<b>Llegas bien.</b> El día más bajo es el {fecha_es(m.fecha)}, con {e0(m.saldo)}."


def dias_rojos(p):
    n = len(p.rojos)
    if not n:
        return "Ninguno en 90 días"
    seguidos = (p.rojos[-1].fecha - p.rojos[0].fecha).days == n - 1
    return f"El {corta(p.rojos[0].fecha)}" if n == 1 else f"Del {corta(p.rojos[0].fecha)} al {corta(p.rojos[-1].fecha)}" if seguidos else f"El primero, el {corta(p.rojos[0].fecha)}"


def _tarjetas(p):
    m, n, fin = p.peor, len(p.rojos), p.dias[-1]
    color = {"No llega": "rojo", "Bien": "verde"}.get(m.estado, "ambar")
    t = "".join(f'<div class="tarjeta {c}"><h2>{t}</h2><b>{v}</b><p>{pie}</p></div>' for c, t, v, pie in (
        ("azul", "DINERO HOY", e0(p.saldo), f"En cuentas. En pólizas, {e0(p.libre)} más"), (color, "EL PEOR DÍA", e0(m.saldo), f"{fecha_es(m.fecha)}, en cuentas"),
        ("rojo" if n else "verde", "DÍAS SIN LLEGAR", str(n), dias_rojos(p)), ("morado", f"DENTRO DE {HORIZONTE} DÍAS", e0(fin.saldo), f"{fecha_es(fin.fecha)}, en cuentas")))
    c, frase = veredicto(p)
    return (f'<header><h1>FLUJO DE CAJA: PRÓXIMOS {HORIZONTE} DÍAS</h1><p class="sub">{h(p.empresa or "Mi empresa")} · Desde el {fecha_es(p.fecha)}</p></header>'
            f'<div class="tarjetas">{t}</div><p class="veredicto {c}">{frase}</p>')


def _marcas(minimo, maximo):
    """Marcas redondas que cubren de minimo (cero o menos) a maximo."""
    bruto = max(float(maximo) - float(minimo), 1) / 5
    pot = 10 ** math.floor(math.log10(bruto))
    paso = next(k * pot for k in (1, 2, 2.5, 5, 10) if k * pot >= bruto)
    return [paso * i for i in range(math.floor(float(minimo) / paso), math.ceil(float(maximo) / paso) + 1)]


def _miles(x):
    if abs(x) < 1000:
        return euros(Decimal(str(x)), 0)
    return ("−" if x < 0 else "") + euros(Decimal(str(abs(x))) / 1000, 0 if x % 1000 == 0 else 1) + " mil"


def _svg_saldo(p):
    W, H, izq, dcha, arr, aba = 1180, 380, 70, 16, 26, 30
    puntos = [(p.fecha, p.saldo, p.libre)] + [(d.fecha, d.saldo, d.limite) for d in p.dias]
    marcas = _marcas(min([CERO] + [min(s, -l) for _, s, l in puntos]), max([CERO] + [s for _, s, _ in puntos]))
    alto = marcas[-1] - marcas[0]

    def x(i):
        return izq + i / (HORIZONTE + 1) * (W - izq - dcha)

    def y(v):
        return arr + (marcas[-1] - float(v)) / alto * (H - arr - aba)

    def escalon(vs):
        return f"M{x(0):.1f} {y(vs[0]):.1f}" + "".join(f"H{x(i):.1f}V{y(v):.1f}" for i, v in enumerate(vs) if i) + f"H{W - dcha}"
    saldos, limites = [s for _, s, _ in puntos], [-l for *_, l in puntos]
    y0, suelo = y(0), H - aba
    yl = y(limites[0])
    t = [f'<line x1="{izq}" x2="{W - dcha}" y1="{y(m):.1f}" y2="{y(m):.1f}" stroke="#E1E4E8"/><text class="e" x="{izq - 8}" y="{y(m) + 4:.1f}" text-anchor="end">{_miles(m)}</text>' for m in marcas]
    t.append(f'<rect x="{izq}" width="{W - izq - dcha}" y="{yl:.1f}" height="{max(0, suelo - yl):.1f}" fill="#C00000" opacity=".07"/>')
    zonas = (("a", 0, y0, "#00B0F0"), ("b", y0, yl, "#FFB300"), ("c", yl, H, "#C00000"))
    camino = escalon(saldos)
    for n, a, b, color in zonas:
        t.append(f'<clipPath id="z{n}"><rect x="0" width="{W}" y="{a:.1f}" height="{max(0, b - a):.1f}"/></clipPath>'
                 f'<g clip-path="url(#z{n})"><path d="{camino}V{y0:.1f}H{izq}Z" fill="{color}" opacity=".2"/><path d="{camino}" fill="none" stroke="{color}" stroke-width="3"/></g>')
    t.append(f'<line x1="{izq}" x2="{W - dcha}" y1="{y0:.1f}" y2="{y0:.1f}" stroke="#1A1A2E"/>')
    if p.libre:
        t.append(f'<path d="{escalon(limites)}" fill="none" stroke="#C00000" stroke-width="1.5" stroke-dasharray="6 4"/>'
                 f'<text class="v" x="{izq + 8}" y="{yl + 17:.1f}" style="fill:#C00000">Aquí se acaba la póliza</text>')
    for i, (d, *_) in enumerate(puntos):
        if d.day == 1 or i == 0:
            t.append(f'<text class="e" x="{x(i):.1f}" y="{H - 8}">{"hoy" if i == 0 and puntos[1][0].day != 1 else corta(d)}</text>' if i or puntos[1][0].day != 1 else "")
    m = p.peor
    i = i_peor = (m.fecha - p.fecha).days
    lado = "end" if i > HORIZONTE / 2 else "start"
    t.append(f'<circle cx="{x(i):.1f}" cy="{y(m.saldo):.1f}" r="6" fill="{"#C00000" if m.margen < 0 else "#1A1A2E"}" stroke="#fff" stroke-width="2"/>'
             f'<text class="v" style="font-size:15px" x="{x(i) + (-12 if lado == "end" else 12):.1f}" y="{y(m.saldo) + 5:.1f}" text-anchor="{lado}">{corta(m.fecha)}: {e0(m.saldo)}</text>')
    por_dia = defaultdict(list)
    for v in p.movs:
        por_dia[v.fecha].append(v)
    datos = []
    for i, (d, s, _) in enumerate(puntos):
        xs = sorted(por_dia[d], key=lambda v: -abs(v.importe))
        lineas = [f"{'+' if v.importe > 0 else '−'}{e0(abs(v.importe))} {v.tercero or v.concepto}" for v in xs[:5]] + ([f"y {len(xs) - 5} más"] if len(xs) > 5 else [])
        datos.append([round(x(i), 1), round(y(s), 1), "\n".join([f"{fecha_es(d)}: {e0(s)}"] + lineas)])
    t.append(f'<line class="cx" y1="{arr}" y2="{suelo}" stroke="#5E6270" style="opacity:0"/><circle class="pt" r="5" fill="#1A1A2E" stroke="#fff" stroke-width="2" style="opacity:0"/>')
    return f'<svg id="linea" viewBox="0 0 {W} {H}" role="img" aria-label="Dinero en cuentas, día a día" data-i="{x(i_peor) / W:.3f}" data-p="{h(json.dumps(datos, ensure_ascii=False))}">{"".join(t)}</svg>'


def _saldo(p):
    ley = [("azul", "Dinero en tus cuentas")] + ([("ambar", "Usas la póliza")] if p.libre else []) + [("rojo", "No llega")]
    return _bloque("azul", "💶 TU DINERO, DÍA A DÍA", f'<div class="ancha">{_svg_saldo(p)}</div><div class="leyenda">'
                   + "".join(f'<span><i class="punto" style="background:var(--{c})"></i>{t}</span>' for c, t in ley) + "</div>")


def _semanas(p):
    filas = [(FILA.get(e, ""), [(f"<b>{semana(a, b)}</b>", ""), (e0(en) if en else "–", ""), (e0(sa) if sa else "–", ""), (e0(fin), ""), (f"<b>{e0(bajo)}</b>", ""), (f"<b>{MARCA[e]}</b>", "")])
             for a, b, en, sa, fin, bajo, e in p.semanas]
    en, sa = sum(d.entra for d in p.dias), sum(d.sale for d in p.dias)
    return _bloque("azul sem", "📅 SEMANA A SEMANA", _tabla([("SEMANA", ""), ("ENTRA", "n"), ("SALE", "n"), ("AL FINAL", "n"), ("MÍNIMO", "n"), ("ESTADO", "m")], filas,
                                                  ["TOTAL", e0(en), e0(sa), e0(p.dias[-1].saldo), e0(min(d.saldo for d in p.dias)), ""]),
                   '<p class="nota">Dinero en cuentas. «No llega»: ni con la póliza.</p>' if p.libre else "")


def _queda(d):
    """Cómo queda el peor día: lo que falta o el saldo."""
    return (f"faltan {e0(-d.margen)}", "alto") if d.margen < 0 else (("llegas con póliza", "medio") if d.saldo < 0 else (e0(d.saldo), "bien"))


def _mover(p):
    if not p.acciones:
        return ""
    filas = [("", [(f"<b>{que}</b><small>{h(m.tercero or m.concepto)}{f' · {h(m.concepto)}' if m.tercero else ''}</small>", ""), (e0(abs(m.importe)), ""), _queda(d)]) for que, m, d in p.acciones]
    if p.juntas:
        filas.append(("t", [("Todo a la vez", ""), (e0(sum(abs(m.importe) for _, m, _ in p.acciones)), ""), _queda(p.juntas)]))
    return _bloque("verde", "🔧 QUÉ PUEDES MOVER", _tabla([("SI CONSIGUES…", ""), ("IMPORTE", "n"), ("EL PEOR DÍA", "n")], filas))


def _escenarios(p):
    filas = [("", [(f"<b>{h(n)}</b>", "ajusta"), _queda(d), (corta(d.fecha), ""), (str(k) if k else "–", "alto" if k else "")]) for n, d, k in p.escenarios]
    return _bloque("morado", "🤔 ¿Y SI…?", _tabla([("SITUACIÓN", ""), ("EL PEOR DÍA", "n"), ("CUÁNDO", "n"), ("DÍAS", "n")], filas), '<p class="nota">Días: los que no llegas, ni con la póliza.</p>')


def _svg_semanas(p):
    W, H, izq, arr, aba = 580, 290, 58, 12, 26
    ss = p.semanas
    marcas = _marcas(0, max([s[2] for s in ss] + [s[3] for s in ss] + [Decimal(1)]))
    paso = (W - izq) / len(ss)

    def y(v):
        return arr + (1 - float(v) / marcas[-1]) * (H - arr - aba)
    t = [f'<line x1="{izq}" x2="{W}" y1="{y(m):.1f}" y2="{y(m):.1f}" stroke="#E1E4E8"/><text class="e" x="{izq - 8}" y="{y(m) + 4:.1f}" text-anchor="end">{_miles(m)}</text>' for m in marcas]
    for i, (a, b, en, sa, *_) in enumerate(ss):
        for j, (v, color, n) in enumerate(((en, "#00AA48", "Entra"), (sa, "#C00000", "Sale"))):
            if v:
                t.append(f'<rect tabindex="0" data-t="{semana(a, b)}&#10;{n}: {e0(v)}" x="{izq + paso * i + 5 + j * 15:.1f}" width="13" y="{y(v):.1f}" height="{y(0) - y(v):.1f}" fill="{color}"/>')
        if i % 2 == 0:
            t.append(f'<text class="e" x="{izq + paso * (i + .5):.1f}" y="{H - 8}" text-anchor="middle">{corta(a)}</text>')
    return f'<svg viewBox="0 0 {W} {H}" role="img" aria-label="Entradas y salidas de cada semana">{"".join(t)}</svg>'


def _entra_sale(p):
    return _bloque("verde", "🔄 LO QUE ENTRA Y LO QUE SALE", f'<h3>Cada semana</h3><div class="ancha">{_svg_semanas(p)}</div><div class="leyenda"><span><i class="punto" style="background:var(--verde)"></i>Entra</span>'
                   '<span><i class="punto" style="background:var(--rojo)"></i>Sale</span></div>')


def _gasto(p):
    g = list(p.grupos().items())
    if len(g) > 6:
        g = g[:5] + [("Resto", sum(v for _, v in g[5:]))]
    total = sum((v for _, v in g), CERO)
    return _bloque("rojo", "💸 EN QUÉ SE VA EL DINERO", _cifras(("SALDRÁN", e0(total)), ("ENTRARÁN", e0(sum(p.grupos(1).values()))), ("DIFERENCIA", e0(sum(m.importe for m in p.movs)))), _rosco(f"Pagos de los {HORIZONTE} días", g)) if total else ""


def _grandes(p, signo):
    ms = sorted((m for m in p.movs if m.importe * signo > 0), key=lambda m: -abs(m.importe))[:8]
    if not ms:
        return ""
    filas = [("", [(f"<b>{h(m.tercero or m.concepto)}</b><small>{h(m.concepto if m.tercero else m.grupo)}{' · previsto' if m.previsto else ''}</small>", ""), (f"{m.fecha:%d/%m/%Y}", ""), (e0(abs(m.importe)), "")])
             for m in sorted(ms, key=lambda m: m.fecha)]
    titulo, color = ("📥 LOS COBROS MÁS GRANDES", "verde") if signo > 0 else ("📤 LOS PAGOS MÁS GRANDES", "ambar")
    return _bloque(color, titulo, _tabla([("QUIÉN PAGA" if signo > 0 else "A QUIÉN O QUÉ", ""), ("FECHA", "m"), ("IMPORTE", "n")], filas))


def _plantillas():
    def a(nombre, que, url, clase=""):
        return f'<a class="{clase}" href="{url}" target="_blank" rel="noopener"><b>{h(nombre)}</b><span>{h(que)}</span></a>'
    return _bloque("azul", "MÁS HERRAMIENTAS PARA TU EMPRESA", f'<div class="tienda">{a(*POOL, "toda")}{"".join(a(*x) for x in PLANTILLAS)}{a("Ver toda la tienda", "planillasexcel.es", TIENDA)}</div>'
                   '<p class="nota">Las plantillas son de planillasexcel.es, la tienda de Isaac Romà. Son de pago y no hacen falta para usar este panel.</p>')


def generar(p, avisos):
    lado = _mover(p) + _escenarios(p)
    return f"""<!DOCTYPE html>
<html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Flujo de caja · {h(p.empresa or 'Mi empresa')}</title><style>{_fuentes()}{CSS}</style></head>
<body><main class="w">
{_tarjetas(p)}
<div class="uno">{_saldo(p)}</div>
<div class="par">{_semanas(p)}<div class="tablas">{lado}</div></div>
{_avisos(avisos)}
<div class="par">{_entra_sale(p)}{_gasto(p)}{_grandes(p, 1)}{_grandes(p, -1)}</div>
<div class="uno">{_plantillas()}</div>
<footer>Es una previsión con los datos de tus Excel y tus extractos: si un cliente paga otro día, cambia. Suma todas las cuentas, así que puede hacer falta un traspaso entre ellas. Hecho con Flujo de Caja con Claude, de Isaac Romà (<a href="https://isaacroma.com">isaacroma.com</a>).</footer>
</main><div id="tip" role="status"></div><script>{JS}</script></body></html>
"""
