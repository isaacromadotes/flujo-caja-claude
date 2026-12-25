"""Avisos de la previsión: dónde falta dinero y qué falta por apuntar."""
import re
from collections import defaultdict
from datetime import date, timedelta

from comun import CERO, MESES_CORTOS, Aviso, euros, fecha_es, norm, pct, siguiente_habil, solo_alnum
from prever import HORIZONTE, _clientes, _palabras

ORDEN = {"critico": 0, "atencion": 1, "info": 2}
DIAS_SIN_EXTRACTO = 5
MINIMO_GASTO = 200
# Último día de cada trimestre, si se presenta cada tres meses. En enero el IVA llega al día 30.
IMPUESTOS = (("IVA", (r"\biva\b", "303"), ((1, 30), (4, 20), (7, 20), (10, 20))), ("Retenciones", ("retenc", "irpf", "111"), ((1, 20), (4, 20), (7, 20), (10, 20))))


def revisar(p, fin, pre, avisos):
    def pon(nivel, tipo, doc, texto, titulo=""):
        avisos.append(Aviso(nivel, tipo, doc, texto, titulo))

    _saldos(p, fin, pon)
    malo, rojos = p.peor, p.rojos
    if rojos:
        n = len(rojos)
        pon("critico", "NO_LLEGA", fecha_es(malo.fecha), f"Es el peor día. El dinero{', también el de las pólizas,' if p.libre else ''} se acaba el {fecha_es(rojos[0].fecha)}. {'Es un día' if n == 1 else f'Son {n} días'} sin llegar.",
            f"Te faltan {euros(p.falta, 0)} €")
    elif malo.estado == "Con póliza":
        pon("atencion", "USA_POLIZA", fecha_es(malo.fecha), f"Las cuentas no llegan y necesitas {euros(-malo.saldo, 0)} € de la póliza. Te quedarían {euros(malo.margen, 0)} €.", "Tendrás que usar la póliza")
    elif malo.estado == "Justo":
        pon("atencion", "COLCHON", fecha_es(malo.fecha), f"Bajas a {euros(malo.saldo, 0)} €, menos que tu colchón de {euros(p.colchon, 0)} €.", "Por debajo de tu colchón")
    for c in fin.polizas:
        faltan = (c.vencimiento - p.fecha).days
        if faltan < 0:
            pon("critico", "POLIZA_VENCIDA", f"{c.banco} · {c.nombre}", f"Venció el {fecha_es(c.vencimiento)}. No cuento con ella. Si está renovada, cambia la fecha.", "Póliza vencida")
        elif faltan <= HORIZONTE:
            pon("atencion", "POLIZA_VENCE", f"{c.banco} · {c.nombre}", f"Vence el {fecha_es(c.vencimiento)}. La previsión supone que la renuevas. Mira en «¿Y si…?» qué pasa si no.", f"La póliza vence en {faltan} días")
    _gastos_olvidados(p, fin, pre, pon)
    _impuestos(p, pre, pon)
    cl = _clientes(p)
    total = sum((x for _, x in cl), CERO)
    if len(cl) > 1 and total and cl[0][1] / total > .4:
        pon("info", "CONCENTRACION", cl[0][0], f"Te debe el {pct(cl[0][1] / total * 100, 0)} de lo que esperas cobrar con facturas.", "Dependes de un cliente")
    if not any(m.previsto and m.importe > 0 for m in p.movs) and not any(f.importe > 0 for f in pre.fijos):
        pon("atencion", "SIN_VENTAS", "previsiones.xlsx", "Solo cuento las facturas ya hechas. Apunta en «Sueltos» lo que esperas vender: sin eso, las últimas semanas salen peor de lo que serán.")
    avisos.sort(key=lambda a: ORDEN[a.nivel])
    return avisos


def _saldos(p, fin, pon):
    for c in fin.cuentas + fin.polizas:
        h, quien = c.historia, f"{c.banco} · {c.nombre}"
        if h.saldo(p.fecha) is None:
            pon("critico", "SIN_EXTRACTO", quien, "No hay extracto para esa fecha. Su dinero no está en la previsión.")
        elif (p.fecha - h.fin).days > DIAS_SIN_EXTRACTO:
            pon("atencion", "EXTRACTO_ANTIGUO", quien, f"El último dato es del {fecha_es(h.fin)}. Descarga uno más reciente. Si no se ha movido, está bien.")
    for c in fin.polizas:
        if c.historia.movs and c.historia.saldo_inicial > 0 and all(m.saldo > 0 for m in c.historia.movs):
            pon("critico", "SIGNO_DUDOSO", f"{c.banco} · {c.nombre}", "La póliza sale siempre con saldo a favor. Si tu banco pone lo dispuesto en positivo, escribe «sí» en «Dispuesto en positivo».")


def _gastos_olvidados(p, fin, pre, pon):
    """Gastos que salen cada mes en los extractos y que nadie ha apuntado."""
    prestamos = [solo_alnum(x.texto) for x in fin.prestamos if x.texto]
    grupos = defaultdict(list)
    for c in fin.cuentas:
        for m in c.historia.movs:
            if m.importe <= -MINIMO_GASTO and p.fecha - timedelta(125) < m.fecha <= p.fecha:
                clave = " ".join(w for w in re.findall(r"[a-z]+", norm(m.concepto)) if len(w) > 2 and w[:3] not in MESES_CORTOS)
                if clave and not re.search(r"traspaso|poliza|prestamo|leasing", clave) and not any(t in solo_alnum(m.concepto) for t in prestamos):
                    grupos[clave].append(m)
    for ms in grupos.values():
        meses = {(m.fecha.year, m.fecha.month) for m in ms}
        xs = [-m.importe for m in ms]
        if len(meses) < 3 or len(ms) > len(meses) or (p.fecha - ms[-1].fecha).days > 40:
            continue
        ult = ms[-1]
        texto, palabras = solo_alnum(ult.concepto), _palabras(ult.concepto)
        mio = next((x for x in pre.fijos if x.importe < 0 and (solo_alnum(x.texto) in texto if x.texto else _palabras(x.concepto) & palabras)), None)
        if mio:
            if abs(-mio.importe - xs[-1]) > xs[-1] / 10:
                pon("atencion", "GASTO_DISTINTO", mio.concepto, f"Has apuntado {euros(-mio.importe)} € y el {fecha_es(ult.fecha)} salieron {euros(xs[-1])} €.", "El importe no coincide")
        elif max(xs) <= min(xs) * 5 / 4 and not any(_palabras(t) & palabras for t in [x.concepto for x in pre.sueltos if x.importe < 0] + [f.tercero for f in pre.pagar]):
            pon("atencion", "FALTA_GASTO", ult.concepto, f"Sale cada mes, unos {euros(sum(xs) / len(xs), 0)} €, y no está en tu previsión. Apúntalo en «Cada mes».")


def _impuestos(p, pre, pon):
    nombres = [(m.fecha, norm(f"{m.concepto} {m.grupo}")) for m in p.movs if m.importe < 0 or m.grupo == "Impuestos"]
    for nombre, claves, fechas in IMPUESTOS:
        for a in (p.fecha.year, p.fecha.year + 1):
            for mes, d in fechas:
                limite = siguiente_habil(date(a, mes, d))
                if p.fecha < limite <= p.dias[-1].fecha and not any(abs((f - limite).days) <= 15 and any(re.search(c, t) for c in claves) for f, t in nombres):
                    pon("atencion", "FALTA_IMPUESTO", nombre, f"Si lo presentas cada trimestre, toca antes del {fecha_es(limite)} y no está apuntado. Pide el importe a tu asesoría.")
