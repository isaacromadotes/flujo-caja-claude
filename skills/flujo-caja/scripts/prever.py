"""Previsión de caja: todo lo que entra y sale en los próximos 90 días, y el saldo de cada día."""
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field, replace
from datetime import date, timedelta
from decimal import Decimal

from comun import CERO, Aviso, euros, fecha_es, norm, redondea, siguiente_habil, solo_alnum, suma_meses, ultimo_dia
from deuda import cargo_banco, cuadro

HORIZONTE = 90
DIAS_VENCIDA = 30      # una factura vencida se espera cobrar dentro de estos días
DIAS_PERDIDA = 90      # vencida hace más: no se cuenta
APLAZA = 30
TARDE = 15
ESTADOS = ("Bien", "Justo", "Con póliza", "No llega")


@dataclass
class Mov:
    fecha: date
    importe: Decimal  # negativo si sale
    concepto: str
    tercero: str
    grupo: str
    origen: str       # factura | fijo | suelto | banco
    previsto: bool = False
    aplazable: bool = False
    vencimiento: date = None


@dataclass
class Dia:
    fecha: date
    entra: Decimal
    sale: Decimal
    saldo: Decimal
    limite: Decimal   # lo que queda en las pólizas
    estado: str = ""

    @property
    def margen(self):
        return self.saldo + self.limite


@dataclass
class Prevision:
    empresa: str
    fecha: date
    saldo: Decimal = CERO
    libre: Decimal = CERO
    colchon: Decimal = CERO
    cuentas: list = field(default_factory=list)  # (Cuenta, saldo o None)
    movs: list = field(default_factory=list)
    dias: list = field(default_factory=list)
    escenarios: list = field(default_factory=list)  # (nombre, peor Dia, días sin llegar)
    fuera: list = field(default_factory=list)       # movimientos posteriores a los 90 días
    acciones: list = field(default_factory=list)    # (qué, tercero, importe, peor Dia)
    juntas: Dia = None                              # el peor día si se hace todo

    @property
    def peor(self):
        return peor(self.dias)

    @property
    def rojos(self):
        return [d for d in self.dias if d.estado == "No llega"]

    @property
    def falta(self):
        """Lo que falta el peor día, después de usar las pólizas."""
        return max(CERO, -self.peor.margen)

    @property
    def semanas(self):
        """[(primer día, último día, entra, sale, saldo final, saldo más bajo, peor estado)]"""
        s = []
        for i in range(0, len(self.dias), 7):
            t = self.dias[i:i + 7]
            s.append((t[0].fecha, t[-1].fecha, sum(d.entra for d in t), sum(d.sale for d in t), t[-1].saldo, min(d.saldo for d in t), max((d.estado for d in t), key=ESTADOS.index)))
        return s

    def grupos(self, signo=-1):
        """{grupo: importe} de lo que sale (o entra), de mayor a menor."""
        g = defaultdict(lambda: CERO)
        for m in self.movs:
            if m.importe * signo > 0:
                g[m.grupo] += abs(m.importe)
        return dict(sorted(g.items(), key=lambda x: -x[1]))


def peor(dias):
    return min(dias, key=lambda d: (d.margen, d.fecha))


def estado(saldo, limite, colchon):
    if saldo + limite < 0:
        return "No llega"
    if saldo < 0:
        return "Con póliza"
    return "Justo" if saldo < colchon else "Bien"


def simula(p, movs, vence=None):
    """Saldo de cada día. `vence`: póliza que no se renueva; ese día se devuelve lo dispuesto y se pierde lo libre."""
    por_dia, saldo, limite, dias = defaultdict(list), p.saldo, p.libre, []
    for m in movs:
        por_dia[m.fecha].append(m.importe)
    for k in range(1, HORIZONTE + 1):
        d = p.fecha + timedelta(k)
        xs = list(por_dia[d])
        if vence and d == vence[0]:
            xs.append(-vence[1])
            limite -= vence[2]
        entra, sale = sum((x for x in xs if x > 0), CERO), -sum((x for x in xs if x < 0), CERO)
        saldo += entra - sale
        dias.append(Dia(d, entra, sale, saldo, limite, estado(saldo, limite, p.colchon)))
    return dias


# --- De dónde sale cada movimiento ---

def _palabras(t):
    return {w for w in re.findall(r"[a-z]{4,}", norm(t))} - {"factura", "cliente", "proveedor", "empresa", "pago", "cobro", "recibo", "transferencia", "ejemplo", "cuota", "gastos"}


def _en_el_banco(f, signo, movs, usados, dia):
    """Busca la factura en los extractos. Devuelve (movimiento, seguro)."""
    cand = [m for m in movs if id(m) not in usados and m.importe == f.importe * signo and f.vencimiento - timedelta(75) <= m.fecha <= dia]
    for m in cand:
        num = solo_alnum(f.numero)
        if (len(num) >= 4 and num in solo_alnum(m.concepto)) or _palabras(f.tercero) & _palabras(m.concepto):
            return m, True
    return (cand[0], False) if cand else (None, False)


def _facturas(facturas, signo, pre, dia, banco, pon):
    cobro, movs, usados, vistas = signo > 0, [], set(), Counter()
    que, hecha = ("cobrar", "cobrada") if cobro else ("pagar", "pagada")
    for f in facturas:
        doc = f"{f.tercero} · {f.numero}" if f.numero else f.tercero
        if f.numero:
            clave = (norm(f.tercero), solo_alnum(f.numero), f.importe, f.vencimiento)
            vistas[clave] += 1
            if vistas[clave] == 2:
                pon("critico", "FACTURA_REPETIDA", doc, f"Está dos veces en «Por {que}» y se cuenta dos veces. Borra una.")
        m, seguro = _en_el_banco(f, signo, banco, usados, dia)
        if m:
            usados.add(id(m))
            if seguro:
                pon("atencion", "YA_COBRADA" if cobro else "YA_PAGADA", doc, f"El {fecha_es(m.fecha)} hay un movimiento de {euros(abs(m.importe))} € con su nombre. No la cuento otra vez. Quítala de tu Excel.")
                continue
            pon("atencion", "QUIZA_COBRADA" if cobro else "QUIZA_PAGADA", doc, f"El {fecha_es(m.fecha)} hay un movimiento de {euros(abs(m.importe))} €, sin su nombre. La sigo contando. Si ya está {hecha}, quítala.")
        if f.anticipada:
            pon("info", "SIN_CONTAR", doc, f"{euros(f.importe)} € anticipados: al cobrarla, el dinero va al banco.", "Factura anticipada")
            continue
        if f.dudosa:
            pon("info", "SIN_CONTAR", doc, f"{euros(f.importe)} € que marcaste como dudosos. No se cuentan.", "Cobro dudoso")
            continue
        fecha_ = f.vencimiento
        if cobro:
            tarde = (dia - f.vencimiento).days
            if tarde > DIAS_PERDIDA:
                pon("atencion", "SIN_CONTAR", doc, f"Venció hace {tarde} días. No cuento con esos {euros(f.importe)} €.", "Cobro muy atrasado")
                continue
            fecha_ += timedelta(f.retraso if f.retraso is not None else pre.retraso)
            if fecha_ <= dia:
                fecha_ = dia + timedelta(DIAS_VENCIDA)
                pon("atencion", "COBRO_VENCIDO", doc, f"Debía haber llegado ya: {euros(f.importe)} €. Lo cuento para el {fecha_es(siguiente_habil(fecha_))}. Llama al cliente.", "Cobro atrasado")
            fecha_ = siguiente_habil(fecha_)
        elif fecha_ <= dia:
            fecha_ = dia + timedelta(1)
            pon("atencion", "PAGO_VENCIDO", doc, f"Venció el {fecha_es(f.vencimiento)}: {euros(f.importe)} €. Lo cuento para mañana.", "Pago atrasado")
        movs.append(Mov(fecha_, f.importe * signo, f"Factura {f.numero}".strip(), f.tercero, "Clientes" if cobro else "Proveedores", "factura", aplazable=f.aplazable, vencimiento=f.vencimiento))
    return movs


def _fijos(fijos, desde, hasta):
    movs = []
    for x in fijos:
        base = x.desde or desde
        for k in range(-14 if not x.desde else 0, 400):
            d = suma_meses(date(base.year, base.month, 1), k * x.periodo)
            d = date(d.year, d.month, min(x.dia, ultimo_dia(d.year, d.month)))
            if d > hasta or (x.hasta and d > x.hasta):
                break
            if d > desde and (not x.desde or d >= x.desde):
                movs.append(Mov(siguiente_habil(d) if x.importe > 0 else d, x.importe, x.concepto, "", x.grupo, "fijo"))
    return movs


def _banco(fin, dia, hasta, avisos):
    movs = []
    for p in fin.prestamos:
        if p.fecha_pendiente > dia:
            avisos.append(Aviso("critico", "PRESTAMO_FECHA", f"{p.banco} · {p.nombre}", "El capital pendiente es de una fecha posterior a la de la previsión. No se han incluido sus cuotas."))
            continue
        movs += [Mov(x.fecha, -cargo_banco(p, x.cuota), f"Cuota {p.nombre}", p.banco, "Préstamos", "banco") for x in cuadro(p) if dia < x.fecha <= hasta]
    for p in fin.polizas:
        s = p.historia.saldo(dia)
        if s is None or s >= 0:
            continue
        for k in range(HORIZONTE // 28 + 1):
            a = suma_meses(dia, k)
            d = date(a.year, a.month, ultimo_dia(a.year, a.month))
            if d.month % p.periodo == 0 and dia < d <= hasta:
                interes = redondea(-s * p.interes / 100 * p.periodo * 30 / p.base)
                movs.append(Mov(d, -interes, f"Intereses {p.nombre} (estimado)", p.banco, "Intereses", "banco", previsto=True))
    return movs


# --- Previsión ---

def prever(fin, pre, dia, avisos):
    def pon(nivel, tipo, doc, texto, titulo=""):
        avisos.append(Aviso(nivel, tipo, doc, texto, titulo))

    hasta = dia + timedelta(HORIZONTE)
    p = Prevision(fin.empresa, dia, colchon=pre.colchon)
    for c in fin.cuentas:
        s = c.historia.saldo(dia)
        p.cuentas.append((c, s))
        p.saldo += s or CERO
    for c in fin.polizas:
        s = c.historia.saldo(dia)
        if s is not None:
            p.saldo += max(s, CERO)
            p.libre += CERO if c.vencimiento < dia else max(CERO, c.limite + min(s, CERO))
    banco = [m for c in fin.cuentas + fin.polizas for m in c.historia.movs if m.fecha <= dia]
    movs = _facturas(pre.cobrar, 1, pre, dia, banco, pon) + _facturas(pre.pagar, -1, pre, dia, banco, pon) + _fijos(pre.fijos, dia, hasta)
    for x in pre.sueltos:
        if x.fecha <= dia:
            pon("atencion", "SUELTO_PASADO", x.concepto, f"Su fecha es el {fecha_es(x.fecha)} y ya ha pasado. No se cuenta.", "Fecha pasada")
        else:
            movs.append(Mov(siguiente_habil(x.fecha) if x.importe > 0 else x.fecha, x.importe, x.concepto, "", x.grupo, "suelto", x.previsto, x.aplazable))
    movs += _banco(fin, dia, hasta, avisos)
    p.movs = sorted((m for m in movs if m.fecha <= hasta), key=lambda m: (m.fecha, -m.importe))
    p.fuera = [m for m in movs if m.fecha > hasta]
    p.dias = simula(p, p.movs)
    _escenarios(p, fin)
    _acciones(p)
    return p


def _clientes(p):
    c = defaultdict(lambda: CERO)
    for m in p.movs:
        if m.origen == "factura" and m.grupo == "Clientes":
            c[m.tercero] += m.importe
    return sorted(c.items(), key=lambda x: -x[1])


def _escenarios(p, fin):
    def pon(nombre, movs, vence=None):
        ds = simula(p, movs, vence)
        p.escenarios.append((nombre, peor(ds), sum(d.estado == "No llega" for d in ds)))

    def tarde(m):
        cobro = m.importe > 0 and (m.grupo == "Clientes" or m.previsto)
        return replace(m, fecha=siguiente_habil(m.fecha + timedelta(TARDE))) if cobro else m
    pon("Como está previsto", p.movs)
    if any(tarde(m) is not m for m in p.movs):
        pon(f"Tus clientes pagan {TARDE} días más tarde", [tarde(m) for m in p.movs])
    cl = _clientes(p)
    if cl:
        pon(f"No te paga {cl[0][0]}", [m for m in p.movs if not (m.tercero == cl[0][0] and m.grupo == "Clientes")])
    if any(m.previsto and m.importe > 0 for m in p.movs):
        pon("No entran las ventas previstas", [m for m in p.movs if not (m.previsto and m.importe > 0)])
    for c in fin.polizas:
        s = c.historia.saldo(p.fecha)
        if s is not None and p.fecha < c.vencimiento <= p.fecha + timedelta(HORIZONTE):
            disp = max(CERO, -s)
            pon(f"{c.banco} no te renueva la póliza", p.movs, (c.vencimiento, disp, max(CERO, c.limite - disp)))


def _acciones(p):
    """Qué cobros adelantar o qué pagos aplazar para que el peor día mejore. Cada uno se vuelve a calcular."""
    malo = p.peor
    primero = next((d for d in p.dias if d.estado == malo.estado), malo)
    if malo.estado == "Bien":
        return
    antes = max(p.fecha + timedelta(7), primero.fecha - timedelta(1))
    while antes.weekday() > 4:
        antes -= timedelta(1)
    cand = []
    for m in p.movs + p.fuera:
        if m.importe > 0 and m.origen == "factura" and m.fecha > antes and antes < malo.fecha:
            cand.append((f"Cobrar antes del {fecha_es(antes + timedelta(1))}", m, antes))
        elif m.importe < 0 and m.aplazable and m.fecha <= malo.fecha:
            cand.append((f"Aplazar {APLAZA} días", m, m.fecha + timedelta(APLAZA)))

    def con(cambios):
        nuevas = {id(m): f for _, m, f in cambios}
        return simula(p, [replace(m, fecha=nuevas[id(m)]) if id(m) in nuevas else m for m in p.movs + p.fuera])
    prueba = [(c, peor(con([c]))) for c in cand]
    prueba = sorted((x for x in prueba if x[1].margen > malo.margen), key=lambda x: (-x[1].margen, -abs(x[0][1].importe)))[:5]
    p.acciones = [(que, m, d) for (que, m, _), d in prueba]
    if len(prueba) > 1:
        p.juntas = peor(con([c for c, _ in prueba]))
