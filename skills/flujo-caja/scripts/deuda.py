"""Cuentas, pólizas y préstamos: a quién pertenece cada extracto y qué cuotas quedan. Viene de pool-bancario-claude."""
from collections import defaultdict
from dataclasses import dataclass
from datetime import date
from decimal import Decimal

from comun import CERO, Aviso, redondea, solo_alnum, suma_meses
from leer_extractos import mismo_numero, unir


@dataclass
class Pago:
    fecha: date
    cuota: Decimal
    interes: Decimal
    pendiente: Decimal  # después del pago


def asignar(extractos, cuentas, avisos):
    """Reparte los extractos entre las cuentas: por número de cuenta o por el nombre del archivo."""
    grupos = defaultdict(list)
    for e in extractos:
        cand = [i for i, c in enumerate(cuentas) if c.iban and e.iban and mismo_numero(c.iban, e.iban)]
        if not cand:
            cand = [i for i, c in enumerate(cuentas) if c.archivo and solo_alnum(c.archivo) in solo_alnum(e.archivo)
                    and not (c.iban and e.iban)]
        if len(cand) == 1:
            grupos[cand[0]].append(e)
        else:
            num = f" (cuenta …{e.iban[-4:]})" if e.iban else ""
            motivo = "puede ser de varias cuentas" if cand else "no corresponde a ninguna cuenta"
            avisos.append(Aviso("critico", "EXTRACTO_SIN_CUENTA", e.archivo, f"Este extracto{num} {motivo} de financiacion.xlsx. Pon el IBAN o el nombre del archivo en su fila. "
                                "No se ha usado."))
    for i, c in enumerate(cuentas):
        c.historia = unir(grupos[i], f"{c.banco} · {c.nombre}", avisos)
        if getattr(c, "en_positivo", False):
            for m in c.historia.movs:
                m.importe, m.saldo = -m.importe, -m.saldo
            if c.historia.saldo_inicial is not None:
                c.historia.saldo_inicial *= -1


def fechas_pago(p, desde, hasta):
    """Fechas de cargo en (desde, hasta]. Se cuentan hacia atrás desde el vencimiento."""
    k, fechas = 0, []
    while True:
        d = suma_meses(p.vencimiento, -k * p.periodo, p.dia) if k else p.vencimiento
        if d <= desde:
            return fechas[::-1]
        if d <= hasta:
            fechas.append(d)
        k += 1


def cuadro(p):
    """Pagos desde la fecha del capital pendiente hasta el vencimiento, con interés simple por periodo."""
    r = p.interes / 100 * p.periodo / 12
    saldo, pagos = p.pendiente, []
    for d in fechas_pago(p, p.fecha_pendiente, p.vencimiento):
        interes = redondea(saldo * r)
        cuota = saldo + interes if d == p.vencimiento else min(p.cuota, saldo + interes)
        saldo -= cuota - interes
        if cuota:
            pagos.append(Pago(d, cuota, interes, saldo))
    return pagos


def cargo_banco(p, cuota):
    """Lo que sale de la cuenta: en el leasing la cuota lleva IVA."""
    return redondea(cuota * (1 + p.iva / 100))
