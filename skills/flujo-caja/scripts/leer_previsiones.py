"""Lee previsiones.xlsx: lo que falta por cobrar y por pagar."""
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal

import openpyxl

from comun import CERO, Aviso, norm, numero, redondea
from leer_financiacion import Falta, _filas


@dataclass
class Factura:
    tercero: str
    numero: str
    importe: Decimal
    vencimiento: date
    retraso: int = None  # días que suele tardar de más
    dudosa: bool = False
    anticipada: bool = False
    aplazable: bool = False


@dataclass
class Fijo:
    concepto: str
    grupo: str
    importe: Decimal  # con signo: negativo si sale
    dia: int
    periodo: int = 1
    desde: date = None
    hasta: date = None
    texto: str = ""


@dataclass
class Suelto:
    concepto: str
    grupo: str
    importe: Decimal  # con signo
    fecha: date
    previsto: bool = False
    aplazable: bool = False


@dataclass
class Previsiones:
    colchon: Decimal = CERO
    retraso: int = 0
    cobrar: list = field(default_factory=list)
    pagar: list = field(default_factory=list)
    fijos: list = field(default_factory=list)
    sueltos: list = field(default_factory=list)


def _si(f, nombre):
    t = norm(f.texto(nombre))
    if t in ("", "no", "n"):
        return False
    if t in ("si", "s", "x"):
        return True
    raise Falta(f"en «{nombre}», pon «sí» o déjalo vacío")


def _dias(f, nombre):
    n = f.numero(nombre)
    if n is not None and (n != int(n) or n > 365):
        raise Falta(f"en «{nombre}», pon un número de días")
    return None if n is None else int(n)


def _con_signo(f):
    que = norm(f.texto("Cobro o pago", obligatorio=True))
    x = f.numero("Importe", obligatorio=True)
    if que[:1] == "c" or que.startswith("entra"):
        return x
    if que[:1] == "p" or que.startswith("sale"):
        return -x
    raise Falta("en «Cobro o pago», pon «cobro» o «pago»")


def _cobrar(f):
    return Factura(f.texto("Cliente", obligatorio=True), f.texto("Factura"), f.numero("Importe", obligatorio=True, minimo=None), f.fecha("Vencimiento", obligatorio=True),
                   _dias(f, "Retraso"), dudosa=_si(f, "Dudosa"), anticipada=_si(f, "Anticipada"))


def _pagar(f):
    return Factura(f.texto("Proveedor", obligatorio=True), f.texto("Factura"), f.numero("Importe", obligatorio=True, minimo=None), f.fecha("Vencimiento", obligatorio=True),
                   aplazable=_si(f, "Se puede aplazar"))


def _fijo(f):
    x = Fijo(f.texto("Concepto", obligatorio=True), f.texto("Grupo") or "Otros", _con_signo(f), int(f.numero("Día", obligatorio=True)), f.periodo("Periodicidad", defecto=1),
             f.fecha("Desde"), f.fecha("Hasta"), f.texto("Texto en el extracto"))
    if not 1 <= x.dia <= 31:
        raise Falta("«Día» debe estar entre 1 y 31")
    if x.periodo > 1 and not x.desde:
        raise Falta("si no es mensual, pon en «Desde» la fecha de un pago")
    return x


def _suelto(f):
    t = norm(f.texto("Seguro o previsto"))
    if t[:1] not in ("", "s", "p"):
        raise Falta("en «Seguro o previsto», pon «seguro» o «previsto»")
    return Suelto(f.texto("Concepto", obligatorio=True), f.texto("Grupo") or "Otros", _con_signo(f), f.fecha("Fecha", obligatorio=True), t[:1] == "p", _si(f, "Se puede aplazar"))


def leer(ruta, avisos):
    libro = openpyxl.load_workbook(ruta, data_only=True)
    pre = Previsiones()
    if "Ajustes" in libro.sheetnames:
        for etiqueta, valor, *_ in libro["Ajustes"].iter_rows(min_col=1, max_col=2, values_only=True):
            clave = norm(etiqueta)
            try:
                n = numero(valor) if clave.startswith(("colchon", "dias de retraso")) else None
                if n is not None and n < 0:
                    raise ValueError("no puede ser negativo")
            except ValueError as e:
                avisos.append(Aviso("critico", "FILA_INCOMPLETA", "Ajustes", f"{etiqueta}: {e}."))
                continue
            if n is not None and clave.startswith("colchon"):
                pre.colchon = redondea(n)
            elif n is not None:
                pre.retraso = int(n)
    for hoja, primera, destino, convierte in (("por cobrar", "cliente", pre.cobrar, _cobrar), ("por pagar", "proveedor", pre.pagar, _pagar),
                                              ("cada mes", "concepto", pre.fijos, _fijo), ("sueltos", "concepto", pre.sueltos, _suelto)):
        filas = _filas(libro, hoja, primera)
        if filas is None:
            avisos.append(Aviso("critico", "FALTA_HOJA", ruta.name, f"Falta la hoja «{hoja}». Si no tienes nada de eso, déjala vacía."))
            continue
        for n, f in filas:
            try:
                destino.append(convierte(f))
            except Falta as e:
                avisos.append(Aviso("critico", "FILA_INCOMPLETA", f"{f.hoja}, fila {n}", f"No se ha incluido: {e}. La previsión está incompleta hasta que lo corrijas."))
    return pre
