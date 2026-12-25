"""Lee financiacion.xlsx: lo que no viene en el extracto (límites, tipos, vencimientos, garantías)."""
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal

import openpyxl

from comun import CERO, Aviso, columna, fecha, norm, numero, redondea
from leer_extractos import Historia

PERIODOS = {"mensual": 1, "bimestral": 2, "trimestral": 3, "semestral": 6, "anual": 12}


@dataclass
class Cuenta:
    banco: str
    nombre: str
    iban: str = ""
    archivo: str = ""
    historia: Historia = field(default_factory=Historia)


@dataclass
class Poliza(Cuenta):
    limite: Decimal = CERO
    interes: Decimal = CERO
    vencimiento: date = None
    garantia: str = ""
    base: int = 360
    periodo: int = 3
    en_positivo: bool = False
    fijo: str = ""


@dataclass
class Prestamo:
    banco: str
    nombre: str
    tipo: str
    pendiente: Decimal
    fecha_pendiente: date
    interes: Decimal
    cuota: Decimal
    dia: int
    vencimiento: date
    inicial: Decimal = None
    periodo: int = 1
    pago_final: Decimal = CERO
    iva: Decimal = CERO
    texto: str = ""
    garantia: str = ""
    fijo: str = ""


@dataclass
class OtraLinea:
    banco: str
    nombre: str
    limite: Decimal
    dispuesto: Decimal
    fecha_dato: date
    vencimiento: date = None
    garantia: str = ""
    interes: Decimal = None
    fijo: str = ""

    @property
    def es_aval(self):
        return "aval" in norm(self.nombre)


@dataclass
class Financiacion:
    empresa: str = ""
    cuentas: list = field(default_factory=list)
    polizas: list = field(default_factory=list)
    prestamos: list = field(default_factory=list)
    otras: list = field(default_factory=list)


class Falta(Exception):
    pass


class _Fila:
    def __init__(self, hoja, cab, celdas):
        self.hoja, self.cab, self.celdas = hoja, cab, celdas

    def crudo(self, *nombres):
        i = columna(self.cab, *nombres)
        return self.celdas[i] if i is not None and i < len(self.celdas) else None

    def _valor(self, nombres, obligatorio, convierte, que):
        c = self.crudo(*nombres)
        v = c.value if c is not None else None
        if v is None or str(v).strip() == "":
            if obligatorio:
                raise Falta(f"falta «{nombres[0]}»")
            return None
        try:
            r = convierte(v, c)
        except ValueError as e:
            raise Falta(f"en «{nombres[0]}», {e}")
        if r is None:
            raise Falta(f"en «{nombres[0]}», «{v}» no es {que}")
        return r

    def texto(self, *nombres, obligatorio=False):
        return self._valor(nombres, obligatorio, lambda v, c: str(v).strip(), "un texto") or ""

    def numero(self, *nombres, obligatorio=False, minimo=0):
        def conv(v, c):
            n = numero(v)
            if minimo is not None and n < minimo:
                raise ValueError(f"«{v}» no puede ser negativo")
            return redondea(n)
        return self._valor(nombres, obligatorio, conv, "un importe")

    def porcentaje(self, *nombres, obligatorio=False):
        def conv(v, c):
            n = numero(v)
            if not isinstance(v, str) and "%" in (c.number_format or ""):
                n *= 100  # Excel guarda 5,25 % como 0,0525
            if not 0 <= n <= 30:
                raise ValueError(f"«{v}» no parece un porcentaje anual (pon 5,25 para un 5,25 %)")
            return n
        return self._valor(nombres, obligatorio, conv, "un porcentaje")

    def fecha(self, *nombres, obligatorio=False):
        return self._valor(nombres, obligatorio, lambda v, c: fecha(v), "una fecha (dd/mm/aaaa)")

    def fijo(self):
        def conv(v, c):
            return {"f": "Fijo", "v": "Variable"}.get(norm(v)[:1])
        return self._valor(("Fijo o variable",), False, conv, "fijo ni variable") or ""

    def periodo(self, *nombres, defecto):
        def conv(v, c):
            return PERIODOS.get(norm(v))
        return self._valor(nombres, False, conv, "mensual, trimestral, semestral o anual") or defecto


def _filas(libro, nombre_hoja, primera="banco"):
    ws = next((w for w in libro.worksheets if norm(w.title).startswith(nombre_hoja)), None)
    if ws is None:
        return None
    cab, filas = None, []
    for celdas in ws.iter_rows():
        valores = [c.value for c in celdas]
        if cab is None:
            if norm(valores[0]) == primera:
                cab = valores
        elif any(v not in (None, "") for v in valores):
            filas.append((celdas[0].row, _Fila(ws.title, cab, celdas)))
    return filas


def _cuenta(f):
    return Cuenta(f.texto("Banco", obligatorio=True), f.texto("Nombre", obligatorio=True), f.texto("IBAN"), f.texto("Archivo"))


def _poliza(f):
    base = f.numero("Base") or 360
    if base not in (360, 365):
        raise Falta("«Base» debe ser 360 o 365")
    return Poliza(f.texto("Banco", obligatorio=True), f.texto("Nombre", obligatorio=True), f.texto("IBAN"), f.texto("Archivo"),
                  limite=f.numero("Límite", obligatorio=True, minimo=Decimal("0.01")), interes=f.porcentaje("Interés", obligatorio=True),
                  vencimiento=f.fecha("Vencimiento", obligatorio=True), garantia=f.texto("Garantía"), base=int(base),
                  periodo=f.periodo("Liquidación", defecto=3), en_positivo=norm(f.texto("Dispuesto en positivo")) in ("si", "s", "x"), fijo=f.fijo())


def _prestamo(f):
    p = Prestamo(f.texto("Banco", obligatorio=True), f.texto("Nombre", obligatorio=True), f.texto("Tipo") or "Préstamo",
                 f.numero("Capital pendiente", obligatorio=True), f.fecha("Fecha del capital", obligatorio=True), f.porcentaje("Interés", obligatorio=True),
                 f.numero("Cuota", obligatorio=True), int(f.numero("Día de cargo") or 0), f.fecha("Vencimiento", obligatorio=True), f.numero("Importe inicial"),
                 f.periodo("Periodicidad", defecto=1), f.numero("Pago final") or CERO, f.porcentaje("IVA") or CERO, f.texto("Texto en el extracto"), f.texto("Garantía"), f.fijo())
    if not 0 <= p.dia <= 31:
        raise Falta("«Día de cargo» debe estar entre 1 y 31")
    p.dia = p.dia or p.vencimiento.day
    return p


def _otra(f):
    return OtraLinea(f.texto("Banco", obligatorio=True), f.texto("Tipo", obligatorio=True), f.numero("Límite", obligatorio=True),
                     f.numero("Dispuesto", obligatorio=True), f.fecha("Fecha del dato", obligatorio=True), f.fecha("Vencimiento"), f.texto("Garantía"), f.porcentaje("Interés"), f.fijo())


def leer(ruta, avisos):
    libro = openpyxl.load_workbook(ruta, data_only=True)
    fin = Financiacion()
    if "Empresa" in libro.sheetnames:
        for etiqueta, valor, *_ in libro["Empresa"].iter_rows(min_col=1, max_col=2, values_only=True):
            if norm(etiqueta).startswith("nombre") and valor:
                fin.empresa = str(valor).strip()
    for hoja, destino, convierte in (("cuentas", fin.cuentas, _cuenta), ("polizas", fin.polizas, _poliza),
                                     ("prestamos", fin.prestamos, _prestamo), ("otras", fin.otras, _otra)):
        filas = _filas(libro, hoja)
        if filas is None:
            avisos.append(Aviso("critico", "FALTA_HOJA", ruta.name, f"Falta la hoja «{hoja}». Si no tienes nada de eso, déjala vacía."))
            continue
        for n, f in filas:
            try:
                destino.append(convierte(f))
            except Falta as e:
                avisos.append(Aviso("critico", "FILA_INCOMPLETA", f"{f.hoja}, fila {n}", f"No se ha incluido: {e}. La previsión está incompleta hasta que lo corrijas."))
    return fin
