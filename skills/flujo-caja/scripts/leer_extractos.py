"""Lee extractos bancarios en Norma 43, CSV y Excel (.xls y .xlsx) y los une por cuenta.

Los importes negativos son salidas de dinero. Un saldo negativo es dinero que se debe al banco.
"""
import csv
import io
import re
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, timedelta
from decimal import Decimal
from pathlib import Path

import openpyxl

from comun import Aviso, columna, euros, fecha, ignorable, importe, norm, solo_alnum

IBAN = re.compile(r"(?<![A-Z0-9])ES\d{2}(?:[\s-]?\d{4}){5}(?!\d)", re.I)  # en el nombre del archivo puede ir entre guiones bajos
# Conceptos comunes de la Norma 43, para movimientos sin texto
CONCEPTOS_43 = {"01": "Reintegro", "02": "Ingreso", "03": "Recibo domiciliado", "04": "Transferencia", "05": "Cuota de préstamo",
                "06": "Remesa de efectos", "09": "Operación de valores", "12": "Tarjeta", "14": "Devolución",
                "15": "Nómina", "17": "Gastos bancarios"}


@dataclass
class Movimiento:
    fecha: date
    concepto: str
    importe: Decimal
    saldo: Decimal
    fecha_valor: date = None

    @property
    def clave(self):
        """Sin el concepto: el mismo movimiento trae otro texto en Norma 43 que en Excel."""
        return (self.fecha, self.importe, self.saldo)


@dataclass
class Extracto:
    archivo: str
    movs: list
    iban: str = ""     # IBAN completo o, en Norma 43, entidad+oficina+cuenta (18 cifras)
    fin: date = None
    inicio: date = None
    saldo_inicial: Decimal = None


@dataclass
class Historia:
    """Movimientos de una cuenta, ya unidos y ordenados."""
    movs: list = field(default_factory=list)
    inicio: date = None
    fin: date = None
    saldo_inicial: Decimal = None

    def saldo(self, dia):
        """Saldo al final del día. None si los extractos no llegan tan atrás."""
        if self.inicio is None or dia < self.inicio:
            return None
        saldo = self.saldo_inicial
        for m in self.movs:
            if m.fecha > dia:
                break
            saldo = m.saldo
        return saldo


def mismo_numero(a, b):
    """Compara dos cuentas: IBAN de 24 caracteres o las 18 cifras de la Norma 43 (sin dígitos de control)."""
    def corto(x):
        x = solo_alnum(x)
        return x[4:12] + x[14:] if x.startswith("es") and len(x) == 24 else x
    a, b = corto(a), corto(b)
    return len(a) == 18 and a == b


# --- Norma 43 ---------------------------------------------------------------

def _fecha43(t):
    return date(2000 + int(t[:2]), int(t[2:4]), int(t[4:6]))


def _imp43(signo, t):
    if signo not in "12":
        raise ValueError(f"signo «{signo}» no válido")
    return Decimal(t).scaleb(-2) * (-1 if signo == "1" else 1)


def leer_norma43(texto, nombre, avisos):
    """Un fichero puede traer varias cuentas. Se comprueban los totales que declara el propio banco."""
    salida, ext, saldo, trozos, tot = [], None, None, [], None

    def cierra_mov():
        if ext and ext.movs and trozos:
            ext.movs[-1].concepto = " ".join(" ".join(trozos).split()) or ext.movs[-1].concepto
        trozos.clear()

    for n, linea in enumerate(texto.splitlines(), 1):
        linea = linea.rstrip("\r\n\x1a").ljust(80)
        reg = linea[:2]
        try:
            if reg == "11":
                if ext is not None:
                    raise ValueError("empieza otra cuenta sin cerrar la anterior")
                saldo = _imp43(linea[32], linea[33:47])
                ext = Extracto(nombre, [], linea[2:20], _fecha43(linea[26:32]), _fecha43(linea[20:26]), saldo)
                tot = {"n1": 0, "n2": 0, "1": Decimal(0), "2": Decimal(0)}
                divisa = linea[47:50]
            elif reg == "22":
                imp = _imp43(linea[27], linea[28:42])
                cierra_mov()
                saldo += imp
                tot["n" + linea[27]] += 1
                tot[linea[27]] += abs(imp)
                ref = linea[52:80].strip().strip("0 ")
                ext.movs.append(Movimiento(_fecha43(linea[10:16]), CONCEPTOS_43.get(linea[22:24], "Movimiento") + (f" {ref}" if ref else ""),
                                           imp, saldo, _fecha43(linea[16:22])))
            elif reg == "23":
                trozos.append(linea[4:42] + linea[42:80])
            elif reg == "33":
                cierra_mov()
                esperado = (int(linea[20:25]), Decimal(linea[25:39]).scaleb(-2), int(linea[39:44]), Decimal(linea[44:58]).scaleb(-2), _imp43(linea[58], linea[59:73]))
                if esperado != (tot["n1"], tot["1"], tot["n2"], tot["2"], saldo):
                    avisos.append(Aviso("critico", "EXTRACTO_INCOMPLETO", nombre, f"Los movimientos de la cuenta …{ext.iban[-4:]} no cuadran con los totales "
                                        f"que declara el banco (saldo final {euros(esperado[4])} €). Descárgalo otra vez. No se ha usado."))
                elif divisa != "978":
                    avisos.append(Aviso("critico", "DIVISA", nombre, f"La cuenta …{ext.iban[-4:]} no está en euros. No se ha incluido."))
                else:
                    salida.append(ext)
                ext = None
        except (ValueError, ArithmeticError, IndexError, KeyError, AttributeError, TypeError) as e:
            avisos.append(Aviso("critico", "NO_LEIDO", nombre, f"Norma 43: la línea {n} no es válida ({e}). No se ha usado este archivo."))
            return []
    if ext is not None:
        avisos.append(Aviso("critico", "EXTRACTO_INCOMPLETO", nombre, "El fichero está cortado: falta el registro final de una cuenta. No se ha usado esa cuenta."))
    return salida


# --- CSV y Excel --------------------------------------------------------------

def _texto(ruta):
    datos = Path(ruta).read_bytes()
    for cod in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return datos.decode(cod)
        except UnicodeDecodeError:
            pass


def _filas_csv(texto):
    lineas = texto.splitlines()
    for l in lineas:
        if _es_cabecera([l]):
            sep = max(";,\t|", key=l.count)
            return list(csv.reader(lineas, delimiter=sep))
    return []


def _es_cabecera(fila):
    n = " ".join(norm(c) for c in fila)
    return ("fecha" in n or re.search(r"\bf\. ?(oper|cont|valor)", n)) and ("importe" in n or ("cargo" in n and "abono" in n) or ("debe" in n and "haber" in n))


def _dia(valor):
    """Fecha de una celda. Excel también la puede dar como número de días (46356 es el 30/11/2026)."""
    if isinstance(valor, (int, float)) and 36526 <= valor < 73051:  # de 2000 a 2099
        return date(1899, 12, 30) + timedelta(int(valor))
    return fecha(valor)


def leer_tabla(filas, nombre, avisos):
    ini = next((i for i, f in enumerate(filas) if _es_cabecera(f)), None)
    if ini is None:
        avisos.append(Aviso("critico", "NO_LEIDO", nombre, "No encuentro una cabecera con Fecha, Concepto, Importe (o Cargo y Abono) y Saldo."))
        return []
    cab = filas[ini]
    i_v = columna(cab, "fecha valor", "f. valor", "f.valor")
    sin_valor = [None if i == i_v else c for i, c in enumerate(cab)]
    i_f = columna(sin_valor, "fecha oper", "f. oper", "f.oper", "fecha mov", "fecha cont", "f. cont", "f.cont", "fecha")
    i_c = columna(cab, "concepto", "descripcion", "detalle", "movimiento")
    # Algunos bancos reparten el texto en varias columnas
    textos = [i_c] + [i for i in (columna(cab, t) for t in ("mas datos", "beneficiario", "observaciones")) if i is not None and i != i_c]
    i_i, i_s = columna(cab, "importe"), columna(cab, "saldo")
    i_cargo, i_abono = columna(cab, "cargo", "debe"), columna(cab, "abono", "haber")
    if i_f is None or i_c is None or (i_i is None and (i_cargo is None or i_abono is None)):
        avisos.append(Aviso("critico", "NO_LEIDO", nombre, "Falta la columna de fecha, de concepto o de importe."))
        return []
    if i_s is None:
        avisos.append(Aviso("critico", "SIN_SALDO", nombre, "El extracto no trae la columna Saldo y sin ella no se sabe cuánto hay. Descárgalo con saldo o en Norma 43."))
        return []

    def celda(f, i):
        return f[i] if i is not None and i < len(f) else None

    movs = []
    for n, f in enumerate(filas[ini + 1:], ini + 2):
        d = _dia(celda(f, i_f))
        try:
            saldo = importe(celda(f, i_s))
            if i_i is not None:
                imp = importe(celda(f, i_i))
            else:
                cargo, abono = importe(celda(f, i_cargo)), importe(celda(f, i_abono))
                imp = None if cargo is None and abono is None else abs(abono or 0) - abs(cargo or 0)
        except ValueError as e:
            if d is None:  # pie del extracto
                continue
            avisos.append(Aviso("critico", "NO_LEIDO", nombre, f"Fila {n}: {e}. No se ha usado este archivo."))
            return []
        if d is None and imp is None:
            continue
        if d is None or imp is None or saldo is None:
            avisos.append(Aviso("critico", "NO_LEIDO", nombre, f"Fila {n}: falta la fecha, el importe o el saldo. No se ha usado este archivo."))
            return []
        movs.append(Movimiento(d, " ".join(" ".join(str(celda(f, i) or "") for i in textos).split()), imp, saldo, _dia(celda(f, i_v))))
    if not movs:
        avisos.append(Aviso("atencion", "SIN_MOVIMIENTOS", nombre, "El extracto no tiene movimientos."))
        return []
    movs = _del_antiguo_al_nuevo(movs)
    cabecera = " ".join(str(c) for f in filas[:ini] for c in f if c is not None) + " " + nombre
    m = IBAN.search(cabecera)
    return [Extracto(nombre, movs, solo_alnum(m.group()) if m else "", movs[-1].fecha, movs[0].fecha, movs[0].saldo - movs[0].importe)]


def _saltos(movs):
    return sum(a.saldo + b.importe != b.saldo for a, b in zip(movs, movs[1:]))


def _del_antiguo_al_nuevo(movs):
    """Muchos bancos ponen lo más nuevo arriba. Manda la cadena de saldos y, si no aclara nada, la fecha."""
    return min(movs, movs[::-1], key=lambda ms: (_saltos(ms), ms[0].fecha > ms[-1].fecha))


def _filas_xls(datos):
    """Primera hoja de un .xls antiguo."""
    import xlrd  # aquí, para que sin ella se lea todo lo demás
    libro = xlrd.open_workbook(file_contents=datos, logfile=io.StringIO())

    def valor(c):
        if c.ctype == xlrd.XL_CELL_DATE:
            return xlrd.xldate_as_datetime(c.value, libro.datemode)
        return "#ERROR" if c.ctype == xlrd.XL_CELL_ERROR else c.value
    return [[valor(c) for c in fila] for fila in libro.sheet_by_index(0).get_rows()]


def _filas_excel(datos):
    """El tipo lo dice el contenido: hay bancos que llaman .xls a un .xlsx."""
    if datos.startswith(b"\xd0\xcf\x11\xe0"):
        return _filas_xls(datos)
    libro = openpyxl.load_workbook(io.BytesIO(datos), data_only=True)
    return [list(f) for f in libro.worksheets[0].iter_rows(values_only=True)]


def leer_carpeta(carpeta, avisos):
    extractos = []
    carpeta = Path(carpeta)
    if not carpeta.is_dir():
        avisos.append(Aviso("critico", "SIN_EXTRACTOS", "extractos/", "No existe la carpeta extractos/."))
        return extractos
    for ruta in sorted(carpeta.iterdir(), key=lambda p: p.name.lower()):
        if ignorable(ruta):
            continue
        ext = ruta.suffix.lower()
        if ruta.is_dir():
            avisos.append(Aviso("critico", "NO_LEIDO", ruta.name, "Es una subcarpeta y no se leen. Saca los extractos a extractos/."))
        elif ext in (".xls", ".xlsx", ".xlsm"):
            try:
                filas = _filas_excel(ruta.read_bytes())
            except ImportError:
                avisos.append(Aviso("critico", "NO_LEIDO", ruta.name, "Para leer archivos .xls falta una librería. Instálala con: python -m pip install xlrd"))
                continue
            except Exception:
                avisos.append(Aviso("critico", "NO_LEIDO", ruta.name, "No se puede abrir. Ábrelo en Excel y guárdalo como .xlsx."))
                continue
            extractos += leer_tabla(filas, ruta.name, avisos)
        elif ext in (".csv", ".n43", ".q43", ".c43", ".txt", ".aeb", ".43", ""):
            texto = _texto(ruta)
            if re.match(r"\s*11\d{18}", texto):
                extractos += leer_norma43(texto.lstrip(), ruta.name, avisos)
            else:
                extractos += leer_tabla(_filas_csv(texto), ruta.name, avisos)
        else:
            avisos.append(Aviso("critico", "NO_LEIDO", ruta.name, f"No leo archivos {ext}. Vale Norma 43, CSV o Excel."))
    return extractos


def unir(extractos, nombre, avisos):
    """Une varios extractos de una cuenta sin repetir los movimientos que salen en dos archivos."""
    if not extractos:
        return Historia()
    extractos = sorted(extractos, key=lambda e: (e.inicio, e.fin))
    movs, vistos = [], Counter()
    for e in extractos:
        en_este = Counter()
        for m in e.movs:
            en_este[m.clave] += 1
            if en_este[m.clave] > vistos[m.clave]:
                movs.append(m)
        vistos |= en_este
    if _saltos(movs):
        movs.sort(key=lambda m: m.fecha)
    # Si los saldos encadenan, el orden del banco es bueno aunque un pago con tarjeta lleve fecha de días antes
    for a, b in zip(movs, movs[1:]):
        b.fecha = max(a.fecha, b.fecha)
    h = Historia(movs, extractos[0].inicio, max([e.fin for e in extractos] + [m.fecha for m in movs[-1:]]), extractos[0].saldo_inicial)
    previo = h.saldo_inicial
    for m in movs:
        if previo + m.importe != m.saldo:
            avisos.append(Aviso("critico", "SALTO_DE_SALDO", nombre, f"El {m.fecha:%d/%m/%Y} el saldo pasa de {euros(previo)} a {euros(m.saldo)} € con un movimiento de "
                                f"{euros(m.importe)} €. Falta algún movimiento o algún extracto."))
            break
        previo = m.saldo
    return h
