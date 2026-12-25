"""Utilidades compartidas: importes, fechas, texto y avisos."""
import calendar
import re
import unicodedata
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

CENT = Decimal("0.01")
CERO = Decimal("0")
IGNORADOS = {"desktop.ini", "thumbs.db", ".ds_store", ".gitkeep"}
MESES_CORTOS = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]

TITULOS_AVISO = {"NO_LEIDO": "Archivo sin leer", "EXTRACTO_INCOMPLETO": "Extracto incompleto", "DIVISA": "Cuenta en otra moneda", "SIN_SALDO": "Extracto sin saldo",
                 "SIN_MOVIMIENTOS": "Extracto vacío", "SIN_EXTRACTOS": "Faltan los extractos", "SALTO_DE_SALDO": "Falta algún extracto",
                 "EXTRACTO_SIN_CUENTA": "Extracto sin cuenta", "FILA_INCOMPLETA": "Falta un dato en tu Excel", "FALTA_HOJA": "Falta una hoja",
                 "PRESTAMO_FECHA": "Fecha del préstamo posterior", "SIN_EXTRACTO": "Falta el extracto", "EXTRACTO_ANTIGUO": "Extracto antiguo",
                 "SIGNO_DUDOSO": "Signo dudoso", "FACTURA_REPETIDA": "Factura repetida", "YA_COBRADA": "Ya está cobrada", "YA_PAGADA": "Ya está pagada",
                 "QUIZA_COBRADA": "¿Ya está cobrada?", "QUIZA_PAGADA": "¿Ya está pagada?", "FALTA_IMPUESTO": "Falta un impuesto",
                 "FALTA_GASTO": "Falta un gasto de cada mes", "SIN_VENTAS": "No hay ventas nuevas", "SIN_CONTAR": "No se cuenta"}


@dataclass
class Aviso:
    nivel: str  # critico | atencion | info
    tipo: str
    doc: str
    texto: str
    titulo: str = ""  # el aviso en cinco palabras

    def __post_init__(self):
        self.titulo = self.titulo or TITULOS_AVISO.get(self.tipo) or self.tipo.replace("_", " ").capitalize()


def ignorable(ruta):
    n = Path(ruta).name
    return n.startswith((".", "~$")) or n.lower() in IGNORADOS


def redondea(x):
    return Decimal(x).quantize(CENT, ROUND_HALF_UP)


def _agrupado(partes):
    return 1 <= len(partes[0]) <= 3 and all(len(p) == 3 for p in partes[1:])


def numero(texto):
    """Decimal a partir de '1.234,56 €', '1,234.56', '-3.2' o un número de Excel. None si está vacío.

    Lo ambiguo ('1,234') o lo que no es un número lanza ValueError: nunca se adivina.
    """
    if texto is None or str(texto).strip() == "":
        return None
    if isinstance(texto, (int, float, Decimal)):
        return Decimal(str(texto))
    original = str(texto)
    t = re.sub(r"(?i)eur(os)?|[€%\s\u00a0+]", "", original.replace("−", "-"))
    negativo = t.count("-") == 1 and (t.startswith("-") or t.endswith("-"))
    cuerpo = t.strip("-")
    if t.count("-") > 1 or not re.fullmatch(r"\d[\d.,]*", cuerpo) or ("-" in t and not negativo):
        raise ValueError(f"«{original}» no es un número")
    ambiguo = ValueError(f"«{original}» es ambiguo: no se sabe si la coma o el punto son decimales")
    if "," in cuerpo and "." in cuerpo:
        dec = "," if cuerpo.rfind(",") > cuerpo.rfind(".") else "."
        miles = "." if dec == "," else ","
        entero, _, frac = cuerpo.rpartition(dec)
        if dec in entero or not frac or not _agrupado(entero.split(miles)):
            raise ambiguo
        valor = entero.replace(miles, "") + "." + frac
    elif "," in cuerpo or "." in cuerpo:
        sep = "," if "," in cuerpo else "."
        partes = cuerpo.split(sep)
        if len(partes) > 2:
            if not _agrupado(partes):
                raise ambiguo
            valor = "".join(partes)
        else:
            izq, der = partes
            if not der:
                raise ambiguo
            if len(der) != 3 or izq.strip("0") == "":
                valor = f"{izq}.{der}"
            elif sep == "." and _agrupado(partes):
                valor = izq + der  # 1.200 -> 1200 (miles a la española)
            else:
                raise ambiguo
    else:
        valor = cuerpo
    return Decimal(("-" if negativo else "") + valor)


def importe(texto):
    n = numero(texto)
    return None if n is None else redondea(n)


def euros(x, decimales=2):
    x = Decimal(x).quantize(Decimal(1).scaleb(-decimales), ROUND_HALF_UP)  # 0,5 sube, como en Excel
    s = f"{x:,.{decimales}f}".replace(",", "#").replace(".", ",").replace("#", ".")
    return "0" + s[2:] if s.startswith("-0") and not re.search("[1-9]", s) else s


def pct(x, decimales=2):
    return f"{x:.{decimales}f}".replace(".", ",") + " %"


def fecha(valor):
    """date a partir de una fecha de Excel, 2026-10-05, 05/10/2026 o 05/10/26. None si no es válida."""
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    t = str(valor or "").strip()
    m = re.match(r"(\d{4})-(\d{1,2})-(\d{1,2})(?!\d)", t)
    if m:
        a, mes, d = map(int, m.groups())
    else:
        m = re.match(r"(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{4}|\d{2})(?!\d)", t)
        if not m:
            return None
        d, mes, a = map(int, m.groups())
        a += 2000 if a < 100 else 0
    try:
        return date(a, mes, d)
    except ValueError:
        return None


def fecha_es(d):
    return f"{d.day} {MESES_CORTOS[d.month - 1]} {d.year}"


def ultimo_dia(a, m):
    return calendar.monthrange(a, m)[1]


def suma_meses(d, n, dia=None):
    """Mueve la fecha n meses. El día se recorta si el mes es más corto."""
    total = d.year * 12 + d.month - 1 + n
    a, m = total // 12, total % 12 + 1
    return date(a, m, min(dia or d.day, ultimo_dia(a, m)))


def norm(texto):
    t = unicodedata.normalize("NFKD", str(texto or "")).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", t.lower()).strip()


def solo_alnum(texto):
    return re.sub(r"[^a-z0-9]", "", norm(texto))


def columna(cabecera, *nombres):
    """Índice de la primera cabecera que empieza por alguno de los nombres."""
    for n in nombres:
        for i, c in enumerate(cabecera):
            if norm(c).startswith(norm(n)):
                return i
    return None


# Se enseñan al final del panel y del Excel.
POOL = ("Pool bancario con Claude", "Gratis, en GitHub. Usa el mismo financiacion.xlsx y te dice cuánto debes a cada banco y qué vence.", "https://github.com/isaacromadotes/pool-bancario-claude")
TIENDA = "https://planillasexcel.es/tienda/"
PLANTILLAS = (
    ("Flujo de caja mensual", "Para rellenar a mano, sin extractos ni Claude.", "https://planillasexcel.es/producto/plantilla-excel-flujo-caja-mensual/"),
    ("Control de vencimientos", "Facturas, contratos y licencias, con avisos a 90, 60 y 30 días.", "https://planillasexcel.es/producto/control-de-vencimientos-en-excel/"),
    ("Conciliación bancaria", "Cuadra el extracto con tu contabilidad y enseña la diferencia.", "https://planillasexcel.es/producto/conciliacion-bancaria-google-sheets/"),
    ("Pack finanzas", "Ocho plantillas: resultados, caja, balance y cuadro de mando, entre otras.", "https://planillasexcel.es/producto/pack-plantillas-excel-finanzas/"),
)


FESTIVOS = {(1, 1), (1, 6), (5, 1), (8, 15), (10, 12), (11, 1), (12, 6), (12, 8), (12, 25)}  # nacionales de fecha fija


def siguiente_habil(d):
    """El mismo día o el siguiente que no sea fin de semana ni festivo nacional de fecha fija."""
    while d.weekday() > 4 or (d.month, d.day) in FESTIVOS:
        d += timedelta(1)
    return d
