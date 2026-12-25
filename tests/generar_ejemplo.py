"""Crea las plantillas y la empresa inventada: bancos, clientes, importes y nombres son ficticios.

Uso: python tests/generar_ejemplo.py
"""
import csv
import random
import sys
from datetime import date, timedelta
from decimal import Decimal as D
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "skills/flujo-caja/scripts"))

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from comun import euros
from deuda import cargo_banco
from leer_financiacion import Prestamo

FINANCIACION = {
    "Cuentas": ("Cuentas corrientes. Una fila por cuenta.", [
        ("Banco", ""), ("Nombre", "Para reconocerla: «Cuenta principal»"), ("IBAN", "Sirve para saber de qué cuenta es cada extracto"),
        ("Archivo", "Solo si el extracto no trae el IBAN: un trozo del nombre del archivo")]),
    "Pólizas": ("Pólizas de crédito. Los datos están en el contrato.", [
        ("Banco", ""), ("Nombre", ""), ("IBAN", "El de la cuenta de la póliza"), ("Archivo", "Solo si el extracto no trae el IBAN: un trozo del nombre del archivo"),
        ("Límite", "En euros"), ("Interés %", "Tipo anual: 5,25"), ("Vencimiento", "dd/mm/aaaa"), ("Garantía", "Personal, hipotecaria, aval de los socios…"),
        ("Liquidación", "Cada cuánto cobran intereses: mensual o trimestral. Vacío = trimestral"), ("Base", "Días del año para el interés: 360 o 365. Vacío = 360"),
        ("Dispuesto en positivo", "«sí» solo si tu banco enseña lo que debes sin signo menos"),
        ("Fijo o variable", "«fijo» o «variable». Puede quedar vacío")]),
    "Préstamos": ("Préstamos y leasing. Los datos están en el último recibo.", [
        ("Banco", ""), ("Nombre", ""), ("Tipo", "Préstamo, ICO, leasing, hipoteca…"), ("Importe inicial", "Lo que te prestaron"),
        ("Capital pendiente", "Lo que queda después del último recibo. En el leasing, sin IVA"), ("Fecha del capital pendiente", "La del último recibo"),
        ("Interés %", "Tipo anual: 4,10"), ("Cuota", "Intereses más capital. En el leasing, sin IVA"), ("Día de cargo", "Vacío = el día del vencimiento"),
        ("Vencimiento", "Fecha de la última cuota"), ("Periodicidad", "Mensual, trimestral, semestral o anual. Vacío = mensual"),
        ("Pago final", "Solo si al final hay un pago grande"), ("IVA %", "Solo en leasing: 21"), ("Texto en el extracto", "Cómo aparece el recibo. Sirve para comprobar la cuota"),
        ("Garantía", ""), ("Fijo o variable", "«fijo» o «variable». Puede quedar vacío")]),
    "Otras líneas": ("Anticipo de facturas, descuento, confirming, avales. El dispuesto lo pones tú.", [
        ("Banco", ""), ("Tipo", "Si es un aval, pon «Aval»"), ("Límite", ""), ("Dispuesto", ""), ("Fecha del dato", "De qué día es el dispuesto"), ("Vencimiento", ""), ("Garantía", ""),
        ("Interés %", "Tipo anual. Puede quedar vacío"), ("Fijo o variable", "«fijo» o «variable». Puede quedar vacío")]),
}

PREVISIONES = {
    "Por cobrar": ("Facturas que tus clientes aún no te han pagado. Con IVA.", [
        ("Cliente", ""), ("Factura", "Su número"), ("Importe", "Con IVA. Un abono, en negativo"), ("Vencimiento", "dd/mm/aaaa"),
        ("Retraso", "Días que este cliente suele tardar de más. Vacío = lo que ponga en Ajustes"), ("Dudosa", "«sí» si no crees que la cobres: no se cuenta"),
        ("Anticipada", "«sí» si el banco ya te adelantó el dinero")]),
    "Por pagar": ("Facturas de proveedores que aún no has pagado. Con IVA.", [
        ("Proveedor", ""), ("Factura", "Su número"), ("Importe", "Con IVA. Un abono, en negativo"), ("Vencimiento", "dd/mm/aaaa"), ("Se puede aplazar", "«sí» si el proveedor te dejaría pagar más tarde")]),
    "Cada mes": ("Lo que se repite: nóminas, seguros sociales, alquiler, luz… Los préstamos no: van en financiacion.xlsx.", [
        ("Concepto", ""), ("Grupo", "Para el resumen: Nóminas, Local, Suministros…"), ("Cobro o pago", ""), ("Importe", ""), ("Día", "Del mes. 31 = el último"),
        ("Periodicidad", "Mensual, bimestral, trimestral, semestral o anual. Vacío = mensual"), ("Desde", "Si no es mensual, la fecha de un pago"), ("Hasta", "Si se acaba"),
        ("Texto en el extracto", "Cómo aparece en el banco. Sirve para comprobar el importe")]),
    "Sueltos": ("Lo que pasa una vez: impuestos, paga extra, una compra grande y las ventas que esperas.", [
        ("Concepto", ""), ("Grupo", "Impuestos, Nóminas, Ventas previstas…"), ("Cobro o pago", ""), ("Importe", "Con IVA"), ("Fecha", "El día que se mueve el dinero"),
        ("Seguro o previsto", "«previsto» si aún no hay factura. Vacío = seguro"), ("Se puede aplazar", "«sí» si puedes pagarlo más tarde")]),
}
LISTAS = {"Dudosa": "sí,no", "Anticipada": "sí,no", "Se puede aplazar": "sí,no", "Cobro o pago": "cobro,pago", "Seguro o previsto": "seguro,previsto",
          "Periodicidad": "mensual,bimestral,trimestral,semestral,anual"}


def _hoja(wb, titulo, explica, cols, filas):
    ws = wb.create_sheet(titulo)
    ws["A1"] = explica
    ws["A1"].font = Font(name="Arial", size=11, bold=True, color="0B5345")
    for i, (c, nota) in enumerate(cols, 1):
        celda, letra = ws.cell(3, i, c), get_column_letter(i)
        celda.font, celda.fill = Font(name="Arial", bold=True, color="FFFFFF"), PatternFill("solid", fgColor="16A085")
        if nota:
            celda.comment = Comment(nota, "Flujo de caja", width=260, height=80)
        ws.column_dimensions[letra].width = max(14, len(c) + 4, 30 if c in ("IBAN", "Nombre", "Garantía", "Concepto", "Cliente", "Proveedor", "Texto en el extracto") else 0)
        if c in LISTAS:
            v = DataValidation(type="list", formula1=f'"{LISTAS[c]}"', allow_blank=True)
            ws.add_data_validation(v)
            v.add(f"{letra}4:{letra}500")
        for f in range(4, 200):
            if c.startswith(("Fecha", "Vencimiento", "Desde", "Hasta")):
                ws.cell(f, i).number_format = "dd/mm/yyyy"
            elif c.startswith(("Límite", "Importe", "Capital", "Cuota")) or c in ("Dispuesto", "Pago final"):
                ws.cell(f, i).number_format = "#,##0.00"
    for n, fila in enumerate(filas, 4):
        for i, v in enumerate(fila, 1):
            if v is not None:
                ws.cell(n, i).value = v
    ws.freeze_panes = "A4"


def libro(ruta, hojas, primera, datos=None):
    """primera: (nombre de la primera hoja, [(etiqueta, valor, explicación)])"""
    wb = Workbook()
    ws = wb.active
    ws.title = primera[0]
    for fila in primera[1]:
        ws.append(fila)
        ws.cell(ws.max_row, 1).font = Font(bold=True)
    for c, ancho in zip("ABC", (28, 40, 70)):
        ws.column_dimensions[c].width = ancho
    for titulo, (explica, cols) in hojas.items():
        _hoja(wb, titulo, explica, cols, (datos or {}).get(titulo, []))
    wb.save(ruta)


def ajustes(colchon=None, retraso=None):
    return ("Ajustes", [("Colchón mínimo", colchon, "Lo que no quieres bajar nunca, en euros"),
                        ("Días de retraso", retraso, "Lo que suelen tardar de más tus clientes. Vacío = 0")])


INI, FIN = date(2026, 8, 1), date(2026, 11, 30)


def iban(entidad, oficina, cuenta):
    def dc(t):
        r = 11 - sum(int(a) * b for a, b in zip(t, (1, 2, 4, 8, 5, 10, 9, 7, 3, 6))) % 11
        return {10: "1", 11: "0"}.get(r, str(r))
    bban = entidad + oficina + dc("00" + entidad + oficina) + dc(cuenta) + cuenta
    return f"ES{98 - int(bban + '142800') % 97:02d}{bban}"

# Las entidades 9998 y 9999 no existen
NORTE, POLIZA, LEVANTE = iban("9999", "0001", "0000054321"), iban("9999", "0001", "0000098765"), iban("9998", "0002", "0000044444")
APERTURA = {NORTE: D("38420.15"), POLIZA: D(0), LEVANTE: D("16210.40")}
PRESTAMO = Prestamo("Banco Norte", "Máquina de corte", "Préstamo", D("62340.00"), fecha_pendiente=date(2026, 11, 5), interes=D("4.20"), cuota=D("1985.00"), dia=5,
                    vencimiento=date(2029, 9, 5), inicial=D(95000), texto="PRESTAMO 5520", garantia="Personal", fijo="Fijo")


def movimientos():
    r = random.Random(7)
    m = {NORTE: [], POLIZA: [], LEVANTE: []}

    def az(a, b):
        return D(r.randrange(a * 100, b * 100)) / 100
    d = INI
    while d <= FIN:
        if d.weekday() == 2:
            m[NORTE].append((d, f"TRANSFERENCIA DE {r.choice(('REFORMAS INVENTADAS', 'ESTUDIO FICTICIO', 'TIENDAS MUESTRA'))}", az(10400, 15300)))
        if d.weekday() == 3:
            m[NORTE].append((d, f"PAGO {r.choice(('MADERAS FICTICIAS', 'HERRAJES DE PRUEBA', 'TABLEROS MUESTRA'))}", -az(7600, 10200)))
        if d.weekday() == 4:
            m[LEVANTE].append((d, "INGRESO TIENDA", az(1900, 2900)))
        d += timedelta(1)
    for mes in range(8, 12):
        fin = date(2026, mes, {8: 31, 9: 30, 10: 30, 11: 30}[mes])
        m[NORTE] += [(date(2026, mes, 3), "RECIBO ALQUILER NAVE", D("-3630.00")), (fin, "NOMINAS", -az(21900, 22500)), (fin, "SEGUROS SOCIALES TGSS", -az(9300, 9600)),
                     (date(2026, mes, PRESTAMO.dia), f"RECIBO {PRESTAMO.texto}", -cargo_banco(PRESTAMO, PRESTAMO.cuota))]
        m[LEVANTE] += [(date(2026, mes, 12), "RECIBO LUZ ELECTRICA INVENTADA", -az(1150, 1290)), (date(2026, mes, 20), "RENTING FURGONETAS EJEMPLO", D("-1240.00"))]
    m[NORTE].append((date(2026, 11, 26), "TRANSFERENCIA DE REFORMAS INVENTADAS FRA 2026-118", D("7865.00")))
    m[NORTE].append((date(2026, 10, 20), "IMPUESTOS AEAT", D("-18420.60")))
    for f, x in ((date(2026, 9, 29), 20000), (date(2026, 10, 19), 18000), (date(2026, 11, 27), 4000)):
        m[POLIZA].append((f, "TRASPASO A CUENTA" if x > 0 else "TRASPASO DESDE CUENTA", D(-x)))
        m[NORTE].append((f, "TRASPASO DESDE POLIZA" if x > 0 else "TRASPASO A POLIZA", D(x)))
    for v in m.values():
        v.sort(key=lambda x: x[0])
    return m


def norma43(cuentas):
    """Fichero Norma 43 con varias cuentas: [(iban, apertura, movimientos)]."""
    def cts(x, n):
        return str(int(abs(x) * 100)).zfill(n)

    def signo(x):
        return "1" if x < 0 else "2"
    t = []
    for ib, apertura, movs in cuentas:
        n18 = ib[4:12] + ib[14:]
        saldo = apertura
        t.append(("11" + n18 + f"{INI:%y%m%d}{FIN:%y%m%d}" + signo(apertura) + cts(apertura, 14) + "9783" + "EMPRESA INVENTADA".ljust(26)).ljust(80))
        for f, c, x in movs:
            saldo += x
            comun = "17" if "COMISION" in c or "INTERESES" in c else "04"
            t.append(("22" + "    " + ib[8:12] + f"{f:%y%m%d}{f:%y%m%d}" + comun + "000" + signo(x) + cts(x, 14) + "0" * 10 + "0" * 12).ljust(80))
            t.append(("2301" + c[:38].ljust(38)).ljust(80))
        neg, pos = [x for *_, x in movs if x < 0], [x for *_, x in movs if x > 0]
        t.append(("33" + n18 + f"{len(neg):05d}" + cts(sum(neg), 14) + f"{len(pos):05d}" + cts(sum(pos), 14) + signo(saldo) + cts(saldo, 14) + "978").ljust(80))
    t.append(("88" + "9" * 18 + f"{len(t):06d}").ljust(80))
    return "\r\n".join(t) + "\r\n"


def generar(destino):
    destino = Path(destino)
    ext = destino / "extractos"
    ext.mkdir(parents=True, exist_ok=True)
    m = movimientos()
    saldo, filas = APERTURA[LEVANTE], []
    for f, c, x in m[LEVANTE]:
        saldo += x
        filas.append([f"{f:%d/%m/%Y}", f"{f:%d/%m/%Y}", c, euros(x), euros(saldo)])
    with open(ext / "levante.csv", "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh, delimiter=";")
        w.writerows([["Cuenta", LEVANTE], [], ["Fecha operación", "Fecha valor", "Concepto", "Importe", "Saldo"]] + filas[::-1])
    (ext / "norte.n43").write_bytes(norma43([(ib, APERTURA[ib], m[ib]) for ib in (NORTE, POLIZA)]).encode("cp1252"))
    p = PRESTAMO
    libro(destino / "financiacion.xlsx", FINANCIACION, ("Empresa", [("Nombre de la empresa", "Carpintería Ejemplo (empresa inventada)")]), {
        "Cuentas": [("Banco Norte", "Cuenta principal", NORTE), ("Banco Levante", "Cuenta de la tienda", LEVANTE)],
        "Pólizas": [("Banco Norte", "Póliza", POLIZA, None, 60000, 5.25, date(2027, 2, 15), "Aval de los socios", None, None, None, "Variable")],
        "Préstamos": [(p.banco, p.nombre, p.tipo, float(p.inicial), float(p.pendiente), p.fecha_pendiente, float(p.interes), float(p.cuota), p.dia, p.vencimiento, "Mensual", None, None, p.texto, p.garantia, p.fijo)]})
    f = date
    libro(destino / "previsiones.xlsx", PREVISIONES, ajustes(15000, 5), {
        "Por cobrar": [
            ("Reformas Inventadas", "2026-118", 7865.00, f(2026, 11, 25)), ("Reformas Inventadas", "2026-124", 14520.00, f(2026, 12, 10)),
            ("Hotel de Muestra", "2026-109", 21780.00, f(2026, 11, 10), 10), ("Hotel de Muestra", "2026-127", 26620.00, f(2027, 1, 20), 20),
            ("Estudio Ficticio", "2026-121", 9680.00, f(2026, 12, 4), 0), ("Tiendas Muestra", "2026-125", 18150.00, f(2026, 12, 18)),
            ("Estudio Ficticio", "2026-129", 12100.00, f(2027, 1, 8), 0), ("Tiendas Muestra", "2026-131", 15730.00, f(2027, 1, 29)), ("Bar Imaginario", "2026-072", 2420.00, f(2026, 7, 15))],
        "Por pagar": [
            ("Maderas Ficticias", "M-4410", 11930.00, f(2026, 12, 9)), ("Herrajes de Prueba", "883", 5445.00, f(2026, 12, 15), "sí"), ("Tableros Muestra", "T-207", 9922.00, f(2026, 12, 28)),
            ("Maderas Ficticias", "M-4467", 12705.00, f(2027, 1, 15), "sí"), ("Herrajes de Prueba", "912", 4840.00, f(2027, 1, 25), "sí"), ("Tableros Muestra", "T-219", 8712.00, f(2027, 1, 28))],
        "Cada mes": [
            ("Nóminas", "Nóminas", "pago", 22200, 31, None, None, None, "NOMINAS"), ("Seguros sociales", "Seguros sociales", "pago", 9450, 31, None, None, None, "SEGUROS SOCIALES"),
            ("Alquiler de la nave", "Local", "pago", 3630, 3, None, None, None, "ALQUILER NAVE"), ("Luz", "Suministros", "pago", 1220, 12, None, None, None, "LUZ ELECTRICA"),
            ("Ventas de la tienda", "Tienda", "cobro", 9600, 25), ("Seguro de la nave", "Seguros", "pago", 1890, 10, "Anual", f(2027, 2, 10))],
        "Sueltos": [
            ("Paga extra de Navidad", "Nóminas", "pago", 17800, f(2026, 12, 18)), ("Retenciones, 4.º trimestre", "Impuestos", "pago", 6900, f(2027, 1, 20)),
            ("IVA, 4.º trimestre", "Impuestos", "pago", 15400, f(2027, 2, 1)),
            ("Trabajos presupuestados, diciembre", "Ventas previstas", "cobro", 9000, f(2027, 1, 5), "previsto"), ("Trabajos presupuestados, enero", "Ventas previstas", "cobro", 38000, f(2027, 2, 10), "previsto"),
            ("Trabajos presupuestados, febrero", "Ventas previstas", "cobro", 34000, f(2027, 2, 24), "previsto"), ("Material para esos trabajos", "Proveedores", "pago", 13500, f(2027, 2, 15), "previsto")]})


if __name__ == "__main__":
    libro(RAIZ / "plantillas/financiacion.xlsx", FINANCIACION, ("Empresa", [("Nombre de la empresa", None)]))
    libro(RAIZ / "plantillas/previsiones.xlsx", PREVISIONES, ajustes())
    generar(RAIZ / "ejemplos/empresa-inventada")
