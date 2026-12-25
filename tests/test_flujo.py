import re
from datetime import date, timedelta
from decimal import Decimal as D

import openpyxl
import pytest

import generar_ejemplo as g
import main
from avisos import revisar
from comun import siguiente_habil
from leer_extractos import Historia, Movimiento
from leer_financiacion import Cuenta, Financiacion, Poliza, Prestamo
from leer_previsiones import Factura, Fijo, Previsiones, Suelto
from prever import prever

HOY = date(2026, 11, 30)


def historia(saldo, movs=()):
    return Historia([Movimiento(f, c, D(x), D(saldo)) for f, c, x in movs], date(2026, 7, 1), HOY, D(saldo))


def caso(saldo=1000, pre=None, limite=None, dispuesto=0, vence=date(2028, 1, 1), movs=(), prestamos=()):
    fin = Financiacion("Prueba", [Cuenta("B", "C", historia=historia(saldo, movs))], prestamos=list(prestamos))
    if limite:
        fin.polizas.append(Poliza("B", "P", limite=D(limite), interes=D(6), vencimiento=vence, historia=historia(-dispuesto)))
    avisos = []
    pre = pre or Previsiones()
    p = prever(fin, pre, HOY, avisos)
    revisar(p, fin, pre, avisos)
    return p, avisos


def tipos(avisos):
    return [a.tipo for a in avisos]


def test_sin_nada_el_saldo_no_cambia():
    p, _ = caso()
    assert len(p.dias) == 90 and {d.saldo for d in p.dias} == {D(1000)} and not p.falta


def test_los_90_dias_empiezan_manana():
    p, _ = caso()
    assert p.dias[0].fecha == date(2026, 12, 1) and p.dias[-1].fecha == date(2027, 2, 28)


def test_estados_y_lo_que_falta():
    pre = Previsiones(colchon=D(500), sueltos=[Suelto("a", "G", D(-600), date(2026, 12, 2)), Suelto("b", "G", D(-600), date(2026, 12, 3)), Suelto("c", "G", D(-400), date(2026, 12, 4))])
    p, avisos = caso(1000, pre, limite=300)
    assert [d.estado for d in p.dias[:4]] == ["Bien", "Justo", "Con póliza", "No llega"]
    assert p.falta == D(300) and "NO_LLEGA" in tipos(avisos)


def test_cobro_con_retraso_y_en_dia_habil():
    pre = Previsiones(retraso=5, cobrar=[Factura("X", "1", D(100), date(2026, 12, 7)), Factura("Y", "2", D(50), date(2026, 12, 9), retraso=0)])
    p, _ = caso(pre=pre)
    assert [(m.fecha, m.importe) for m in p.movs] == [(date(2026, 12, 9), D(50)), (date(2026, 12, 14), D(100))]


def test_festivos():
    assert siguiente_habil(date(2026, 12, 25)) == date(2026, 12, 28)
    assert siguiente_habil(date(2027, 1, 30)) == date(2027, 2, 1)


def test_factura_ya_cobrada_no_se_cuenta_dos_veces():
    pre = Previsiones(cobrar=[Factura("Reformas Sol", "A-118", D(100), date(2026, 11, 20))])
    p, avisos = caso(pre=pre, movs=[(date(2026, 11, 25), "TRANSF REFORMAS SOL", 100)])
    assert not p.movs and "YA_COBRADA" in tipos(avisos)


def test_mismo_importe_sin_nombre_se_cuenta_y_avisa():
    pre = Previsiones(pagar=[Factura("Maderas", "7", D(100), date(2026, 12, 20))])
    p, avisos = caso(pre=pre, movs=[(date(2026, 11, 25), "TRANSFERENCIA", -100)])
    assert p.movs[0].importe == -100 and "QUIZA_PAGADA" in tipos(avisos)


def test_un_movimiento_no_paga_dos_facturas():
    pre = Previsiones(cobrar=[Factura("Reformas Sol", n, D(100), date(2026, 12, 20)) for n in ("1", "2")])
    p, _ = caso(pre=pre, movs=[(date(2026, 11, 25), "REFORMAS SOL", 100)])
    assert len(p.movs) == 1


def test_cobros_vencidos():
    pre = Previsiones(cobrar=[Factura("A", "1", D(10), date(2026, 11, 1)), Factura("B", "2", D(20), date(2026, 7, 1)), Factura("C", "3", D(30), date(2026, 12, 9), dudosa=True),
                              Factura("D", "4", D(40), date(2026, 12, 9), anticipada=True)])
    p, avisos = caso(pre=pre)
    assert [(m.importe, m.fecha) for m in p.movs] == [(D(10), date(2026, 12, 30))] and tipos(avisos).count("SIN_CONTAR") == 3


def test_pago_vencido_se_paga_manana():
    p, avisos = caso(pre=Previsiones(pagar=[Factura("A", "1", D(10), date(2026, 11, 1))]))
    assert p.movs[0].fecha == date(2026, 12, 1) and "PAGO_VENCIDO" in tipos(avisos)


def test_cada_mes_y_fin_de_mes():
    p, _ = caso(pre=Previsiones(fijos=[Fijo("Nóminas", "N", D(-10), 31)]))
    assert [m.fecha for m in p.movs] == [date(2026, 12, 31), date(2027, 1, 31), date(2027, 2, 28)]


def test_trimestral_y_hasta():
    p, _ = caso(pre=Previsiones(fijos=[Fijo("T", "N", D(-10), 15, 3, date(2026, 7, 15)), Fijo("H", "N", D(-1), 5, hasta=date(2026, 12, 31))]))
    assert [(m.fecha, m.concepto) for m in p.movs] == [(date(2026, 12, 5), "H"), (date(2027, 1, 15), "T")]


def test_prestamo_e_intereses_de_la_poliza():
    x = Prestamo("B", "M", "Préstamo", D(1000), date(2026, 11, 5), D(0), D(100), 5, date(2027, 9, 5))
    p, _ = caso(limite=5000, dispuesto=1200, prestamos=[x])
    assert [m.importe for m in p.movs if m.grupo == "Préstamos"] == [D(-100)] * 3
    assert [(m.fecha, m.importe) for m in p.movs if m.grupo == "Intereses"] == [(date(2026, 12, 31), D("-18.00"))]


def test_poliza_que_no_se_renueva():
    p, avisos = caso(100, limite=500, dispuesto=300, vence=date(2027, 1, 15))
    nombre, d, dias = p.escenarios[-1]
    assert "no te renueva" in nombre and d.margen == D("95.50") - 300 and dias == 45 and "POLIZA_VENCE" in tipos(avisos)


def test_poliza_vencida_no_cuenta():
    p, avisos = caso(100, limite=500, vence=date(2026, 11, 1))
    assert p.libre == 0 and "POLIZA_VENCIDA" in tipos(avisos)


def test_adelantar_un_cobro_arregla_el_peor_dia():
    pre = Previsiones(cobrar=[Factura("X", "1", D(500), date(2027, 1, 20))], sueltos=[Suelto("p", "G", D(-1200), date(2027, 1, 11))])
    p, _ = caso(pre=pre)
    que, m, d = p.acciones[0]
    assert p.falta == 200 and m.tercero == "X" and d.margen == 300


def test_gasto_de_cada_mes_olvidado():
    movs = [(date(2026, m, 20), "RENTING COCHES", -400) for m in (9, 10, 11)]
    assert "FALTA_GASTO" in tipos(caso(movs=movs)[1])
    assert "FALTA_GASTO" not in tipos(caso(movs=movs, pre=Previsiones(fijos=[Fijo("Renting", "C", D(-400), 20)]))[1])
    assert "GASTO_DISTINTO" in tipos(caso(movs=movs, pre=Previsiones(fijos=[Fijo("Renting", "C", D(-300), 20)]))[1])


def test_impuestos_sin_apuntar():
    textos = [a.texto for a in caso()[1] if a.tipo == "FALTA_IMPUESTO"]
    assert any("1 feb 2027" in t for t in textos) and any("20 ene 2027" in t for t in textos)
    pre = Previsiones(sueltos=[Suelto("IVA", "Impuestos", D(-1), date(2027, 2, 1)), Suelto("Modelo 111", "Impuestos", D(-1), date(2027, 1, 20))])
    assert "FALTA_IMPUESTO" not in tipos(caso(pre=pre)[1])


@pytest.fixture(scope="module")
def ejemplo(tmp_path_factory):
    d = tmp_path_factory.mktemp("e")
    g.generar(d)
    return main.ejecutar(d)


def test_ejemplo(ejemplo):
    p, avisos, _ = ejemplo
    assert p.peor.fecha == date(2027, 2, 1) and p.falta == D("17087.94") and len(p.rojos) == 9
    assert p.dias[-1].saldo == p.saldo + sum(m.importe for m in p.movs)
    assert sum(s[2] - s[3] for s in p.semanas) == sum(m.importe for m in p.movs)
    assert {"YA_COBRADA", "COBRO_VENCIDO", "FALTA_GASTO"} <= set(tipos(avisos)) and not {"FALTA_IMPUESTO", "SIN_EXTRACTO", "GASTO_DISTINTO"} & set(tipos(avisos))


def test_archivos_del_ejemplo(ejemplo):
    p, _, salida = ejemplo
    html = (salida / "flujo_de_caja_2026-11-30.html").read_text("utf-8")
    assert "te faltan 17.088 €" in html and not re.search(r"<script[^>]+src|<link", html)
    libro = openpyxl.load_workbook(salida / "flujo_de_caja_2026-11-30.xlsx", data_only=True)
    assert libro.sheetnames == ["Dashboard", "Previsión", "Semanas", "Días", "Avisos", "Instrucciones", "Más plantillas"]
    assert libro["Dashboard"]["F6"].value == pytest.approx(float(p.peor.saldo))
    assert libro["Días"]["E96"].value == pytest.approx(float(p.dias[-1].saldo))


def test_texto_malicioso_no_entra_en_el_panel(tmp_path):
    import excel
    import panel
    pre = Previsiones(cobrar=[Factura("<script>x</script>", "=1+1", D(5), date(2026, 12, 9))])
    p, avisos = caso(pre=pre)
    assert "<script>x" not in panel.generar(p, avisos)
    excel.generar(p, avisos, tmp_path / "x.xlsx")


def test_empresa_sin_poliza_ni_avisos_tambien_sale(tmp_path):
    import excel
    import panel
    for saldo in (1000, -50):
        p, _ = caso(saldo)
        assert panel.generar(p, [])
        excel.generar(p, [], tmp_path / "x.xlsx")


def test_fila_mal_escrita_avisa(tmp_path):
    g.generar(tmp_path)
    libro = openpyxl.load_workbook(tmp_path / "previsiones.xlsx")
    libro["Por cobrar"]["C5"] = "mucho"
    libro["Sueltos"]["C4"] = "quizá"
    libro.save(tmp_path / "previsiones.xlsx")
    _, avisos, _ = main.ejecutar(tmp_path)
    assert tipos(avisos).count("FILA_INCOMPLETA") == 2


def test_plantillas_vacias(tmp_path):
    from leer_previsiones import leer
    avisos = []
    pre = leer(g.RAIZ / "plantillas/previsiones.xlsx", avisos)
    assert not avisos and not (pre.cobrar or pre.pagar or pre.fijos or pre.sueltos)
