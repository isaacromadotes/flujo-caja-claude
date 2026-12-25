"""Excel del flujo de caja: Dashboard, Previsión, Semanas, Días, Avisos, Instrucciones y Más plantillas.

El saldo de cada día es una fórmula sobre la hoja Previsión: si cambias una fecha o un importe, se recalcula todo.
Se guarda también el valor de cada fórmula, para que se vea en el móvil o en la vista previa.
"""
from datetime import date, datetime

import xlsxwriter
from xlsxwriter.utility import xl_col_to_name as letra

from comun import PLANTILLAS, POOL, TIENDA, euros, fecha_es
from panel import semana, veredicto
from prever import HORIZONTE, estado

AZUL, VERDE, ROJO, AMBAR, MORADO, OCRE = "#00B0F0", "#00AA48", "#C00000", "#FFB300", "#7B68EE", "#B26B00"
SERIE = [AZUL, AMBAR, ROJO, VERDE, MORADO, "#5E6270"]
TINTA, SUAVE, LINEA, CEBRA = "#1A1A2E", "#666666", "#D9D9D9", "#F8F8F8"
BANDA, TITULO, CABECERA, NOTA, TOTAL = "#A9DFBF", "#0B5345", "#16A085", "#FEF9E7", "#E8F8F5"
EDITA = "#FFFDE7"  # celdas que se pueden cambiar
EUR, EURC, FECHA = '#,##0 "€"', '#,##0.00 "€"', "dd/mm/yyyy"
RAYA = EUR + ';-#,##0 "€";"–"'
NIVEL = {"critico": "Urgente", "atencion": "Para mirar", "info": "Para saber"}
COLOR = {"No llega": (ROJO, "#FFE1E1"), "Con póliza": ("#8A5300", "#FFF3D6"), "Justo": (OCRE, "#FFFFFF"), "Bien": ("#00803A", "#FFFFFF")}
LIBRES = 200  # filas vacías de Previsión que también entran en las fórmulas


class Libro:
    def __init__(self, ruta, titulo):
        self.wb = xlsxwriter.Workbook(str(ruta))
        self.wb.set_properties({"title": titulo, "author": "Flujo de Caja con Claude"})
        self.wb.set_calc_mode("auto")
        self._f = {}

    def f(self, **k):
        base = {"font_name": "Arial", "font_size": 10, "font_color": TINTA, "valign": "vcenter"} | k
        clave = tuple(sorted(base.items()))
        if clave not in self._f:
            self._f[clave] = self.wb.add_format(base)
        return self._f[clave]

    def hoja(self, nombre, titulo, nota, ncol, color=BANDA):
        """Hoja de datos: título sobre banda verde y nota debajo. La cabecera de la tabla va en la fila 5."""
        ws = self.wb.add_worksheet(nombre)
        ws.hide_gridlines(2)
        ws.set_tab_color(color)
        ws.set_column(0, 0, 2)
        for i, alto in enumerate((8, 28, 20, 18)):
            ws.set_row(i, alto)
        for c in range(1, ncol + 1):
            ws.write_blank(1, c, None, self.f(bg_color=BANDA))
            ws.write_blank(2, c, None, self.f(bg_color=NOTA))
        ws.write_string(1, 1, titulo, self.f(bg_color=BANDA, font_color=TITULO, font_size=14, bold=True))
        ws.write_string(2, 1, nota, self.f(bg_color=NOTA, font_color="#2C3E50"))
        ws.freeze_panes(5, 0)
        ws.set_landscape()
        ws.set_paper(9)
        ws.fit_to_pages(1, 0)
        ws.repeat_rows(4)
        return ws

    def cabecera(self, ws, fila, cols):
        """cols: [(texto, ancho, es_numero)]"""
        ws.set_row(fila, 30)
        for i, (t, ancho, _) in enumerate(cols, 1):
            ws.set_column(i, i, ancho)
            ws.write(fila, i, t.upper(), self.f(bold=True, font_color="#FFFFFF", bg_color=CABECERA, align="center", text_wrap=True, border=1, border_color="#FFFFFF"))


def _dt(d):
    return datetime(d.year, d.month, d.day)


def _pon(ws, f, c, v, fmt):
    if v is None or v == "":
        ws.write_blank(f, c, None, fmt)
    elif isinstance(v, date):
        ws.write_datetime(f, c, _dt(v), fmt)
    elif isinstance(v, str):
        ws.write_string(f, c, v, fmt)  # nunca como fórmula
    else:
        ws.write_number(f, c, v, fmt)


def _serie(d):
    return (_dt(d) - datetime(1899, 12, 30)).days


def _hoja_avisos(L, avisos):
    ws = L.hoja("Avisos", "⚠️  AVISOS", f"{len(avisos)} avisos", 4, ROJO)
    L.cabecera(ws, 4, [("Nivel", 13, 0), ("Aviso", 34, 0), ("Dónde", 34, 0), ("Detalle", 95, 0)])
    for n, a in enumerate(avisos, 5):
        ws.set_row(n, 34)
        k = dict(border=1, border_color=LINEA, text_wrap=True)
        ws.write_string(n, 1, NIVEL[a.nivel], L.f(**k, bold=True, font_color={"critico": ROJO, "atencion": OCRE, "info": SUAVE}[a.nivel]))
        ws.write_string(n, 2, a.titulo, L.f(**k, bold=True))
        ws.write_string(n, 3, a.doc, L.f(**k))
        ws.write_string(n, 4, a.texto, L.f(**k))


def _estados(L, ws, rango, celda):
    """Colores que cambian si se recalcula."""
    for e, (color, fondo) in COLOR.items():
        ws.conditional_format(rango, {"type": "formula", "criteria": f'={celda}="{e}"', "format": L.wb.add_format({"font_color": color, "bg_color": fondo})})


def _prevision(L, p):
    cols = [("Fecha", 13, 0), ("Grupo", 19, 0), ("Concepto", 38, 0), ("Quién", 26, 0), ("Importe", 15, 1), ("Seguro o previsto", 13, 0), ("Vence", 13, 0), ("Se puede aplazar", 12, 0)]
    ws = L.hoja("Previsión", "LO QUE ENTRA Y LO QUE SALE", "Cambia una fecha o un importe (en amarillo) y se recalcula todo. Lo que sale va en negativo. Puedes añadir filas al final", len(cols))
    L.cabecera(ws, 4, cols)
    for n, m in enumerate(p.movs, 5):
        k = dict(border=1, border_color=LINEA)
        for i, v in enumerate((m.fecha, m.grupo, m.concepto, m.tercero, float(m.importe), "Previsto" if m.previsto else "Seguro", m.vencimiento, "Sí" if m.aplazable else ""), 1):
            extra = {1: dict(num_format=FECHA, bg_color=EDITA, align="left"), 5: dict(num_format=EURC, bg_color=EDITA, align="right", font_color="#00803A" if m.importe > 0 else ROJO),
                     6: dict(align="center"), 7: dict(num_format=FECHA, align="center"), 8: dict(align="center")}.get(i, {})
            _pon(ws, n, i, v, L.f(**(k | extra)))
    ws.autofilter(4, 1, max(5, 4 + len(p.movs)), len(cols))
    fin = 5 + len(p.movs) + LIBRES
    return {"fecha": f"Previsión!$B$6:$B${fin}", "grupo": f"Previsión!$C$6:$C${fin}", "importe": f"Previsión!$F$6:$F${fin}"}


def _dias(L, p, P):
    cols = [("Fecha", 13, 0), ("Entra", 14, 1), ("Sale", 14, 1), ("En cuentas", 15, 1), ("Libre en pólizas", 15, 1), ("En total", 15, 1), ("Estado", 14, 0)]
    ws = L.hoja("Días", "DÍA A DÍA", "El dinero que habrá en tus cuentas al acabar cada día", 10)
    L.cabecera(ws, 4, cols)
    ws.set_column(8, 8, 3)
    ws.set_column(9, 9, 20)
    ws.set_column(10, 10, 15)
    ws.write(4, 9, "TU COLCHÓN", L.f(bold=True, font_color="#FFFFFF", bg_color=CABECERA, align="center"))
    ws.write_number(4, 10, float(p.colchon), L.f(bg_color=EDITA, num_format=EUR, align="right", border=1, border_color=LINEA, bold=True))
    k = dict(border=1, border_color=LINEA)
    d, e, et = L.f(**k, num_format=FECHA, align="left"), L.f(**k, num_format=RAYA, align="right"), L.f(**k, num_format=RAYA, align="right", bold=True)
    eb, dd = L.f(**k, num_format=RAYA, align="right", bg_color=EDITA), L.f(**k, num_format=FECHA, align="left", bold=True)
    ws.write_datetime(5, 1, _dt(p.fecha), dd)
    ws.write_blank(5, 2, None, e)
    ws.write_blank(5, 3, None, e)
    filas = [(None, p.saldo, p.libre, estado(p.saldo, p.libre, p.colchon))] + [(x, x.saldo, x.limite, x.estado) for x in p.dias]
    for n, (x, saldo, libre, est) in enumerate(filas, 5):
        f = n + 1
        if x:
            ws.write_formula(n, 1, f"=B{n}+1", d, _serie(x.fecha))
            ws.write_formula(n, 2, f'=SUMIFS({P["importe"]},{P["fecha"]},B{f},{P["importe"]},">0")', e, float(x.entra))
            ws.write_formula(n, 3, f'=-SUMIFS({P["importe"]},{P["fecha"]},B{f},{P["importe"]},"<0")', e, float(x.sale))
            ws.write_formula(n, 4, f"=ROUND(E{n}+C{f}-D{f},2)", et, float(saldo))
            ws.write_formula(n, 5, f"=F{n}", e, float(libre))
        else:
            ws.write_number(n, 4, float(saldo), L.f(**k, num_format=RAYA, align="right", bold=True, bg_color=EDITA))
            ws.write_number(n, 5, float(libre), eb)
        ws.write_formula(n, 6, f"=E{f}+F{f}", e, float(saldo + libre))
        color, fondo = COLOR[est]
        ws.write_formula(n, 7, f'=IF(G{f}<0,"No llega",IF(E{f}<0,"Con póliza",IF(E{f}<$K$5,"Justo","Bien")))', L.f(**k, align="center", bold=True, font_color=color, bg_color=fondo), est)
    fin = 6 + HORIZONTE
    _estados(L, ws, f"H6:H{fin}", "$H6")
    return {c: f"Días!${c}$7:${c}${fin}" for c in "BCDEFGH"}


def _semanas(L, p, D):
    cols = [("Del", 13, 0), ("Al", 13, 0), ("Entra", 14, 1), ("Sale", 14, 1), ("Diferencia", 14, 1), ("Al final", 15, 1), ("Mínimo", 15, 1), ("Estado", 14, 0)]
    ws = L.hoja("Semanas", "SEMANA A SEMANA", "El mínimo es el día más bajo de esa semana, en cuentas", len(cols))
    L.cabecera(ws, 4, cols)
    for n, (a, b, en, sa, fin, bajo, est) in enumerate(p.semanas, 5):
        f, i = n + 1, 7 + (n - 5) * 7
        z = min(i + 6, 6 + HORIZONTE)
        k = dict(border=1, border_color=LINEA)
        e = L.f(**k, num_format=RAYA, align="right")
        fe = L.f(**k, num_format=FECHA, align="left")
        ws.set_row(n, 20)
        ws.write_formula(n, 1, f"=Días!B{i}", fe, _serie(a))
        ws.write_formula(n, 2, f"=Días!B{z}", fe, _serie(b))
        ws.write_formula(n, 3, f"=SUM(Días!C{i}:C{z})", e, float(en))
        ws.write_formula(n, 4, f"=SUM(Días!D{i}:D{z})", e, float(sa))
        ws.write_formula(n, 5, f"=D{f}-E{f}", e, float(en - sa))
        ws.write_formula(n, 6, f"=Días!E{z}", e, float(fin))
        ws.write_formula(n, 7, f"=MIN(Días!E{i}:E{z})", L.f(**k, num_format=RAYA, align="right", bold=True), float(bajo))
        r = f"Días!H{i}:H{z}"
        ws.write_formula(n, 8, f'=IF(COUNTIF({r},"No llega")>0,"No llega",IF(COUNTIF({r},"Con póliza")>0,"Con póliza",IF(COUNTIF({r},"Justo")>0,"Justo","Bien")))',
                         L.f(**k, align="center", bold=True, font_color=COLOR[est][0], bg_color=COLOR[est][1]), est)
    t = 5 + len(p.semanas)
    ws.set_row(t, 23)
    k = dict(bold=True, bg_color=TOTAL)
    for i in range(1, 9):
        ws.write_blank(t, i, None, L.f(**k))
    ws.write(t, 1, "Total", L.f(**k))
    en, sa = sum(x.entra for x in p.dias), sum(x.sale for x in p.dias)
    for i, v in ((3, en), (4, sa), (5, en - sa)):
        ws.write_formula(t, i, f"=SUM({letra(i)}6:{letra(i)}{t})", L.f(**k, num_format=RAYA, align="right"), float(v))
    _estados(L, ws, f"I6:I{t}", "$I6")
    return 6, t


def _hoja_instrucciones(L):
    ws = L.wb.add_worksheet("Instrucciones")
    ws.hide_gridlines(2)
    ws.set_tab_color("#2874A6")
    ws.set_column(0, 0, 3)
    ws.set_column(1, 1, 95)
    ws.set_row(1, 30)
    ws.write(1, 1, "📖  GUÍA DE USO", L.f(font_size=16, bold=True, font_color=TITULO))
    f = 3
    for titulo, lineas in (
            ("QUÉ HAY EN CADA HOJA", ("Dashboard: lo importante, de un vistazo", "Previsión: cada cobro y cada pago, uno por fila", "Semanas: lo que entra, lo que sale y lo que queda", "Días: el dinero de cada día", "Avisos: qué mirar")),
            ("PARA PROBAR CAMBIOS", ("1. Ve a la hoja Previsión", "2. Cambia una fecha o un importe, en amarillo", "3. Mira el Dashboard: las tarjetas y las semanas se recalculan", "«Qué puedes mover», «¿Y si…?» y los avisos no cambian: los calcula Claude")),
            ("CÓMO SE ACTUALIZA", ("1. Guarda los extractos nuevos en la carpeta extractos", "2. Pon al día previsiones.xlsx: quita lo cobrado y lo pagado, y añade lo nuevo", "3. Pide a Claude el flujo de caja otra vez")),
            ("ESTADOS", ("Bien: por encima de tu colchón", "Justo: por debajo de tu colchón", "Con póliza: las cuentas no llegan y usas la póliza", "No llega: ni con la póliza")),
            ("HECHO POR", ("Flujo de Caja con Claude, de Isaac Romà · isaacroma.com",))):
        ws.set_row(f, 22)
        ws.write(f, 1, "  " + titulo, L.f(font_size=11, bold=True, font_color="#FFFFFF", bg_color="#2874A6"))
        for i, t in enumerate(lineas, 1):
            ws.set_row(f + i, 18)
            ws.write_string(f + i, 1, t, L.f(font_color="#2C3E50", indent=1, left=1, right=1, bottom=int(i == len(lineas)), left_color=LINEA, right_color=LINEA, bottom_color=LINEA))
        f += len(lineas) + 2
    ws.set_paper(9)
    ws.fit_to_pages(1, 1)


def _hoja_plantillas(L):
    ws = L.hoja("Más plantillas", "MÁS HERRAMIENTAS PARA TU EMPRESA", "El pool bancario es gratis. Las plantillas son de planillasexcel.es, la tienda de Isaac Romà: de pago, y no hacen falta para usar este Excel", 3, AZUL)
    L.cabecera(ws, 4, [("Herramienta", 36, 0), ("Para qué sirve", 90, 0), ("Enlace", 18, 0)])
    for f, (nombre, que, url) in enumerate((POOL, *PLANTILLAS, ("Toda la tienda", "Todas las plantillas de planillasexcel.es", TIENDA)), 5):
        k = dict(border=1, border_color=LINEA, bg_color="#F0F9FF" if f == 5 else CEBRA if f % 2 == 0 else "#FFFFFF")
        ws.set_row(f, 30)
        ws.write_string(f, 1, nombre, L.f(**k, bold=True, indent=1))
        ws.write_string(f, 2, que, L.f(**k, text_wrap=True, indent=1))
        ws.write_url(f, 3, url, L.f(**k, font_color="#0077AD", underline=1, bold=True, align="center"), "Ver")


# --- Dashboard ---
# Dos bloques de siete columnas. Los gráficos van al final, porque algunos visores los enseñan aparte y dejarían el sitio en blanco.
IZQ, DER, ANCHOS = 1, 9, (100, 88, 28, 10, 44, 80, 86)
ANCHO, ALTO, MAXIMO = sum(ANCHOS), 22, 8


def _une(ws, f, a, b, fmt, v="", formula=None):
    if b > a:
        ws.merge_range(f, a, f, b, "", fmt)
    if formula:
        ws.write_formula(f, a, formula, fmt, v)
    else:
        _pon(ws, f, a, v, fmt)


def _marco(L, ws, f, a, b, color, v, formula=None, **k):
    """Celdas unidas con borde solo por fuera: si lo lleva cada celda, algunos visores pintan rayas por dentro."""
    ws.merge_range(f, a, f, b, "", L.f(**k))
    for c in range(a + 1, b + 1):
        ws.write_blank(f, c, None, L.f(**k, **(dict(right=2, right_color=color) if c == b else {})))
    fmt = L.f(**k, left=2, left_color=color)
    if formula:
        ws.write_formula(f, a, formula, fmt, v)
    else:
        _pon(ws, f, a, v, fmt)


def _seccion(L, ws, f, a, b, titulo, color):
    _une(ws, f, a, b, L.f(bg_color=color, font_color="#FFFFFF", bold=True, font_size=11), "  " + titulo)


def _fila(L, ws, f, tramos, valores, **base):
    """valores: [(valor, fórmula o None, formato extra)]"""
    for (a, b), (v, x, k) in zip(tramos, valores):
        k = {"font_name": "Calibri"} | base | k
        if k.get("align") == "right":
            k["shrink"] = True  # un importe largo se encoge en vez de salir como ####
        _une(ws, f, a, b, L.f(**k, **({} if "indent" in k else {"indent": int(k.get("align") is None)})), v, x)


def _titulos(L, ws, f, tramos, textos, color):
    _fila(L, ws, f, tramos, [(t, None, {}) for t in textos], font_name="Arial", font_size=8, bold=True, font_color="#FFFFFF", bg_color=color, align="center")


def _grafico(L, tipo, titulo, ancho=ANCHO, alto=250, **k):
    g = L.wb.add_chart({"type": tipo, **k})
    g.set_title({"name": titulo, "overlay": False, "name_font": {"name": "Calibri", "size": 12, "bold": True, "color": "#333333"}})
    g.set_size({"width": ancho, "height": alto})
    g.set_chartarea({"border": {"color": LINEA}, "fill": {"color": "#FFFFFF"}})
    g.set_plotarea({"fill": {"none": True}})
    g.set_legend({"none": True})
    return g


LETRA_EJE = {"name": "Calibri", "size": 9, "color": "#595959"}
EJE = {"num_font": LETRA_EJE, "line": {"color": LINEA}, "major_tick_mark": "none"}
VALORES = {"num_font": LETRA_EJE, "line": {"none": True}, "major_tick_mark": "none", "num_format": '#,##0 "€"', "major_gridlines": {"visible": True, "line": {"color": "#E5E5E5", "width": .75}}}
LEYENDA = {"position": "bottom", "font": {"name": "Calibri", "size": 10, "color": "#333333"}}


def _tarjetas(L, ws, p, D):
    m, n, fin = p.peor, len(p.rojos), p.dias[-1]
    color = {"No llega": (ROJO, "#FFF5F5"), "Bien": (VERDE, "#F0FFF4")}.get(m.estado, (AMBAR, "#FFFBF0"))
    ultimo = 6 + HORIZONTE
    minimo = f'MATCH(MIN({D["G"]}),{D["G"]},0)'
    t = [("DINERO HOY", "=Días!E6", float(p.saldo), EUR, AZUL, "#F0F9FF", f"En cuentas. En pólizas, {euros(p.libre, 0)} € más", '="En cuentas. En pólizas, "&FIXED(Días!F6,0)&" € más"'),
         ("EL PEOR DÍA", f'=INDEX({D["E"]},{minimo})', float(m.saldo), EUR, *color, f"{m.fecha:%d/%m/%Y}, en cuentas", f'=TEXT(DAY(INDEX({D["B"]},{minimo})),"00")&"/"&TEXT(MONTH(INDEX({D["B"]},{minimo})),"00")&"/"&YEAR(INDEX({D["B"]},{minimo}))&", en cuentas"'),
         ("DÍAS SIN LLEGAR", f'=COUNTIF({D["H"]},"No llega")', n, "0", *((ROJO, "#FFF5F5") if n else (VERDE, "#F0FFF4")), "Ni con la póliza" if p.libre else "Saldo por debajo de cero", None),
         (f"DENTRO DE {HORIZONTE} DÍAS", f"=Días!E{ultimo}", float(fin.saldo), EUR, MORADO, "#F6F4FF", f"{fin.fecha:%d/%m/%Y}, en cuentas", None)]
    for f, alto in ((4, 24), (5, 44), (6, 22)):
        ws.set_row_pixels(f, alto)
    for (nombre, x, v, nf, c_, tinte, pie, x_pie), c in zip(t, (IZQ, IZQ + 4, DER, DER + 4)):
        _marco(L, ws, 4, c, c + 2, c_, nombre, align="center", bg_color=c_, font_color="#FFFFFF", bold=True, font_size=9)
        _marco(L, ws, 5, c, c + 2, c_, v, x, align="center", font_color=c_, bold=True, font_size=20, num_format=nf, shrink=True)
        _marco(L, ws, 6, c, c + 2, c_, pie, x_pie, align="center", bottom=2, bottom_color=c_, bg_color=tinte, font_color=SUAVE, font_name="Calibri", font_size=9, shrink=True)


def _veredicto(L, ws, p, D, color, fondo):
    """La frase principal, con fórmula: cambia si se toca la Previsión."""
    m = p.peor
    dia = f'TEXT(DAY({{0}}),"00")&"/"&TEXT(MONTH({{0}}),"00")&"/"&YEAR({{0}})'.format(f'INDEX({D["B"]},MATCH(MIN({D["G"]}),{D["G"]},0))')
    x = (f'=IF(MIN({D["G"]})<0,"El "&{dia}&" te faltan "&FIXED(-MIN({D["G"]}),0)&" €",IF(COUNTIF({D["H"]},"Con póliza")>0,"Llegas, pero usando la póliza",'
         f'IF(COUNTIF({D["H"]},"Justo")>0,"Llegas justo: bajas de tu colchón","Llegas bien")))')
    v = (f"El {m.fecha:%d/%m/%Y} te faltan {euros(p.falta, 0)} €" if p.falta else "Llegas, pero usando la póliza" if any(d.estado == "Con póliza" for d in p.dias)
         else "Llegas justo: bajas de tu colchón" if any(d.estado == "Justo" for d in p.dias) else "Llegas bien")
    _une(ws, 8, 1, 15, L.f(bold=True, font_size=12, font_color=color, bg_color=fondo, align="center"), v, x)
    for inicio, c, b in (("El ", ROJO, "#FFE1E1"), ("Llegas bien", "#00803A", "#F0FFF4"), ("Llegas", "#8A5300", "#FFF3D6")):
        ws.conditional_format(8, 1, 8, 15, {"type": "formula", "criteria": f'=LEFT($B$9,{len(inicio)})="{inicio}"', "format": L.wb.add_format({"font_color": c, "bg_color": b}), "stop_if_true": True})


def _bloque_semanas(L, ws, p, S, f):
    _seccion(L, ws, f, IZQ, IZQ + 6, "📅  SEMANA A SEMANA", AZUL)
    tramos = [(1, 1), (2, 2), (3, 5), (6, 6), (7, 7)]
    _titulos(L, ws, f + 1, tramos, ("SEMANA", "ENTRA", "SALE", "MÍNIMO", "ESTADO"), "#0090D0")
    f += 2
    a = f + 1
    for i, (d, b, en, sa, _, bajo, est) in enumerate(p.semanas):
        n, (color, fondo) = S[0] + i, COLOR[est]
        k = dict(align="right", num_format=RAYA)
        _fila(L, ws, f, tramos, [(semana(d, b), None, {"bold": True}), (float(en), f"=Semanas!D{n}", k), (float(sa), f"=Semanas!E{n}", k), (float(bajo), f"=Semanas!H{n}", k | {"bold": True}),
                                 (est, f"=Semanas!I{n}", dict(align="center", bold=True, font_color=color))], bg_color=fondo if fondo != "#FFFFFF" else CEBRA if i % 2 == 0 else "#FFFFFF")
        f += 1
    _estados(L, ws, f"H{a}:H{f}", f"$H{a}")
    return f


def _queda(d):
    return (f"faltan {euros(-d.margen, 0)} €", ROJO) if d.margen < 0 else ("con póliza", OCRE) if d.saldo < 0 else (f"{euros(d.saldo, 0)} €", "#00803A")


def _mover(L, ws, p, f):
    if not p.acciones:
        return f
    _seccion(L, ws, f, DER, DER + 6, "🔧  QUÉ PUEDES MOVER", VERDE)
    tramos = [(9, 9), (10, 13), (14, 14), (15, 15)]
    _titulos(L, ws, f + 1, tramos, ("SI CONSIGUES…", "DE QUIÉN", "IMPORTE", "PEOR DÍA"), "#00803A")
    f += 2
    for i, (que, m, d) in enumerate(p.acciones):
        que = que.replace("Aplazar", "Aplaza") if m.importe < 0 else "Cobra antes"
        q, color = _queda(d)
        _fila(L, ws, f, tramos, [(que, None, {"bold": True, "shrink": True}), (m.tercero or m.concepto, None, {"shrink": True}),
                                 (float(abs(m.importe)), None, dict(align="right", num_format=EUR)), (q, None, dict(align="right", bold=True, font_color=color))], bg_color=CEBRA if i % 2 == 0 else "#FFFFFF")
        f += 1
    if p.juntas:
        q, color = _queda(p.juntas)
        _fila(L, ws, f, tramos, [("Todo a la vez", None, {}), ("", None, {}), (float(sum(abs(m.importe) for _, m, _ in p.acciones)), None, dict(align="right", num_format=EUR)), (q, None, dict(align="right", font_color=color))],
              bold=True, bg_color="#F0FFF4", top=1, bottom=2, top_color=VERDE, bottom_color=VERDE)
        f += 1
    return f + 1


def _y_si(L, ws, p, f):
    _seccion(L, ws, f, DER, DER + 6, "🤔  ¿Y SI…?", MORADO)
    tramos = [(9, 13), (14, 14), (15, 15)]
    _titulos(L, ws, f + 1, tramos, ("SITUACIÓN", "CUÁNDO", "PEOR DÍA"), "#5B4AC4")
    f += 2
    for i, (nombre, d, _) in enumerate(p.escenarios):
        q, color = _queda(d)
        _fila(L, ws, f, tramos, [(nombre, None, {"bold": True, "shrink": True}), (d.fecha, None, dict(align="right", num_format="dd/mm/yy")), (q, None, dict(align="right", bold=True, font_color=color))], bg_color=CEBRA if i % 2 == 0 else "#FFFFFF")
        f += 1
    return f


def _avisos_abajo(L, ws, avisos, fila):
    ws.set_row_pixels(fila, 26)
    _seccion(L, ws, fila, 1, 15, "⚠️  QUÉ MIRAR", ROJO)
    for a in avisos[:MAXIMO]:
        fila += 1
        ws.set_row_pixels(fila, 40)
        k = dict(bottom=1, bottom_color=LINEA, text_wrap=True, font_name="Calibri", bg_color="#FFE1E1" if a.nivel == "critico" else "#FFFFFF")
        color = {"critico": ROJO, "atencion": OCRE, "info": SUAVE}[a.nivel]
        _une(ws, fila, 1, 1, L.f(**k, bold=True, font_color=color, indent=1), NIVEL[a.nivel])
        _une(ws, fila, 2, 5, L.f(**k, bold=True, font_size=11), a.titulo)
        _une(ws, fila, 6, 8, L.f(**k, font_color=SUAVE), a.doc)
        _une(ws, fila, 9, 15, L.f(**k), a.texto)
    if len(avisos) > MAXIMO:
        fila += 1
        ws.write(fila, 1, f"{len(avisos) - MAXIMO} más en la hoja Avisos", L.f(font_color=SUAVE))
    return fila + 1


def _graficos(L, ws, p, S, D, P, f):
    todo = ANCHO * 2 + 10
    g = _grafico(L, "area", "Tu dinero en cuentas, día a día", todo, 300)
    g.add_series({"name": "En cuentas", "categories": "=" + D["B"], "values": "=" + D["E"], "fill": {"color": AZUL, "transparency": 80}, "border": {"none": True}})
    linea = L.wb.add_chart({"type": "line"})
    linea.add_series({"name": "En cuentas", "categories": "=" + D["B"], "values": "=" + D["E"], "line": {"color": AZUL, "width": 2.25}})
    if p.libre:
        linea.add_series({"name": "Aquí se acaba la póliza", "categories": "=" + D["B"], "values": f"=Días!$L$7:$L${6 + HORIZONTE}", "line": {"color": ROJO, "width": 1.5, "dash_type": "dash"}})
    g.combine(linea)
    g.set_x_axis(EJE | {"date_axis": True, "num_format": "d/m", "major_unit": 7, "major_unit_type": "days", "label_position": "low"})
    g.set_y_axis(VALORES)
    g.set_legend(LEYENDA | ({"delete_series": [0]}))
    a, z = S
    b = _grafico(L, "column", "Lo que entra y lo que sale cada semana")
    for nombre, c, color in (("Entra", "D", VERDE), ("Sale", "E", ROJO)):
        b.add_series({"name": nombre, "categories": f"=Semanas!$B${a}:$B${z}", "values": f"=Semanas!${c}${a}:${c}${z}", "fill": {"color": color}, "gap": 60})
    b.set_x_axis(EJE | {"num_format": "d/m", "text_axis": True})
    b.set_y_axis(VALORES)
    b.set_legend(LEYENDA)
    n = _grupos(L, p, P)
    r = _grafico(L, "bar", f"En qué se va el dinero en {HORIZONTE} días")
    r.add_series({"categories": f"=Días!$J$8:$J${7 + n}", "values": f"=Días!$K$8:$K${7 + n}", "fill": {"color": AMBAR}, "gap": 40, "data_labels": {"value": True, "num_format": EUR, "font": {"name": "Calibri", "size": 9}}})
    r.set_y_axis(EJE | {"reverse": True})
    r.set_x_axis(VALORES | {"visible": False, "major_gridlines": {"visible": False}})
    ws.insert_chart(f, IZQ, g, {"object_position": 2})
    ws.insert_chart(f + 14, IZQ, b, {"object_position": 2})
    ws.insert_chart(f + 14, DER, r, {"object_position": 2})
    fin = f + 26
    for i in range(f, fin):
        ws.set_row_pixels(i, ALTO)
    return fin


def _grupos(L, p, P):
    """Pagos por grupo, al lado de Días. También el límite de la póliza en negativo, para el gráfico."""
    ws, g = L.wb.get_worksheet_by_name("Días"), p.grupos()
    cab = L.f(bold=True, font_color="#FFFFFF", bg_color=CABECERA, align="center")
    ws.write(6, 9, "PAGOS", cab)
    ws.write(6, 10, "IMPORTE", cab)
    for n, (nombre, v) in enumerate(g.items(), 7):
        ws.write_string(n, 9, nombre, L.f(border=1, border_color=LINEA))
        ws.write_formula(n, 10, f'=-SUMIFS({P["importe"]},{P["grupo"]},J{n + 1},{P["importe"]},"<0")', L.f(border=1, border_color=LINEA, num_format=EUR, align="right"), float(v))
    for n, d in enumerate(p.dias, 6):
        ws.write_formula(n, 11, f"=-F{n + 1}", L.f(num_format=EUR, font_color="#FFFFFF"), float(-d.limite))
    return len(g)


def generar(p, avisos, ruta):
    L = Libro(ruta, f"Flujo de caja · {p.empresa}")
    ws = L.wb.add_worksheet("Dashboard")
    P = _prevision(L, p)
    # Semanas va antes que Días
    D = _dias(L, p, P)
    S = _semanas(L, p, D)
    hojas = L.wb.worksheets_objs
    hojas[2], hojas[3] = hojas[3], hojas[2]
    for i, h in enumerate(hojas):
        h.index = i
    _hoja_avisos(L, avisos)
    _hoja_instrucciones(L)
    _hoja_plantillas(L)
    ws.hide_gridlines(2)
    ws.set_tab_color(AZUL)
    for c, ancho in ((0, 14), (8, 10), (16, 14)):
        ws.set_column_pixels(c, c, ancho)
    for c in (IZQ, DER):
        for i, ancho in enumerate(ANCHOS):
            ws.set_column_pixels(c + i, c + i, ancho)
    for f, alto in enumerate((8, 38, 22, 8)):
        ws.set_row_pixels(f, alto)
    ws.write_string(1, 1, f"FLUJO DE CAJA: PRÓXIMOS {HORIZONTE} DÍAS", L.f(font_size=22, bold=True, font_color=AZUL))
    ws.write_string(2, 1, f"{p.empresa or 'Mi empresa'}  ·  Desde el {fecha_es(p.fecha)}", L.f(font_color=SUAVE))
    _tarjetas(L, ws, p, D)
    for f, alto in ((7, 8), (8, 28), (9, 8)):
        ws.set_row_pixels(f, alto)
    color, _ = veredicto(p)
    letra_, fondo = {"rojo": (ROJO, "#FFE1E1"), "ambar": ("#8A5300", "#FFF3D6"), "verde": ("#00803A", "#F0FFF4")}[color]
    _veredicto(L, ws, p, D, letra_, fondo)
    f = max(_bloque_semanas(L, ws, p, S, 10), _y_si(L, ws, p, _mover(L, ws, p, 10))) + 1
    for i in range(10, f):
        ws.set_row_pixels(i, ALTO)
    if avisos:
        f = _avisos_abajo(L, ws, avisos, f)
    fin = _graficos(L, ws, p, S, D, P, f + 1)
    ws.set_portrait()
    ws.set_paper(9)
    ws.print_area(0, 0, fin, 16)
    ws.fit_to_pages(1, 1)
    ws.set_margins(.3, .3, .3, .3)
    ws.center_horizontally()
    ws.activate()
    L.wb.close()
