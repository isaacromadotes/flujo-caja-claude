"""Flujo de caja a 90 días: panel HTML, Excel y lista de avisos.

Uso: python main.py CARPETA_DATOS [--fecha AAAA-MM-DD] [--salida CARPETA]
"""
import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import excel
import leer_financiacion
import leer_previsiones
import panel
from avisos import revisar
from comun import euros, fecha, fecha_es
from deuda import asignar
from leer_extractos import leer_carpeta
from prever import prever

TITULOS = {"critico": "Críticos", "atencion": "Para mirar", "info": "Informativos"}


def ejecutar(carpeta, dia=None, salida=None):
    carpeta = Path(carpeta)
    for nombre in ("financiacion.xlsx", "previsiones.xlsx"):
        if not (carpeta / nombre).is_file():
            raise SystemExit(f"No encuentro {carpeta / nombre}. Copia plantillas/{nombre} en la carpeta y rellénala.")
    avisos = []
    fin = leer_financiacion.leer(carpeta / "financiacion.xlsx", avisos)
    pre = leer_previsiones.leer(carpeta / "previsiones.xlsx", avisos)
    asignar(leer_carpeta(carpeta / "extractos", avisos), fin.cuentas + fin.polizas, avisos)
    fines = [c.historia.fin for c in fin.cuentas + fin.polizas if c.historia.fin]
    if not fines:
        raise SystemExit("No se ha podido leer ningún extracto:\n" + "\n".join(f"- {a.doc}: {a.texto}" for a in avisos))
    dia = dia or max(fines)
    p = prever(fin, pre, dia, avisos)
    revisar(p, fin, pre, avisos)
    salida = Path(salida) if salida else carpeta / "output"
    salida.mkdir(parents=True, exist_ok=True)
    base = f"{dia:%Y-%m-%d}"
    (salida / f"flujo_de_caja_{base}.html").write_text(panel.generar(p, avisos), "utf-8")
    excel.generar(p, avisos, salida / f"flujo_de_caja_{base}.xlsx")
    (salida / f"avisos_{base}.md").write_text(texto_avisos(p, avisos), "utf-8")
    return p, avisos, salida


def texto_avisos(p, avisos):
    t = [f"# Avisos del flujo de caja a {fecha_es(p.fecha)}", ""]
    for nivel, titulo in TITULOS.items():
        mios = [a for a in avisos if a.nivel == nivel]
        if mios:
            t += [f"## {titulo}", ""] + [f"- **{a.titulo}** · {a.doc}: {a.texto} (`{a.tipo}`)" for a in mios] + [""]
    return "\n".join(t if avisos else t + ["Ningún aviso.", ""])


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description="Flujo de caja a 90 días: panel, Excel y avisos.")
    ap.add_argument("carpeta", help="carpeta con financiacion.xlsx, previsiones.xlsx y extractos/")
    ap.add_argument("--fecha", help="primer día de la previsión, AAAA-MM-DD (por defecto, el del último extracto)")
    ap.add_argument("--salida", help="carpeta de resultados (por defecto, CARPETA/output)")
    a = ap.parse_args()
    dia = fecha(a.fecha) if a.fecha else None
    if a.fecha and not dia:
        ap.error(f"«{a.fecha}» no es una fecha válida")
    p, avisos, salida = ejecutar(a.carpeta, dia, a.salida)
    print(f"Hoy, {fecha_es(p.fecha)}: {euros(p.saldo)} € en cuentas y {euros(p.libre)} € libres en pólizas")
    print(f"Peor día, {fecha_es(p.peor.fecha)}: {euros(p.peor.saldo)} €" + (f". Faltan {euros(p.falta)} €" if p.falta else ""))
    print(f"{len(avisos)} avisos ({sum(x.nivel == 'critico' for x in avisos)} críticos) | {salida}")


if __name__ == "__main__":
    main()
