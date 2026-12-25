# Flujo de Caja con Claude

Cuánto dinero tendrá tu empresa en los próximos 90 días y qué días no llega. Sale de tus extractos, tus préstamos y tus facturas por cobrar y pagar.

[![Licencia MIT](https://img.shields.io/badge/licencia-MIT-blue.svg)](LICENSE)

> **Proyecto en desarrollo (versión 0.1).** Probado solo con empresas inventadas. Es una previsión: revísala antes de decidir.

## Qué recibes

1. **Panel** (`flujo_de_caja_AAAA-MM-DD.html`): se abre con doble clic, sin internet.
2. **Excel** (`flujo_de_caja_AAAA-MM-DD.xlsx`): cambia una fecha o un importe y se recalcula.
3. **Avisos** (`avisos_AAAA-MM-DD.md`): qué mirar.

## Qué te dice

- Qué día te falta dinero y cuánto, contando con las pólizas.
- Qué cobro adelantar o qué pago aplazar para arreglarlo.
- Qué pasa si tus clientes pagan tarde, si el mayor no paga o si no te renuevan la póliza.
- Qué facturas ya están cobradas, cuáles van con retraso y qué gastos o impuestos has olvidado.

## Qué necesitas

| Qué | De dónde sale | Cada cuánto |
| --- | --- | --- |
| `extractos/` | Tu banca online: Norma 43, CSV o Excel, con saldo | Cada semana |
| `financiacion.xlsx` | Tus cuentas, pólizas y préstamos. Es el mismo del [pool bancario](https://github.com/isaacromadotes/pool-bancario-claude) | Una vez, y al cambiar algo |
| `previsiones.xlsx` | Facturas pendientes, gastos de cada mes, impuestos y ventas que esperas | Cada semana |

## Pruébalo con la empresa inventada

Necesitas Python 3.12 o posterior.

```bash
python -m pip install -r skills/flujo-caja/scripts/requirements.txt
python skills/flujo-caja/scripts/main.py ejemplos/empresa-inventada
```

Abre después `ejemplos/empresa-inventada/output/flujo_de_caja_2026-11-30.html`.

## Úsalo con tu empresa

1. Crea una carpeta **fuera de este repositorio**.
2. Copia en ella los dos Excel de `plantillas/` y rellénalos. Cada cabecera tiene una nota.
3. Guarda los extractos en la carpeta `extractos/`. Mejor los de los últimos cuatro meses.
4. Copia `skills/flujo-caja` en `~/.claude/skills/`, abre Claude Code en tu carpeta y pide: *«Hazme el flujo de caja»*.

## Cómo se calcula

- **Dinero**: suma de todas las cuentas. Puede hacer falta un traspaso entre ellas.
- **No llega**: el dinero de las cuentas más lo libre en pólizas baja de cero.
- **Cobros**: el vencimiento más los días que ese cliente suele tardar. Si cae en fin de semana o festivo nacional de fecha fija, pasa al siguiente día hábil.
- **Facturas vencidas**: se esperan dentro de 30 días. Con más de 90 días de retraso, no se cuentan.
- **Pólizas**: supone que se renuevan. «¿Y si…?» enseña qué pasa si no.
- **Intereses de la póliza**: estimados con lo que debes hoy.

## Lo que no hace

- No se conecta a los bancos ni a tu programa de facturas.
- No lee extractos en PDF.
- No calcula tus impuestos: avisa si faltan y el importe lo pones tú.
- No cuenta lo libre en anticipos o descuento de facturas.
- Solo euros.

## Privacidad

Los scripts se ejecutan en tu ordenador. Lo que Claude lea para ayudarte se procesa en los servidores de Anthropic, según tu plan y tu configuración ([política de datos](https://code.claude.com/docs/en/data-usage)). No subas datos reales a este repositorio.

## Tests

```bash
python -m pip install -r requirements-dev.txt
python -m pytest
```

## Autoría y licencia

Lo ha creado Isaac Romà, economista ([isaacroma.com](https://isaacroma.com)). Licencia MIT, ver [LICENSE](LICENSE). La tipografía del panel, Inter, tiene licencia OFL.

¿Prefieres rellenarlo a mano? En [planillasexcel.es](https://planillasexcel.es/producto/plantilla-excel-flujo-caja-mensual/), la tienda de Isaac, hay una plantilla de flujo de caja mensual. Es de pago.
