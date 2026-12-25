---
name: flujo-caja
description: Calcula el flujo de caja de una empresa española para los próximos 90 días a partir de sus extractos (Norma 43, CSV o Excel), sus préstamos y pólizas, y sus facturas por cobrar y pagar. Crea un panel HTML, un Excel que se recalcula y una lista de avisos. Usa esta skill cuando el usuario pida el flujo de caja, una previsión de tesorería, cuánto dinero tendrá, si llega a fin de mes o a las nóminas, qué días se queda corto, o qué pasa si un cliente paga tarde.
author: Isaac Romà
author_url: https://isaacroma.com
version: 0.1.0
license: MIT
---

# Skill: Flujo de caja a 90 días

No calcules la previsión a mano: usa siempre los scripts de `scripts/`.

## 1. Prepara la carpeta

- `extractos/`: los extractos de todas las cuentas y pólizas. Mejor cuatro meses: así se ven los gastos que se repiten.
- `financiacion.xlsx`: cuentas, pólizas y préstamos. Es el mismo del pool bancario.
- `previsiones.xlsx`: facturas por cobrar y por pagar, gastos de cada mes, impuestos y ventas que se esperan.

Los modelos están en `plantillas/` del repositorio. Si falta alguna librería: `python -m pip install -r scripts/requirements.txt`.

**Si el usuario te da un listado de facturas** (de su programa, un Excel o un PDF), pásalo a `previsiones.xlsx`. Enséñale el total y el número de facturas y pide que lo confirme antes de escribir. No inventes importes ni fechas: si falta un dato, pregúntalo.

**Si no sabe qué va a vender**, pregunta por los presupuestos aceptados. Van en «Sueltos», como «previsto».

## 2. Ejecuta

```bash
python scripts/main.py CARPETA
```

Empieza el día del último extracto. Con `--fecha AAAA-MM-DD` se cambia. Los resultados quedan en `CARPETA/output`.

## 3. Revisa con el usuario

1. Lee `avisos_AAAA-MM-DD.md` entero.
2. Si hay críticos de lectura (`NO_LEIDO`, `SIN_EXTRACTO`, `EXTRACTO_SIN_CUENTA`, `EXTRACTO_INCOMPLETO`, `FILA_INCOMPLETA`, `SALTO_DE_SALDO`, `SIN_SALDO`), di primero que la previsión está incompleta.
3. Di en una frase qué día falta dinero y cuánto. Después, qué cobro o qué pago lo arregla: está en «Qué puedes mover».
4. Plantea los demás avisos de uno en uno.

## 4. Corrige y repite

- Factura ya cobrada o pagada: quítala de `previsiones.xlsx`.
- Falta un gasto de cada mes: añádelo en «Cada mes».
- Falta un impuesto: el importe lo da su asesoría. No lo calcules.

Pide permiso antes de cambiar los Excel. No toques los extractos.

## Límites

Es una previsión, no una garantía. No se conecta a los bancos, no lee extractos en PDF, solo trabaja en euros y no sustituye a un asesor. No subas datos reales a ningún repositorio.

Autoría: Isaac Romà — https://isaacroma.com
