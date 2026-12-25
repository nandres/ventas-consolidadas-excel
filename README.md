# Ventas de 3 cajas en un reporte de un clic

[![CI](https://github.com/nandres/ventas-consolidadas-excel/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/nandres/ventas-consolidadas-excel/actions/workflows/ci.yml)

Muestra de trabajo con **datos ficticios**. Une las exportaciones de tres cajas, cada una con su propio formato, en un solo Excel con resumen.

![Tres archivos distintos unidos en un reporte](docs/portada.png)

## Qué resuelve

- **Reconoce cada formato:** fechas como texto, punto y coma, títulos arriba, filas de totales y montos escritos como texto.
- **Normaliza los productos** contra `catalogo.csv`, aunque cada caja los nombre distinto.
- **Cuenta los tickets por caja, fecha y número.** Si el número vuelve a usarse al día siguiente, se cuentan ambas ventas.
- **Elimina y registra duplicados** del mismo ticket con igual producto, cantidad, precio y total. Si se escanean productos idénticos en renglones separados, agregá una columna `id_linea` para distinguirlos. Sin ese dato, los renglones idénticos se consideran duplicados.
- **Conserva los importes informados por la caja.** La columna «Calculado» muestra cantidad por precio y la hoja «Revisar» señala diferencias. El resumen usa los importes originales y permite compararlos con los calculados.

## Correrlo

Requiere Python 3.11 o superior.

```bash
pip install -r requirements.txt
python consolidar.py
```

En Windows también se puede abrir `consolidar.bat` con doble clic.

| Carpeta o archivo | Para qué sirve |
|---|---|
| `entrada/` | Los archivos de cada caja |
| `salida/` | El reporte final |
| `catalogo.csv` | Los nombres correctos de los productos |
| `generar_datos.py` | Crea los datos de ejemplo |

Ejecutá `python -m unittest -v` para probar los tickets de días distintos, los renglones repetidos y las diferencias de importe. El CI corre esas pruebas, genera el reporte completo y abre el Excel resultante.

## Licencia

Software propietario: ver [LICENSE](LICENSE).

Hecho por **Marcos Arellano** · [marcosarellano.vercel.app](https://marcosarellano.vercel.app/)
