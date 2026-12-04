# Procesador de ventas Rappi

Herramienta de línea de comandos en Python para procesar el reporte de ventas
de Rappi. Lee la hoja `Detalle`, calcula las comisiones, retenciones, impuestos,
costos y valor neto, y agrega una hoja de resumen al archivo Excel original.

## Requisitos

- Python 3.10 o superior
- Paquetes:
  - `pandas`
  - `openpyxl`
  - `typer`
  - `tabulate`

## Instalación

Desde la raíz del proyecto, crea y activa un entorno virtual:

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install pandas openpyxl typer tabulate
```

Si tienes deshabilitada la ejecución de scripts en PowerShell, activa el entorno
con:

```powershell
.\.venv\Scripts\activate.bat
```

## Uso

Ejecuta el script indicando el total real de ventas y la ruta del archivo Excel:

```powershell
python rappi.py "17504562.34" "RELACION VENTAS 21-27 NOVIEMBRE 2026.xlsx"
```

El total real puede escribirse con separador decimal colombiano:

```powershell
python rappi.py "17.504.562,34" "RELACION VENTAS 21-27 NOVIEMBRE 2026.xlsx"
```

Para mostrar la ayuda del comando:

```powershell
python rappi.py --help
```

## Formato esperado del archivo

El archivo debe tener extensión `.xlsx` o `.xls` y contener una hoja llamada
`Detalle`. Los datos deben iniciar después de la primera fila de encabezados,
ya que el programa utiliza `skiprows=1`.

La hoja debe incluir las columnas requeridas por el script, como:

- Fecha de creación orden
- ID de la órden
- Nombre de la tienda
- Estado de la órden
- Venta Bruta
- Descuento de Producto asumido por el aliado
- Uso y alquiler de plataforma Rappi
- Costo Canceladas
- Subtotal antes de impuestos
- Valor Neto

Si falta alguna columna obligatoria, el programa mostrará una lista con las
columnas no encontradas.

## Resultado

El programa muestra en consola:

- Valor neto calculado
- Total real ingresado
- Diferencia entre ambos valores

Además, agrega al Excel una nueva hoja cuyo nombre comienza con `Resumen_`.
Esta hoja contiene el detalle procesado y fórmulas calculadas para Excel.

El archivo se guarda en la misma ruta indicada al ejecutar el comando.

## Archivos principales

- `rappi.py`: script principal y definición del comando CLI.
- `main.ipynb`: notebook usado para análisis y pruebas del cálculo.
- `RELACION VENTAS 21-27 NOVIEMBRE 2026.xlsx`: ejemplo de archivo de entrada
  y destino de los resultados.

## Consideraciones

- Las tiendas cuyo nombre contiene `Turbo` reciben la comisión del 24 %; las
  demás reciben el 24 % solo como referencia inicial y quedan ajustadas según
  el valor de Uso y alquiler de plataforma Rappi cuando difieren.
- Las órdenes canceladas se excluyen de la base de comisión según su estado.
- El script modifica el archivo Excel agregando hojas nuevas; se recomienda
  conservar una copia del reporte original.
