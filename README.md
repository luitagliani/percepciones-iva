# Generador de percepciones de IVA para ARCA

Aplicación de escritorio en Python que convierte un subdiario de compras en Excel en el archivo CSV de percepciones de IVA que requiere ARCA. La desarrollé como proyecto freelance para una contadora, que la usa en su trabajo. Se entrega como un ejecutable `.exe` para Windows, que se abre con doble clic y no necesita tener Python instalado.

## Qué hace

**Generar el CSV desde el subdiario de compras**
- Lee archivos `.xls` y `.xlsx` y ubica la hoja y las columnas por sus encabezados.
- Toma las filas con percepción de IVA y descarta las que no tienen fecha, CUIT o importe válidos.
- Distingue facturas, recibos, notas de débito y notas de crédito, y avisa si el signo del importe no coincide con el comprobante.
- Muestra un resumen con el total de percepciones, las notas de crédito y el neto.

**Corregir un CSV editado en Excel**
- Normaliza fechas, importes, CUIT, números de comprobante y codificación.
- Si hay datos que no se pueden corregir, informa la línea y no genera el archivo.

## Ejecutar desde el código

Requiere Python 3 con Tkinter (en Ubuntu/Debian: `sudo apt install python3-tk`).

```bash
git clone https://github.com/luitagliani/percepciones-iva.git
cd percepciones-iva
python3 -m venv .venv
source .venv/bin/activate   # en Windows: .venv\Scripts\activate
pip install -r requirements.txt
python generar_percepciones_iva.py
```

## Generar el .exe

Se hace con PyInstaller, desde Windows y con el entorno virtual activado:

```bash
pip install pyinstaller
pyinstaller --onefile --windowed generar_percepciones_iva.py
```

El ejecutable queda en la carpeta `dist`.

## Uso

1. Elegí el subdiario de compras. Debe tener las columnas `FECHA`, `COMPROBANTE`, `CUIT` y `P. IVA`.
2. Indicá el código de régimen (por defecto, 493).
3. Tocá **Generar CSV para ARCA**. El archivo se guarda en la misma carpeta que el Excel.

## Formato de salida

Siete campos separados por punto y coma: régimen, CUIT del agente, CUIT del intermediario (vacío), fecha, tipo de comprobante, número de comprobante e importe. Ejemplo con datos ficticios:

```
493;30000000007;;2026-01-15;1;00001-00000123;1500,50
```

## Tecnologías

Python, Tkinter, openpyxl, xlrd, PyInstaller

## Privacidad

El repositorio no incluye archivos contables ni datos de clientes.
