import tkinter as tk
from tkinter import filedialog, messagebox
import tkinter.font as tkfont
import sys
import re
import csv
import xlrd
import openpyxl
from datetime import datetime
import os

TIPO_COMPROBANTE_MAP = {
    "FA": 1, "FB": 1, "FC": 1, "FP": 1, "F": 1, "FAC": 1,
    "RC": 2, "RE": 2, "R": 2, "REC": 2,
    "NC": 3, "NCA": 3, "NCB": 3, "NCC": 3,
    "ND": 4, "NDA": 4, "NDB": 4, "NDC": 4,
    "OP": 6
}

REQUIRED_HEADERS = {"cuit", "p. iva", "fecha"}

def norm(s):
    return str(s).strip().lower()

def limpiar_numero_comprobante(comprobante_raw):
    partes = str(comprobante_raw).strip().split(None, 1)
    prefijo = partes[0].upper() if len(partes) > 1 else ""
    numero = partes[1] if len(partes) > 1 else partes[0]

    bloques = numero.split("-")
    if len(bloques) == 2:
        # zfill rellena con ceros a la izquierda hasta llegar a 5 y 8 dígitos
        pto_venta = bloques[0].strip().zfill(5)
        nro_comp = bloques[1].strip().zfill(8)
        numero_limpio = f"{pto_venta}-{nro_comp}"
    else:
        numero_limpio = numero.strip()

    return prefijo, numero_limpio

def formatear_importe(valor):
    return f"{float(valor):.2f}".replace(".", ",")

TIPO_NC = 3

def tipo_e_importe(prefijo, importe):
    """Decide el tipo de comprobante y el importe a informar.

    ARCA toma el importe sin signo: lo que define si suma o resta es el tipo
    (3 = nota de crédito, se resta). Por eso el signo de la percepción manda:
    negativa = NC. Devuelve (tipo, importe_positivo, aviso_o_None).
    """
    tipo_letras = TIPO_COMPROBANTE_MAP.get(prefijo)
    letras = prefijo or "(sin letras)"
    if importe < 0:
        aviso = None
        if tipo_letras not in (None, TIPO_NC):
            aviso = f"dice '{letras}' pero el importe es negativo: se informa como nota de crédito"
        return TIPO_NC, -importe, aviso
    if tipo_letras == TIPO_NC:
        return 1, importe, f"dice '{letras}' pero el importe es positivo: se informa como factura"
    return (tipo_letras or 1), importe, None

def resumen_totales(tipos_importes):
    suma = sum(i for t, i in tipos_importes if t != TIPO_NC)
    resta = sum(i for t, i in tipos_importes if t == TIPO_NC)
    cant_nc = sum(1 for t, _ in tipos_importes if t == TIPO_NC)
    return (f"Total percepciones: ${formatear_importe(suma)}\n"
            f"Notas de crédito ({cant_nc}): ${formatear_importe(resta)}\n"
            f"Neto: ${formatear_importe(suma - resta)}")

def texto_avisos(avisos, maximo=15):
    detalle = "\n".join(avisos[:maximo])
    if len(avisos) > maximo:
        detalle += f"\n... y {len(avisos) - maximo} más"
    return detalle

def escribir_csv_arca(salida, lineas):
    # UTF-8 sin BOM y saltos de línea Windows (CRLF), que es lo que acepta ARCA
    with open(salida, "w", encoding="utf-8", newline="\r\n") as f:
        f.write("\n".join(lineas))
        f.write("\n")


# ---------------------------------------------------------------------------
# Corrección de un CSV que fue abierto/editado y guardado desde Excel
# ---------------------------------------------------------------------------

def _leer_texto(path):
    with open(path, "rb") as f:
        datos = f.read()
    try:
        return datos.decode("utf-8-sig")
    except UnicodeDecodeError:
        # Excel en Windows guarda en ANSI (cp1252); "CSV Macintosh" en mac_roman.
        # Para estos datos (números, fechas, guiones) ambos dan lo mismo.
        return datos.decode("cp1252", errors="replace")


def _corregir_fecha(valor):
    v = valor.strip()
    formatos = ("%Y-%m-%d", "%d/%m/%Y", "%d/%m/%y", "%d-%m-%Y", "%d.%m.%Y", "%Y/%m/%d")
    for fmt in formatos:
        try:
            fecha = datetime.strptime(v, fmt)
            break
        except ValueError:
            continue
    else:
        # Excel a veces guarda la fecha como número de serie (ej: 46291)
        if re.fullmatch(r"\d{5}", v):
            fecha = xlrd.xldate_as_datetime(int(v), 0)
        else:
            raise ValueError(f"fecha no reconocida '{valor}'")
    if not (2015 <= fecha.year <= 2035):
        raise ValueError(f"fecha fuera de rango '{valor}'")
    return fecha.strftime("%Y-%m-%d")


def _corregir_importe(valor):
    v = valor.strip().replace("$", "").replace(" ", "").replace(" ", "")
    negativo = False
    if v.startswith("(") and v.endswith(")"):
        negativo, v = True, v[1:-1]
    if v.startswith("-"):
        negativo, v = True, v[1:]
    if not v:
        raise ValueError("importe vacío")
    if "," in v and "." in v:
        # El que aparece último es el separador decimal
        if v.rfind(",") > v.rfind("."):
            v = v.replace(".", "").replace(",", ".")
        else:
            v = v.replace(",", "")
    elif "," in v:
        v = v.replace(",", ".")
    elif v.count(".") > 1 or re.fullmatch(r"\d{1,3}\.\d{3}", v):
        # "1.234.567" o "1.234" -> separador de miles
        v = v.replace(".", "")
    if not re.fullmatch(r"\d+(\.\d+)?", v):
        raise ValueError(f"importe no reconocido '{valor}'")
    numero = float(v)
    return -numero if negativo else numero


def _corregir_cuit(valor, obligatorio):
    v = valor.strip()
    if "E+" in v.upper():
        raise ValueError(f"CUIT en notación científica '{valor}' (Excel lo transformó; corregirlo a mano)")
    digitos = re.sub(r"\D", "", v)
    if not digitos and not obligatorio:
        return ""
    if len(digitos) != 11:
        raise ValueError(f"CUIT inválido '{valor}'")
    return digitos


def _corregir_comprobante(valor):
    v = valor.strip()
    m = re.fullmatch(r"(\d+)\s*-\s*(\d+)", v)
    if m:
        return f"{m.group(1).zfill(5)}-{m.group(2).zfill(8)}"
    if not v:
        raise ValueError("número de comprobante vacío")
    return v


def corregir_csv_editado(path):
    """Devuelve (lineas, errores, avisos); cada línea es (tipo, importe, texto).
    Si hay errores, no se debe escribir."""
    texto = _leer_texto(path)
    renglones = texto.splitlines()  # entiende CRLF, LF y CR solo (CSV Macintosh)

    muestra = next((r for r in renglones if r.strip()), "")
    if ";" in muestra:
        sep = ";"
    elif "\t" in muestra:
        sep = "\t"
    else:
        raise ValueError(
            "No se encontraron columnas separadas por punto y coma.\n"
            "Guardá el archivo desde Excel como 'CSV (delimitado por comas)'."
        )

    lineas, errores, avisos = [], [], []
    for nro, campos in enumerate(csv.reader(renglones, delimiter=sep), start=1):
        campos = [c.strip() for c in campos]
        # Excel puede agregar columnas vacías al final, o filas vacías (;;;;;;)
        while len(campos) > 7 and campos[-1] == "":
            campos.pop()
        if not any(campos):
            continue
        if len(campos) != 7:
            errores.append(f"Línea {nro}: tiene {len(campos)} columnas (deben ser 7)")
            continue
        try:
            regimen = campos[0]
            if not regimen.isdigit():
                raise ValueError(f"régimen inválido '{regimen}'")
            tipo = campos[4]
            if not tipo.isdigit():
                raise ValueError(f"tipo de comprobante inválido '{tipo}'")
            tipo = int(tipo)
            importe = _corregir_importe(campos[6])
            if importe < 0:
                # ARCA no mira el signo: una percepción negativa es una NC (tipo 3, importe positivo)
                if tipo != TIPO_NC:
                    avisos.append(f"Línea {nro}: tenía tipo {tipo} con importe negativo, se pasó a nota de crédito")
                tipo, importe = TIPO_NC, -importe
            lineas.append((tipo, importe, ";".join([
                regimen,
                _corregir_cuit(campos[1], obligatorio=True),
                _corregir_cuit(campos[2], obligatorio=False),
                _corregir_fecha(campos[3]),
                str(tipo),
                _corregir_comprobante(campos[5]),
                formatear_importe(importe),
            ])))
        except ValueError as e:
            errores.append(f"Línea {nro}: {e}")
    return lineas, errores, avisos


def procesar_xls(path):
    wb = xlrd.open_workbook(path)
    for sheet in wb.sheets():
        for r in range(min(15, sheet.nrows)):
            valores = {norm(sheet.cell_value(r, c)) for c in range(sheet.ncols)}
            if REQUIRED_HEADERS.issubset(valores):
                headers = [norm(sheet.cell_value(r, c)) for c in range(sheet.ncols)]
                idx_fecha = headers.index("fecha")
                idx_comp = headers.index("comprobante") if "comprobante" in headers else headers.index("comprobante ")
                idx_cuit = headers.index("cuit")
                idx_piva = headers.index("p. iva")

                filas = []
                for fila_idx in range(r + 1, sheet.nrows):
                    fila_texto = " ".join(str(sheet.cell_value(fila_idx, c)) for c in range(sheet.ncols)).upper()
                    if "TOTAL" in fila_texto or "CODIGO" in fila_texto:
                        break

                    piva = sheet.cell_value(fila_idx, idx_piva)
                    if not isinstance(piva, (int, float)) or piva == 0:
                        continue
                    fecha_val = sheet.cell_value(fila_idx, idx_fecha)
                    if not isinstance(fecha_val, (int, float)):
                        continue
                    try:
                        fecha = xlrd.xldate_as_datetime(fecha_val, wb.datemode)
                    except Exception:
                        continue
                    if not (2015 <= fecha.year <= 2035):
                        continue
                    cuit = re.sub(r"\D", "", str(sheet.cell_value(fila_idx, idx_cuit)))
                    if len(cuit) != 11:
                        continue
                    comprobante = sheet.cell_value(fila_idx, idx_comp)
                    filas.append((fecha, cuit, comprobante, piva))
                return filas
    raise ValueError("No se encontró una hoja con las columnas FECHA, CUIT y P. IVA.")

def procesar_xlsx(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    for ws in wb.worksheets:
        for r in range(1, min(15, ws.max_row) + 1):
            valores = {norm(ws.cell(row=r, column=c).value) for c in range(1, ws.max_column + 1)}
            if REQUIRED_HEADERS.issubset(valores):
                headers = [norm(ws.cell(row=r, column=c).value) for c in range(1, ws.max_column + 1)]
                idx_fecha = headers.index("fecha") + 1
                idx_comp = (headers.index("comprobante") if "comprobante" in headers else headers.index("comprobante ")) + 1
                idx_cuit = headers.index("cuit") + 1
                idx_piva = headers.index("p. iva") + 1

                filas = []
                for fila_idx in range(r + 1, ws.max_row + 1):
                    fila_texto = " ".join(str(ws.cell(row=fila_idx, column=c).value) for c in range(1, ws.max_column + 1)).upper()
                    if "TOTAL" in fila_texto or "CODIGO" in fila_texto:
                        break

                    piva = ws.cell(row=fila_idx, column=idx_piva).value
                    if not isinstance(piva, (int, float)) or piva == 0:
                        continue
                    fecha_val = ws.cell(row=fila_idx, column=idx_fecha).value
                    if not isinstance(fecha_val, datetime):
                        continue
                    if not (2015 <= fecha_val.year <= 2035):
                        continue
                    cuit = re.sub(r"\D", "", str(ws.cell(row=fila_idx, column=idx_cuit).value))
                    if len(cuit) != 11:
                        continue
                    comprobante = ws.cell(row=fila_idx, column=idx_comp).value
                    filas.append((fecha_val, cuit, comprobante, piva))
                return filas
    raise ValueError("No se encontró una hoja con las columnas FECHA, CUIT y P. IVA.")


class AppGenerador:
    def __init__(self, root):
        self.root = root
        self.root.title("Generador CSV Percepciones - ARCA")

        # Sin tamaño fijo: la ventana se ajusta al contenido (las fuentes de Windows miden distinto)
        self.root.resizable(False, False)

        self.ruta_archivo = tk.StringVar()
        self.nombre_salida = tk.StringVar()
        self.ruta_csv_editado = tk.StringVar()
        self.nombre_corregido = tk.StringVar()

        # Le ponemos un nombre por defecto para que no tenga que escribirlo de cero siempre
        self.nombre_salida.set("Percepciones_ARCA.csv")

        # Tamaño de letra general de la ventana (subir/bajar este número para agrandar/achicar todo)
        TAM_LETRA = 12
        for nombre in ("TkDefaultFont", "TkTextFont", "TkFixedFont", "TkMenuFont"):
            tkfont.nametofont(nombre).configure(size=TAM_LETRA)
        titulo_font = ("Arial", TAM_LETRA, "bold")
        boton_font = ("Arial", TAM_LETRA + 1, "bold")

        # ================= A) GENERAR CSV DESDE EL SUBDIARIO =================
        caja_gen = tk.LabelFrame(root, text=" A) GENERAR CSV DESDE EL SUBDIARIO DE COMPRAS ",
                                 font=titulo_font, fg="#2E7D32", padx=15, pady=8, bd=2)
        caja_gen.pack(fill=tk.X, padx=15, pady=(15, 8))

        # 1. Seleccionar archivo
        tk.Label(caja_gen, text="1. Seleccionar Subdiario de Compras (.xls o .xlsx):").pack(pady=(5, 3))
        frame_archivo = tk.Frame(caja_gen)
        frame_archivo.pack(pady=3)
        tk.Entry(frame_archivo, textvariable=self.ruta_archivo, width=40, state="readonly").pack(side=tk.LEFT, padx=6, ipady=3)
        tk.Button(frame_archivo, text="Buscar Excel", command=self.seleccionar_archivo, padx=10, pady=3).pack(side=tk.LEFT)

        # 2. Código de Régimen
        tk.Label(caja_gen, text="2. Código de Régimen:").pack(pady=(8, 3))
        self.entry_regimen = tk.Entry(caja_gen, width=10, justify="center")
        self.entry_regimen.insert(0, "493")
        self.entry_regimen.pack(ipady=3)

        # 3. Nombre del archivo generado
        tk.Label(caja_gen, text="3. Nombre del archivo a generar:").pack(pady=(8, 3))
        tk.Entry(caja_gen, textvariable=self.nombre_salida, width=30, justify="center").pack(ipady=3)

        tk.Button(caja_gen, text="GENERAR CSV PARA ARCA", command=self.generar_csv, bg="#4CAF50", fg="white",
                  font=boton_font, padx=20, pady=8).pack(pady=(15, 10))

        # ================= B) CORREGIR CSV EDITADO EN EXCEL =================
        caja_corr = tk.LabelFrame(root, text=" B) CORREGIR UN CSV QUE EDITASTE CON EXCEL ",
                                  font=titulo_font, fg="#1565C0", padx=15, pady=8, bd=2)
        caja_corr.pack(fill=tk.X, padx=15, pady=(8, 15))

        tk.Label(caja_corr, text="Usalo solo si abriste y guardaste el CSV con Excel.\n"
                                 "Lo deja con el formato correcto para subir a ARCA.",
                 fg="#555555", justify="center").pack(pady=(3, 6))

        # 1. Seleccionar CSV editado
        tk.Label(caja_corr, text="1. Seleccionar el CSV editado (.csv):").pack(pady=(3, 3))
        frame_csv = tk.Frame(caja_corr)
        frame_csv.pack(pady=3)
        tk.Entry(frame_csv, textvariable=self.ruta_csv_editado, width=40, state="readonly").pack(side=tk.LEFT, padx=6, ipady=3)
        tk.Button(frame_csv, text="Buscar CSV", command=self.seleccionar_csv_editado, padx=10, pady=3).pack(side=tk.LEFT)

        # 2. Nombre del archivo corregido
        tk.Label(caja_corr, text="2. Nombre del archivo corregido:").pack(pady=(8, 3))
        tk.Entry(caja_corr, textvariable=self.nombre_corregido, width=30, justify="center").pack(ipady=3)

        tk.Button(caja_corr, text="CORREGIR CSV", command=self.corregir_csv, bg="#1976D2", fg="white",
                  font=boton_font, padx=20, pady=8).pack(pady=(15, 10))

    def seleccionar_csv_editado(self):
        ruta = filedialog.askopenfilename(
            title="Seleccionar CSV editado en Excel",
            filetypes=[("Archivos CSV", "*.csv *.txt"), ("Todos los archivos", "*.*")]
        )
        if ruta:
            self.ruta_csv_editado.set(ruta)
            base, _ = os.path.splitext(os.path.basename(ruta))
            self.nombre_corregido.set(f"{base}_ARCA.csv")

    def corregir_csv(self):
        entrada = self.ruta_csv_editado.get()
        nombre_out = self.nombre_corregido.get().strip()
        if not entrada:
            messagebox.showwarning("Falta archivo", "Por favor, primero tocá 'Buscar CSV' y elegí el archivo editado.")
            return
        if not nombre_out:
            messagebox.showwarning("Falta nombre", "Escribí un nombre para el archivo corregido.")
            return
        if not nombre_out.lower().endswith(".csv"):
            nombre_out += ".csv"
        try:
            lineas, errores, avisos = corregir_csv_editado(entrada)
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo leer el archivo:\n\n{e}")
            return

        if errores:
            detalle = "\n".join(errores[:15])
            if len(errores) > 15:
                detalle += f"\n... y {len(errores) - 15} más"
            messagebox.showerror(
                "Hay datos que no se pudieron corregir",
                f"No se generó el archivo. Revisá estas líneas en el CSV:\n\n{detalle}"
            )
            return
        if not lineas:
            messagebox.showwarning("Archivo vacío", "El archivo no tiene filas para corregir.")
            return

        salida = os.path.join(os.path.dirname(entrada), nombre_out)
        if os.path.exists(salida):
            if not messagebox.askyesno("El archivo ya existe",
                                       f"Ya hay un archivo llamado '{nombre_out}' en esa carpeta.\n\n¿Querés reemplazarlo?"):
                return
        try:
            escribir_csv_arca(salida, [texto for _, _, texto in lineas])
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo guardar el archivo:\n\n{e}")
            return

        mensaje = (f"¡Listo! Archivo corregido.\n\nFilas: {len(lineas)}\n"
                   f"{resumen_totales([(t, i) for t, i, _ in lineas])}\n\n"
                   f"Guardado como: {os.path.basename(salida)}\n\nSubilo directo a ARCA, sin volver a abrirlo con Excel.")
        if avisos:
            mensaje += f"\n\nOJO, se cambiaron estas líneas:\n{texto_avisos(avisos)}"
            messagebox.showwarning("CSV corregido (revisar)", mensaje)
        else:
            messagebox.showinfo("CSV corregido", mensaje)

    def seleccionar_archivo(self):
        ruta = filedialog.askopenfilename(
            title="Seleccionar archivo Excel",
            filetypes=[("Archivos Excel", "*.xls *.xlsx")]
        )
        if ruta:
            self.ruta_archivo.set(ruta)

    def generar_csv(self):
        entrada = self.ruta_archivo.get()
        regimen = self.entry_regimen.get().strip()
        nombre_out = self.nombre_salida.get().strip()

        if not entrada:
            messagebox.showwarning("Falta archivo", "Por favor, seleccioná un archivo Excel primero.")
            return

        if not regimen.isdigit():
            messagebox.showerror("Error de Régimen", "El código de régimen debe ser un número.")
            return

        if not nombre_out:
            nombre_out = "Percepciones_ARCA.csv"

        # Nos aseguramos de que termine en .csv por si se olvida de ponerle la extensión
        if not nombre_out.lower().endswith(".csv"):
            nombre_out += ".csv"

        try:
            if entrada.lower().endswith(".xlsx"):
                filas = procesar_xlsx(entrada)
            else:
                filas = procesar_xls(entrada)

            filas.sort(key=lambda x: x[0])

            directorio = os.path.dirname(entrada)
            salida = os.path.join(directorio, nombre_out)

            lineas, tipos_importes, avisos = [], [], []
            for fecha, cuit, comprobante_raw, importe in filas:
                prefijo, numero = limpiar_numero_comprobante(comprobante_raw)
                tipo, importe, aviso = tipo_e_importe(prefijo, importe)
                tipos_importes.append((tipo, importe))
                if aviso:
                    avisos.append(f"{numero} ({fecha:%d/%m}): {aviso}")

                # ACÁ ESTÁN LAS 7 COLUMNAS EXACTAS, SIN EL 0
                campos = [
                    str(regimen),                # C1: Régimen
                    cuit,                        # C2: CUIT Proveedor
                    "",                          # C3: CUIT Intermediario (vacío)
                    fecha.strftime("%Y-%m-%d"),  # C4: Fecha
                    str(tipo),                   # C5: Tipo Comprobante
                    numero,                      # C6: Número Comprobante (con los ceros)
                    formatear_importe(importe),  # C7: Importe
                ]
                lineas.append(";".join(campos))

            escribir_csv_arca(salida, lineas)

            mensaje_exito = (f"¡CSV Generado con éxito!\n\nFilas procesadas: {len(lineas)}\n"
                             f"{resumen_totales(tipos_importes)}\n\n"
                             f"Guardado como: {nombre_out}\nEn la misma carpeta del Excel.\n"
                             f"Subilo directo a ARCA, sin abrirlo con Excel.")
            if avisos:
                mensaje_exito += f"\n\nOJO, revisá estos comprobantes en el subdiario:\n{texto_avisos(avisos)}"
                messagebox.showwarning("Proceso Terminado (revisar)", mensaje_exito)
            else:
                messagebox.showinfo("Proceso Terminado", mensaje_exito)

        except Exception as e:
            messagebox.showerror("Error", f"Ocurrió un error al procesar el archivo:\n\n{str(e)}")

if __name__ == "__main__":
    if sys.platform == "win32":
        # Que Windows no "estire" la ventana en pantallas con escalado (se veía borrosa)
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    root = tk.Tk()
    app = AppGenerador(root)
    root.mainloop()