# -*- coding: utf-8 -*-
"""
renombrar_nominas.py
--------------------
Lee una carpeta de nóminas escaneadas en PDF, obtiene por OCR el número de
empleado ("No.") y el nombre completo, y COPIA cada PDF a una carpeta nueva
con el nombre:   51480 Zamudio Delgado Angel Joaquin.pdf

Los archivos originales nunca se modifican.
Al final genera una bitácora en Excel (bitacora_nominas.xlsx) con lo que se
renombró bien, lo que quedó duplicado y lo que no se pudo identificar.

Uso básico (Windows):
    python renombrar_nominas.py "C:\\Nominas\\Escaneadas" "C:\\Nominas\\Renombradas"

Opciones útiles:
    --motor auto|rapidocr|tesseract   (por defecto: auto)
    --procesos 4                      (cuántos PDF se leen en paralelo)
    --prueba 20                       (procesa solo los primeros 20, para probar)
"""

import argparse
import multiprocessing as mp
import os
import re
import shutil
import sys
import time
import unicodedata
from concurrent.futures import ProcessPoolExecutor
from datetime import datetime
from pathlib import Path

import numpy as np
import pymupdf  # PyMuPDF
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Configuración
# ---------------------------------------------------------------------------

# Rutas típicas de Tesseract en Windows (se usan si no está en el PATH)
RUTAS_TESSERACT_WINDOWS = [
    r"C:\Program Files\Tesseract-OCR\tesseract.exe",
    r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
    os.path.expandvars(r"%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe"),
]

# Resoluciones a las que se intenta leer (si la primera falla se prueba la siguiente)
RESOLUCIONES = (200, 300)
# Giros a probar (grados, sentido antihorario). El ejemplo viene girado 90°.
GIROS = (90, 0, 270, 180)
# Páginas a revisar por PDF (normalmente la nómina está en la primera)
MAX_PAGINAS = 2

# "No. 51480  Zamudio Delgado, Angel Joaquin   R.F.C. ..."
PATRON = re.compile(
    r"N[o0O]\s*[.,:]?\s*(\d{3,7})\s+"                    # No. 51480
    r"([A-Za-zÁÉÍÓÚÜÑáéíóúüñ][A-Za-zÁÉÍÓÚÜÑáéíóúüñ .'-]*"  # Apellidos
    r"\s*,\s*"                                          # coma
    r"[A-Za-zÁÉÍÓÚÜÑáéíóúüñ][A-Za-zÁÉÍÓÚÜÑáéíóúüñ .'-]*)"  # Nombre(s)
)
PATRON_RFC = re.compile(r"R\.?\s*F\.?\s*C\.?\s*[:.]?\s*([A-ZÑ&]{4})\s*-?\s*\d{6}")
# Palabras que el OCR a veces pega al final del nombre
CORTES_NOMBRE = re.compile(r"\s+(R\s*\.?\s*F\s*\.?\s*C|RFC|IMSS|CURP|Turno|Reg)\b.*$", re.I)


# ---------------------------------------------------------------------------
# Motores de OCR
# ---------------------------------------------------------------------------

def carpeta_programa():
    """Carpeta del .exe (versión compilada) o del script."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).parent
    return Path(__file__).resolve().parent


def encontrar_tesseract():
    # 1) Tesseract incluido junto al programa (versión .exe)
    for base in (carpeta_programa(), Path(getattr(sys, "_MEIPASS", carpeta_programa()))):
        incluido = base / "tesseract" / "tesseract.exe"
        if incluido.is_file():
            os.environ.setdefault("TESSDATA_PREFIX", str(incluido.parent / "tessdata"))
            return str(incluido)
    # 2) Tesseract instalado en la PC
    exe = shutil.which("tesseract")
    if exe:
        return exe
    for ruta in RUTAS_TESSERACT_WINDOWS:
        if ruta and os.path.isfile(ruta):
            return ruta
    return None


class MotorOCR:
    """Envuelve RapidOCR o Tesseract y devuelve el texto en líneas."""

    def __init__(self, nombre):
        self.nombre = nombre
        if nombre == "tesseract":
            import pytesseract
            exe = encontrar_tesseract()
            if not exe:
                raise RuntimeError("No se encontró tesseract.exe")
            pytesseract.pytesseract.tesseract_cmd = exe
            self._tess = pytesseract
            idiomas = pytesseract.get_languages(config="")
            self._lang = "spa" if "spa" in idiomas else "eng"
        else:
            from rapidocr_onnxruntime import RapidOCR
            self._rapid = RapidOCR()

    def leer(self, img):
        """img: arreglo numpy RGB. Regresa el texto (una línea por renglón)."""
        if self.nombre == "tesseract":
            from PIL import Image
            try:
                return self._tess.image_to_string(
                    Image.fromarray(img), lang=self._lang, config="--psm 3", timeout=90
                )
            except RuntimeError:  # se tardó demasiado (imagen muy ruidosa)
                return ""
        resultado, _ = self._rapid(img)
        return unir_cajas_en_lineas(resultado or [])

    def sugerir_giro(self, img):
        """Solo Tesseract: detecta la orientación de la página (OSD)."""
        if self.nombre != "tesseract":
            return None
        from PIL import Image
        try:
            osd = self._tess.image_to_osd(Image.fromarray(img), timeout=30)
            m = re.search(r"Rotate:\s*(\d+)", osd)
            return (360 - int(m.group(1))) % 360 if m else None
        except Exception:
            return None


def unir_cajas_en_lineas(cajas):
    """RapidOCR devuelve cajas sueltas; las agrupa en renglones por su altura."""
    items = []
    for caja, texto, _conf in cajas:
        ys = [p[1] for p in caja]
        xs = [p[0] for p in caja]
        items.append(((min(ys) + max(ys)) / 2, max(ys) - min(ys), min(xs), texto))
    items.sort(key=lambda t: (t[0], t[2]))
    lineas, actual, y_ref, alto_ref = [], [], None, None
    for yc, alto, x, texto in items:
        if y_ref is not None and abs(yc - y_ref) <= max(alto, alto_ref) * 0.6:
            actual.append((x, texto))
        else:
            if actual:
                lineas.append(" ".join(t for _, t in sorted(actual)))
            actual, y_ref, alto_ref = [(x, texto)], yc, alto
    if actual:
        lineas.append(" ".join(t for _, t in sorted(actual)))
    return "\n".join(lineas)


def elegir_motor(preferido):
    if preferido in ("tesseract", "rapidocr"):
        return preferido
    # auto: Tesseract si está instalado, si no RapidOCR (solo pip)
    try:
        import pytesseract  # noqa: F401  (solo verifica que esté instalado)
        if encontrar_tesseract():
            return "tesseract"
    except ImportError:
        pass
    return "rapidocr"


# ---------------------------------------------------------------------------
# Extracción de datos
# ---------------------------------------------------------------------------

def quitar_acentos(texto):
    nfkd = unicodedata.normalize("NFKD", texto)
    return "".join(c for c in nfkd if not unicodedata.combining(c))


def limpiar_nombre(crudo):
    """Quita basura que el OCR pega después del nombre (RFC, CURP, etc.)."""
    crudo = CORTES_NOMBRE.sub("", crudo)
    crudo = re.sub(r"\s+", " ", crudo).strip(" .,-'")
    if "," not in crudo:
        return crudo
    apellidos, nombres = [x.strip() for x in crudo.split(",", 1)]
    todo_mayusculas = apellidos.isupper()
    limpio = []
    for palabra in nombres.split():
        if len(limpio) >= 4:
            break
        # En nombres escritos 'Angel Joaquin', una palabra en MAYÚSCULAS como
        # 'AFC' o 'RIDE' ya no es parte del nombre (es el RFC mal leído, etc.)
        if not todo_mayusculas and len(palabra) > 1 and palabra.isupper():
            break
        if len(palabra) == 1 and not palabra.isupper():
            break
        limpio.append(palabra)
    return f"{apellidos}, {' '.join(limpio)}" if limpio else apellidos


def nombre_a_archivo(nombre):
    """'Zamudio Delgado, Angel Joaquin' -> 'Zamudio Delgado Angel Joaquin'."""
    nombre = quitar_acentos(nombre)
    # Si el OCR pegó palabras ('ZamudioDelgado') se separan por mayúsculas
    nombre = re.sub(r"([a-z])([A-Z])", r"\1 \2", nombre)
    salida = []
    for p in re.split(r"[\s,.'-]+", nombre):
        p = re.sub(r"[^A-Za-z]", "", p)
        if p:
            p = p.capitalize()  # GARCIA -> Garcia
            if salida and p.lower() in ("de", "del", "la", "las", "los", "y"):
                p = p.lower()   # 'De la Garza', 'Pérez y Soto'
            salida.append(p)
    return " ".join(salida)


def iniciales_rfc(nombre):
    """Calcula aproximadamente las 4 letras del RFC para verificar el nombre."""
    nombre = quitar_acentos(nombre)
    if "," not in nombre:
        return None
    # Si el OCR pegó palabras (ZamudioDelgado) se separan por mayúsculas
    nombre = re.sub(r"([a-z])([A-Z])", r"\1 \2", nombre).upper()
    apellidos, nombres = nombre.split(",", 1)
    ignorar = {"DE", "DEL", "LA", "LAS", "LOS", "Y", "MC", "MAC", "VAN", "VON"}
    ap = [a for a in re.split(r"[\s.]+", apellidos) if a and a not in ignorar]
    nom = [n for n in re.split(r"[\s.]+", nombres) if n and n not in ignorar]
    if not ap or not nom:
        return None
    if len(nom) > 1 and nom[0] in ("JOSE", "MARIA", "MA", "J"):
        nom = nom[1:]
    p = ap[0]
    vocal = next((c for c in p[1:] if c in "AEIOU"), "X")
    materno = ap[1][0] if len(ap) > 1 else "X"
    return p[0] + vocal + materno + nom[0][0]


PATRON_NUMERO = re.compile(r"\bN[o0O]\s*[.,:]?\s*(\d{4,7})\b")
PATRON_SOLO_NOMBRE = re.compile(
    r"([A-Za-zÁÉÍÓÚÜÑáéíóúüñ][A-Za-zÁÉÍÓÚÜÑáéíóúüñ .'-]{2,}\s*,\s*"
    r"[A-Za-zÁÉÍÓÚÜÑáéíóúüñ][A-Za-zÁÉÍÓÚÜÑáéíóúüñ .'-]+)")
PATRON_RFC_SUELTO = re.compile(r"\b([A-ZÑ&]{4})-?\d{6}")


def buscar_rfc(texto):
    m = PATRON_RFC.search(texto) or PATRON_RFC_SUELTO.search(texto)
    return m.group(1) if m else ""


def buscar_datos(texto, flexible=False):
    texto_plano = texto.replace("|", " ")
    lineas = texto_plano.splitlines()
    # 1) Caso normal: "No. 51480 Apellidos, Nombres" en el mismo renglón
    for linea in lineas:
        m = PATRON.search(linea)
        if m:
            nombre = limpiar_nombre(m.group(2))
            if len(nombre_a_archivo(nombre)) >= 6:
                return m.group(1), nombre, buscar_rfc(texto_plano), False
    if not flexible:
        return None
    # 2) Escaneo chueco: el número y el nombre quedaron en renglones vecinos
    for i, linea in enumerate(lineas):
        mn = PATRON_SOLO_NOMBRE.search(linea)
        if not mn or ":" in linea[:mn.start()] or re.search(
                r"NOMINA|MUNICIPAL|COMISION|Expedido|Reynosa|Tamaulipas", linea, re.I):
            continue
        nombre = limpiar_nombre(mn.group(1))
        if len(nombre_a_archivo(nombre)) < 6:
            continue
        for j in (i - 1, i + 1, i - 2, i + 2):
            if 0 <= j < len(lineas) and not re.search(r"NOMINA|RECIBO|Folio", lineas[j], re.I):
                mnum = PATRON_NUMERO.search(lineas[j])
                if mnum and not mnum.group(1).startswith("0"):
                    return mnum.group(1), nombre, buscar_rfc(texto_plano), True
    return None


def renderizar(pagina, dpi):
    pix = pagina.get_pixmap(dpi=dpi, colorspace=pymupdf.csRGB, alpha=False)
    return np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.h, pix.w, 3)


# ---------------------------------------------------------------------------
# Procesamiento por archivo (se ejecuta en paralelo)
# ---------------------------------------------------------------------------

_MOTOR = None
_ULTIMO_GIRO = [GIROS[0]]  # se prueba primero el giro que funcionó la última vez


def _orden_giros(sugerido=None):
    orden = [g for g in (sugerido, _ULTIMO_GIRO[0]) if g is not None]
    return list(dict.fromkeys(orden + list(GIROS)))


def _iniciar_trabajador(nombre_motor):
    global _MOTOR
    import warnings
    warnings.filterwarnings("ignore")
    # Tesseract usa varios hilos por llamada; con varios procesos eso satura el CPU
    os.environ["OMP_THREAD_LIMIT"] = "1"
    _MOTOR = MotorOCR(nombre_motor)


def procesar_pdf(ruta):
    inicio = time.time()
    res = {"archivo": str(ruta), "numero": "", "nombre": "", "rfc": "",
           "giro": "", "error": "", "texto": "", "aproximado": False}
    try:
        with pymupdf.open(ruta) as doc:
            if doc.page_count == 0:
                raise ValueError("El PDF no tiene páginas")
            muestra = ""
            leidos = []  # textos OCR por si hay que usar la búsqueda flexible
            for n_pag in range(min(MAX_PAGINAS, doc.page_count)):
                pagina = doc[n_pag]
                # Si el PDF ya trae texto (no escaneado) se aprovecha sin OCR
                texto_pdf = pagina.get_text()
                datos = buscar_datos(texto_pdf) if texto_pdf.strip() else None
                if datos:
                    res["giro"] = "texto PDF"
                else:
                    for dpi in RESOLUCIONES:
                        img = renderizar(pagina, dpi)
                        for giro in _orden_giros(_MOTOR.sugerir_giro(img)):
                            girada = np.ascontiguousarray(np.rot90(img, k=giro // 90))
                            texto = _MOTOR.leer(girada)
                            if not muestra and texto.strip():
                                muestra = texto
                            leidos.append((texto, f"{giro}° @ {dpi}dpi"))
                            datos = buscar_datos(texto)
                            if datos:
                                res["giro"] = f"{giro}° @ {dpi}dpi"
                                _ULTIMO_GIRO[0] = giro
                                break
                        if datos:
                            break
                if not datos:
                    for texto, como in leidos:
                        datos = buscar_datos(texto, flexible=True)
                        if datos:
                            res["giro"] = como
                            break
                if datos:
                    res["numero"], res["nombre"], res["rfc"], res["aproximado"] = datos
                    break
            if not res["numero"]:
                res["texto"] = " ".join(muestra.split())[:300]
    except Exception as e:  # PDF dañado, protegido, etc.
        res["error"] = f"{type(e).__name__}: {e}"
    res["segundos"] = round(time.time() - inicio, 1)
    return res


# ---------------------------------------------------------------------------
# Bitácora en Excel
# ---------------------------------------------------------------------------

COLUMNAS = [
    ("Archivo original", 38), ("Estado", 16), ("No. empleado", 13),
    ("Nombre leído", 34), ("Archivo nuevo", 42), ("Verificación RFC", 16),
    ("Lectura", 16), ("Observaciones", 50), ("Segundos", 9),
]
COLORES = {
    "OK": "C6EFCE", "Duplicado": "FFEB9C", "Revisar": "FFEB9C",
    "No identificado": "FFC7CE", "Error": "FFC7CE",
}


def guardar_excel(ruta_xlsx, filas, carpeta_origen, carpeta_destino, motor, terminado):
    wb = Workbook()
    ws = wb.active
    ws.title = "Bitácora"
    ws.append([c for c, _ in COLUMNAS])
    for i, (_, ancho) in enumerate(COLUMNAS, 1):
        ws.column_dimensions[get_column_letter(i)].width = ancho
        celda = ws.cell(row=1, column=i)
        celda.font = Font(bold=True, color="FFFFFF")
        celda.fill = PatternFill("solid", fgColor="305496")
        celda.alignment = Alignment(horizontal="center")
    for f in filas:
        ws.append([f["archivo_rel"], f["estado"], f["numero"], f["nombre"],
                   f["nuevo"], f["verif_rfc"], f["giro"], f["obs"], f["segundos"]])
        color = COLORES.get(f["estado"])
        if color:
            ws.cell(row=ws.max_row, column=2).fill = PatternFill("solid", fgColor=color)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    r = wb.create_sheet("Resumen", 0)
    conteo = {}
    for f in filas:
        conteo[f["estado"]] = conteo.get(f["estado"], 0) + 1
    datos = [
        ("Fecha", datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("Carpeta de origen", str(carpeta_origen)),
        ("Carpeta de destino", str(carpeta_destino)),
        ("Motor OCR", motor),
        ("Estado del proceso", "Terminado" if terminado else "En proceso (guardado parcial)"),
        ("", ""),
        ("Total de PDF procesados", len(filas)),
        ("Renombrados correctamente (OK)", conteo.get("OK", 0)),
        ("Renombrados, pero conviene revisar (Revisar)", conteo.get("Revisar", 0)),
        ("Renombrados con número repetido (Duplicado, se agregó (2), (3)...)", conteo.get("Duplicado", 0)),
        ("No identificados (revisar a mano)", conteo.get("No identificado", 0)),
        ("Con error al abrir", conteo.get("Error", 0)),
        ("", ""),
        ("Nota", "Los no identificados y con error se copiaron a la subcarpeta "
                 "_REVISAR_MANUALMENTE con su nombre original."),
    ]
    for fila in datos:
        r.append(list(fila))
    r.column_dimensions["A"].width = 46
    r.column_dimensions["B"].width = 70
    for fila in r.iter_rows(min_col=1, max_col=1):
        fila[0].font = Font(bold=True)

    temporal = ruta_xlsx.with_suffix(".tmp.xlsx")
    wb.save(temporal)
    try:
        os.replace(temporal, ruta_xlsx)
    except PermissionError:
        # El Excel está abierto: se guarda con otro nombre para no perder nada
        alterno = ruta_xlsx.with_name(f"{ruta_xlsx.stem}_{datetime.now():%H%M%S}.xlsx")
        os.replace(temporal, alterno)
        print(f"\n  (La bitácora estaba abierta en Excel; se guardó como {alterno.name})")


# ---------------------------------------------------------------------------
# Programa principal
# ---------------------------------------------------------------------------

def ruta_libre(carpeta, base):
    """Evita sobrescribir: base.pdf, base (2).pdf, base (3).pdf ..."""
    destino = carpeta / f"{base}.pdf"
    n = 2
    while destino.exists():
        destino = carpeta / f"{base} ({n}).pdf"
        n += 1
    return destino


def pedir_carpetas(origen=None, destino=None):
    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox
    except ImportError:
        origen = origen or input("Carpeta con los PDF escaneados: ").strip().strip('"')
        destino = destino or input("Carpeta nueva para los renombrados: ").strip().strip('"')
        return origen, destino
    raiz = tk.Tk()
    raiz.withdraw()
    raiz.attributes("-topmost", True)
    if not origen:
        messagebox.showinfo("Renombrar nóminas",
                            "1) Elige la carpeta donde están los PDF escaneados.", parent=raiz)
        origen = filedialog.askdirectory(title="Carpeta con los PDF escaneados", parent=raiz)
        if not origen:
            sys.exit("No se eligió carpeta de origen.")
    if not destino:
        messagebox.showinfo("Renombrar nóminas",
                            "2) Elige (o crea) una carpeta VACÍA donde se guardarán "
                            "las copias renombradas y la bitácora.", parent=raiz)
        destino = filedialog.askdirectory(title="Carpeta nueva para los renombrados",
                                          parent=raiz)
        if not destino:
            sys.exit("No se eligió carpeta de destino.")
    raiz.destroy()
    return origen, destino


def main():
    ap = argparse.ArgumentParser(
        description="Renombra nóminas escaneadas (PDF) como 'NoEmpleado Apellidos Nombres.pdf'")
    ap.add_argument("origen", nargs="?", help="Carpeta con los PDF escaneados")
    ap.add_argument("destino", nargs="?",
                    help="Carpeta nueva donde se guardarán las copias renombradas")
    ap.add_argument("--motor", choices=["auto", "rapidocr", "tesseract"], default="auto")
    ap.add_argument("--procesos", type=int, default=max(1, min(4, (os.cpu_count() or 2) - 1)),
                    help="PDF que se leen al mismo tiempo (por defecto según tu PC)")
    ap.add_argument("--prueba", type=int, default=0,
                    help="Procesar solo los primeros N archivos (para probar)")
    ap.add_argument("--subcarpetas", action="store_true",
                    help="Buscar PDF también dentro de subcarpetas")
    args = ap.parse_args()

    if not args.origen or not args.destino:
        # Se abrió con doble clic: se piden las carpetas con ventanas
        args.origen, args.destino = pedir_carpetas(args.origen, args.destino)

    origen = Path(args.origen).expanduser().resolve()
    destino = Path(args.destino).expanduser().resolve()
    if not origen.is_dir():
        sys.exit(f"No existe la carpeta de origen: {origen}")
    if destino == origen or origen in destino.parents:
        sys.exit("La carpeta de destino debe ser distinta y estar fuera de la de origen.")
    destino.mkdir(parents=True, exist_ok=True)
    revisar = destino / "_REVISAR_MANUALMENTE"

    patron = "**/*" if args.subcarpetas else "*"
    pdfs = sorted(p for p in origen.glob(patron)
                  if p.is_file() and p.suffix.lower() == ".pdf")
    if args.prueba:
        pdfs = pdfs[:args.prueba]
    if not pdfs:
        sys.exit("No se encontraron archivos PDF en la carpeta de origen.")

    motor = elegir_motor(args.motor)
    if motor == "tesseract" and not encontrar_tesseract():
        sys.exit("Elegiste --motor tesseract pero no se encontró tesseract.exe instalado.")
    xlsx = destino / "bitacora_nominas.xlsx"

    print(f"PDF encontrados : {len(pdfs)}")
    print(f"Motor OCR       : {motor}   | procesos en paralelo: {args.procesos}")
    print(f"Destino         : {destino}\n")

    filas, vistos = [], {}
    t0 = time.time()
    with ProcessPoolExecutor(max_workers=args.procesos, initializer=_iniciar_trabajador,
                             initargs=(motor,)) as pool:
        # map() lee en paralelo pero entrega los resultados en orden alfabético,
        # así el numerado de duplicados (2), (3)... siempre sale igual.
        for i, (ruta, r) in enumerate(zip(pdfs, pool.map(procesar_pdf, pdfs, chunksize=1)), 1):
            fila = {**r, "archivo_rel": str(ruta.relative_to(origen)),
                    "nuevo": "", "verif_rfc": "", "obs": ""}

            if r["error"]:
                fila["estado"] = "Error"
                fila["obs"] = r["error"]
                revisar.mkdir(exist_ok=True)
                shutil.copy2(ruta, ruta_libre(revisar, ruta.stem))
            elif not r["numero"]:
                fila["estado"] = "No identificado"
                fila["obs"] = ("No se encontró 'No.' + nombre. Texto leído: " + r["texto"]
                               if r["texto"] else "No se pudo leer texto (¿página en blanco o muy borrosa?)")
                revisar.mkdir(exist_ok=True)
                shutil.copy2(ruta, ruta_libre(revisar, ruta.stem))
            else:
                base = f"{r['numero']} {nombre_a_archivo(r['nombre'])}"
                nuevo = ruta_libre(destino, base)
                shutil.copy2(ruta, nuevo)
                fila["nuevo"] = nuevo.name
                fila["estado"] = "OK"
                esperado = iniciales_rfc(r["nombre"])
                if not r["rfc"]:
                    fila["verif_rfc"] = "Sin RFC legible"
                if r["rfc"] and esperado:
                    if r["rfc"] == esperado:
                        fila["verif_rfc"] = "Coincide"
                    else:
                        fila["verif_rfc"] = f"No coincide ({r['rfc']})"
                        fila["estado"] = "Revisar"
                        fila["obs"] = (f"El RFC empieza con {r['rfc']} y el nombre leído daría "
                                       f"{esperado}. Puede ser error de OCR en el nombre.")
                if r.get("aproximado"):
                    fila["estado"] = "Revisar"
                    fila["obs"] = ("Número y nombre no venían en el mismo renglón (escaneo "
                                   "chueco o borroso); confirmar. " + fila["obs"]).strip()
                if r["numero"] in vistos:
                    if fila["estado"] == "OK":
                        fila["estado"] = "Duplicado"
                    fila["obs"] = (f"No. {r['numero']} ya apareció en: {vistos[r['numero']]}. "
                                   + fila["obs"]).strip()
                vistos.setdefault(r["numero"], fila["archivo_rel"])
            filas.append(fila)

            transcurrido = time.time() - t0
            restante = transcurrido / i * (len(pdfs) - i)
            print(f"[{i}/{len(pdfs)}] {fila['estado']:<15} {fila['archivo_rel']} -> "
                  f"{fila['nuevo'] or '-'}   (faltan ~{restante/60:.0f} min)")
            if i % 50 == 0:
                guardar_excel(xlsx, filas, origen, destino, motor, terminado=False)

    filas.sort(key=lambda f: (f["estado"] == "OK", f["archivo_rel"]))  # problemas arriba
    guardar_excel(xlsx, filas, origen, destino, motor, terminado=True)

    conteo = {}
    for f in filas:
        conteo[f["estado"]] = conteo.get(f["estado"], 0) + 1
    print("\n=== Resumen ===")
    for estado, n in sorted(conteo.items()):
        print(f"  {estado:<16} {n}")
    print(f"  Tiempo total     {(time.time() - t0)/60:.1f} min")
    print(f"\nBitácora: {xlsx}")


if __name__ == "__main__":
    mp.freeze_support()  # necesario en Windows / .exe
    doble_clic = getattr(sys, "frozen", False) and len(sys.argv) == 1
    try:
        main()
    except SystemExit as e:
        if e.code not in (None, 0):
            print(f"\n{e.code}")
    except Exception:
        import traceback
        traceback.print_exc()
    if doble_clic:
        input("\nPresiona Enter para cerrar esta ventana...")
