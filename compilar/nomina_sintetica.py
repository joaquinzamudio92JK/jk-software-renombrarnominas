# Genera nóminas de prueba FICTICIAS (sin datos reales) para probar el .exe
import sys
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont
import pymupdf

def fuente(tam):
    for f in ("arial.ttf", "DejaVuSans.ttf", "C:/Windows/Fonts/arial.ttf"):
        try:
            return ImageFont.truetype(f, tam)
        except OSError:
            pass
    return ImageFont.load_default(size=tam)

def crear(ruta, numero, nombre, rfc, giro):
    img = Image.new("L", (1650, 1170), 255)
    d = ImageDraw.Draw(img)
    d.text((60, 40), "COMISION MUNICIPAL DE AGUA POTABLE Y ALCANTARILLADO", font=fuente(40), fill=0)
    d.text((1200, 110), "RECIBO DE NOMINA No. 0406", font=fuente(26), fill=0)
    d.text((60, 200), f"No. {numero}   {nombre}        R.F.C. {rfc}-900101-AB1", font=fuente(30), fill=0)
    d.text((60, 260), "Turno 1o Diario   Percepciones        Deducciones", font=fuente(26), fill=0)
    for i, c in enumerate(["1 Percep. Normal 2,474.35", "4 Dia de Descanso 989.74", "9 Premio Asistencia 207.85"]):
        d.text((60, 330 + i * 45), c, font=fuente(26), fill=0)
    img = img.rotate(giro, expand=True, fillcolor=255)
    doc = pymupdf.open()
    pag = doc.new_page(width=595, height=842)
    import io
    b = io.BytesIO(); img.convert("RGB").save(b, "JPEG", quality=70)
    pag.insert_image(pag.rect, stream=b.getvalue())
    doc.save(ruta)

if __name__ == "__main__":
    out = Path(sys.argv[1]); out.mkdir(parents=True, exist_ok=True)
    crear(out / "a.pdf", "51479", "Escobar Garcia, Mariela", "EOGM", -90)
    crear(out / "b.pdf", "60012", "De la Garza Perez, Juan Carlos", "GAPJ", 90)
    print("ok")
