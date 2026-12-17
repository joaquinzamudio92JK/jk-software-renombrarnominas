# Renombrar nóminas escaneadas (Windows)

El programa lee cada PDF de una carpeta, busca el renglón **"No. 51480 Zamudio Delgado, Angel Joaquin"**
y guarda una **copia** en otra carpeta con el nombre `51480 Zamudio Delgado Angel Joaquin.pdf`.
Tus archivos originales nunca se tocan.

## Opción fácil: el .exe (no requiere instalar nada)

Descarga `RenombrarNominas-Windows.zip` desde la sección **Releases** del repositorio,
descomprímelo y haz doble clic en `RenombrarNominas.exe`. Te pedirá la carpeta de los PDF y la
carpeta de destino. Las instrucciones están en `LEEME.txt` dentro del .zip.

Lo que sigue es solo para correrlo como script de Python.

## 1. Instalar (solo la primera vez)

1. **Python 3.10 o más nuevo**: descárgalo de https://www.python.org/downloads/ y al instalar
   marca la casilla **"Add python.exe to PATH"**.
2. **Tesseract OCR** (recomendado, es más rápido y preciso):
   - Descarga el instalador para Windows desde https://github.com/UB-Mannheim/tesseract/wiki
     (archivo `tesseract-ocr-w64-setup-....exe`).
   - En el instalador, en *Additional language data*, marca **Spanish**.
   - Deja la ruta por defecto (`C:\Program Files\Tesseract-OCR`). El programa la encuentra solo.
   - Si no puedes instalarlo (por permisos de tu PC), sáltate este paso: el programa usará
     RapidOCR, que se instala solo con pip, aunque es unas 4 a 5 veces más lento.
3. Pon `renombrar_nominas.py` y `requirements.txt` en una carpeta, abre **Símbolo del sistema**
   (cmd) en esa carpeta y ejecuta:

   ```
   pip install -r requirements.txt
   ```

## 2. Usarlo

Primero haz una prueba con 20 archivos:

```
python renombrar_nominas.py "C:\Nominas\Escaneadas" "C:\Nominas\Renombradas" --prueba 20
```

Revisa la carpeta de salida y la bitácora. Si todo está bien, corre la carpeta completa:

```
python renombrar_nominas.py "C:\Nominas\Escaneadas" "C:\Nominas\Renombradas"
```

- La primera ruta es la carpeta con los PDF; la segunda es una carpeta **nueva** (se crea sola).
- Pon las rutas entre comillas si tienen espacios.
- En pantalla verás el avance y el tiempo estimado que falta.

Opciones:

| Opción | Para qué sirve |
|---|---|
| `--prueba 20` | Procesa solo los primeros 20 archivos |
| `--procesos 4` | Cuántos PDF lee al mismo tiempo (por defecto se ajusta a tu PC) |
| `--motor rapidocr` | Forzar RapidOCR (si no tienes Tesseract) |
| `--motor tesseract` | Forzar Tesseract |
| `--subcarpetas` | Buscar PDF también dentro de subcarpetas |

**Tiempo aproximado**: con Tesseract, unos 3 segundos por archivo por proceso.
2000 nóminas tardan entre 30 y 45 minutos en una PC normal. Con RapidOCR, alrededor de 2 horas.

## 3. Qué obtienes

```
C:\Nominas\Renombradas\
    51479 Escobar Garcia Mariela.pdf
    51480 Zamudio Delgado Angel Joaquin.pdf
    51480 Zamudio Delgado Angel Joaquin (2).pdf   <- mismo No. en otro archivo
    bitacora_nominas.xlsx
    _REVISAR_MANUALMENTE\                       <- los que no pudo leer (con su nombre original)
```

La **bitácora** (`bitacora_nominas.xlsx`) tiene dos hojas:

- **Resumen**: cuántos salieron bien, cuántos hay que revisar, etc.
- **Bitácora**: un renglón por archivo, con los problemas hasta arriba y filtros en cada columna.

Significado de la columna **Estado**:

| Estado | Qué significa | Qué hacer |
|---|---|---|
| OK | Se leyó el número y el nombre, y coinciden con el RFC | Nada |
| Duplicado | Ese No. de empleado ya había salido en otro PDF. Se guardó con `(2)`, `(3)`... | Normal si son nóminas de distintas semanas; si no, revisar |
| Revisar | Se renombró, pero el nombre no cuadra con el RFC o la lectura fue aproximada | Abrir el PDF y confirmar el nombre |
| No identificado | No encontró "No." y nombre (hoja en blanco, muy borrosa, otro formato) | Está en `_REVISAR_MANUALMENTE`; renombrarlo a mano |
| Error | El PDF está dañado o protegido | Está en `_REVISAR_MANUALMENTE` |

La columna **Verificación RFC** compara las iniciales del nombre leído con las 4 letras del RFC
(por ejemplo ZADA = **Za**mudio **D**elgado **A**ngel). Sirve para detectar letras mal leídas.

## Compilar el .exe

Cada vez que se sube un cambio a la rama `main`, GitHub Actions compila el .exe en Windows
(con Tesseract y el idioma español incluidos), lo prueba con nóminas ficticias y lo publica
en **Releases**. La receta está en `.github/workflows/build-windows.yml`.

## Notas

- Si cierras el programa a la mitad, la bitácora se va guardando cada 50 archivos.
  Al volver a correrlo, usa una carpeta de destino nueva (o vacía) para no mezclar resultados.
- Si tienes la bitácora abierta en Excel al terminar, el programa la guarda con otro nombre.
- Los acentos y la ñ se quitan del nombre del archivo (Peña → Pena) para evitar problemas en Windows.
