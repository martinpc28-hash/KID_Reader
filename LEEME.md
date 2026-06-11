# Ficha de Alta de Producto — rellenado automático

Con el **ISIN** y el **PDF del KID**, genera una copia de la ficha ya rellena,
sin tocar la plantilla original.

## Estructura de carpetas

El proyecto vive en la carpeta `Automatizacion fichas`:

- `rellenar_ficha.py` — el programa (interfaz gráfica)
- `config_fuentes.json` — configuración (opcional)
- `instalar_dependencias.py` — instalador (doble clic, solo la primera vez)
- `LEEME.md` — esta guía

La plantilla `Ficha Alta de Activos.xlsx` puede estar **en esta misma carpeta o en la
carpeta superior** (`Fichas Activos`): el programa la busca en ambos sitios. El nombre
del archivo debe ser exactamente `Ficha Alta de Activos.xlsx`.

## Instalación (una sola vez)

Doble clic en `instalar_dependencias.py`. O en PowerShell:

```
python -m pip install pdfplumber openpyxl requests
```

*(Opcional)* para arrastrar y soltar los PDF: `pip install tkinterdnd2`.
No hace falta navegador: los datos online se leen directamente de Finect.

## Uso

Doble clic en `rellenar_ficha.py`. En la ventana:

1. Escribe el **ISIN**.
2. **KID (PDF)** — obligatorio.
3. **Factsheet (PDF)** — opcional; de él se saca sobre todo el patrimonio (AUM).
4. **Prospectus / otros (PDF)** — opcional; para el mercado objetivo negativo.
5. Deja marcado *"si falta algún dato, buscarlo en Finect"*.
6. Pulsa **Generar ficha**.

La ficha se guarda automáticamente en la carpeta **`Fichas generadas`** (dentro de
`Fichas Activos`, se crea sola la primera vez), con el nombre
`Ficha <ISIN> <fecha>.xlsx`. El panel inferior muestra en vivo qué se va extrayendo,
y al terminar te ofrece abrir el archivo.

Por línea de comandos:

```
python rellenar_ficha.py --isin IE00BGHQ0G80 --kid "C:/KID.pdf"
python rellenar_ficha.py --isin IE00BGHQ0G80 --kid "C:/KID.pdf" --factsheet "C:/FS.pdf" --prospectus "C:/folleto.pdf"
```

## Qué rellena

**Del KID** (lo más fiable; soporta KID PRIIP y KIID, en español e inglés):

- Identificación: gestora, divisa, benchmark, fecha, réplica (física/sintética).
- Caracterización: tipo de activo, complejidad MiFID II, coste/TER, riesgo (SRI), liquidez.
- **Mercado objetivo positivo** (sección 3): tipo de cliente, conocimientos,
  pérdida máxima asumible, tolerancia al riesgo, objetivo de inversión y horizonte.
  Se extrae del apartado *"inversor minorista al que va dirigido"*.

**Patrimonio (AUM):** del factsheet (si lo subes) o de **Finect** (por ISIN, vía
`finect.com/fondos-inversion/{ISIN}-x`). **Domicilio:** del prefijo del ISIN.

**Mercado objetivo negativo** (sección 4): del folleto/otros, si lo subes.

Lo que no se encuentre queda como `[REVISAR]` para completarlo a mano.

## Notas

- **Morningstar y justETF bloquean el acceso automatizado**; por eso la fuente online
  es Finect, que sí responde.
- El programa **nunca modifica tu plantilla**: siempre crea un archivo nuevo.
- Si algún campo sale como `[REVISAR]` aunque exista en el documento, mándame ese KID
  y afino el patrón para esa gestora.
