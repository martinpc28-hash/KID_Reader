# Ficha de Alta de Producto — Automatización

Herramienta de escritorio que genera automáticamente la **Ficha de Alta de Producto**
(política de gobernanza de productos, MiFID II) de un fondo o ETF a partir de su
**ISIN** y su **KID (PDF)**. Pensada para equipos de análisis/inversiones que dan de
alta activos de forma recurrente.

## Qué hace

Con solo el ISIN y el KID, rellena una copia de la plantilla `Ficha Alta de Activos.xlsx`
y la guarda en `Fichas generadas`, sin tocar la plantilla original.

**Del KID** (soporta KID PRIIP y KIID UCITS, en español e inglés):

- Identificación: gestora, divisa, benchmark, fecha de lanzamiento, réplica (física/sintética/híbrida).
- Caracterización: tipo de activo, complejidad MiFID II, coste/TER, riesgo (SRI), liquidez.
- Clasificación ESG (SFDR): artículo 6, 8 o 9.
- Mercado objetivo positivo: tipo de cliente, conocimientos, pérdida máxima asumible,
  tolerancia, objetivo de inversión y horizonte.
- Mercado objetivo negativo: derivado por inversión del positivo (criterio ESMA).

**Online por ISIN (Finect)**, sin navegador, como fuente primaria o de respaldo:

- Nombre del activo, benchmark, patrimonio (AUM), fecha de inicio, TER y SRI.

**Opcional:** PDF de *factsheet* (para el AUM) y de *prospectus/otros* (mercado objetivo negativo).

## Características

- Interfaz gráfica sencilla con registro en vivo y barra de progreso.
- **Localiza cada campo por su etiqueta**, no por una celda fija: añadir, mover o
  renombrar filas en la plantilla no rompe nada.
- Los campos que no se obtienen se marcan como `[REVISAR]`.
- Nunca modifica la plantilla; siempre crea un archivo nuevo.

## Requisitos

```
pip install pdfplumber openpyxl requests
```

(Opcional, para arrastrar y soltar los PDF: `pip install tkinterdnd2`.)

## Uso

```
python rellenar_ficha.py
```

Escribe el ISIN, selecciona el KID (y, si quieres, factsheet/prospectus) y pulsa
**Generar ficha**. También por línea de comandos:

```
python rellenar_ficha.py --isin LU0892275263 --kid "C:/ruta/KID.pdf"
python rellenar_ficha.py --isin LU0892275263 --kid "C:/KID.pdf" --factsheet "C:/FS.pdf" --prospectus "C:/folleto.pdf"
```

## Estructura

```
Fichas Activos/
├─ Ficha Alta de Activos.xlsx        # plantilla base
├─ Fichas generadas/                 # salida (se crea sola)
└─ Automatizacion fichas/
   ├─ rellenar_ficha.py              # programa principal
   ├─ config_fuentes.json            # configuración
   ├─ instalar_dependencias.py       # instalador (primera vez)
   ├─ LEEME.md                       # guía de uso (español)
   └─ README.md
```

## Aviso

La herramienta genera una **propuesta** de ficha que debe revisar y validar el Comité
de Inversiones. Los datos online dependen de su disponibilidad en Finect. Morningstar y
justETF bloquean el acceso automatizado, por lo que no se utilizan como fuente.

## Tecnologías

Python · pdfplumber · openpyxl · requests · tkinter
