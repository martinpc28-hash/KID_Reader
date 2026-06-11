# -*- coding: utf-8 -*-
"""
FICHA DE ALTA DE PRODUCTO - Addenda Capital A.V.
Rellenado automático a partir del ISIN y el KID (PDF).

Fuentes (por prioridad):
  1. KID (PDF)         -> identificación, caracterización y mercado objetivo positivo.
  2. Factsheet (PDF)   -> opcional; sobre todo el patrimonio (AUM) y huecos.
  3. Prospectus/otros  -> opcional; mercado objetivo negativo.
  4. Finect (online)   -> cualquier dato que falte (AUM, fecha, benchmark...).
  +  Domicilio: deducido del prefijo del ISIN.

Los campos de la ficha se localizan por su ETIQUETA (columna B), no por una celda
fija, de modo que añadir, mover o renombrar filas en la plantilla no rompe nada.

Genera una copia de "Ficha Alta de Activos.xlsx" rellena, sin tocar la plantilla.
Lo que no se obtiene se marca con [REVISAR].

Requisitos:  pip install pdfplumber openpyxl requests
"""

import os
import re
import json
import html as _html
import argparse
import datetime as dt

try:
    import pdfplumber
except ImportError:
    pdfplumber = None
try:
    import requests
except ImportError:
    requests = None

from openpyxl import load_workbook

AQUI = os.path.dirname(os.path.abspath(__file__))


def _buscar_plantilla():
    """Busca la plantilla en la carpeta del script o en la carpeta superior,
    para que funcione esté la plantilla junto al script o un nivel por encima."""
    nombre = "Ficha Alta de Activos.xlsx"
    for base in (AQUI, os.path.dirname(AQUI), os.getcwd()):
        ruta = os.path.join(base, nombre)
        if os.path.exists(ruta):
            return ruta
    return os.path.join(AQUI, nombre)


PLANTILLA = _buscar_plantilla()
CONFIG = os.path.join(AQUI, "config_fuentes.json")
REVISAR = "[REVISAR]"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/124.0 Safari/537.36")

PAIS_ISIN = {
    "LU": "Luxemburgo", "IE": "Irlanda", "ES": "España", "FR": "Francia",
    "DE": "Alemania", "NL": "Países Bajos", "GB": "Reino Unido", "US": "Estados Unidos",
    "AT": "Austria", "BE": "Bélgica", "IT": "Italia", "PT": "Portugal",
    "CH": "Suiza", "JE": "Jersey", "GG": "Guernsey", "KY": "Islas Caimán",
    "FI": "Finlandia", "SE": "Suecia", "DK": "Dinamarca", "NO": "Noruega",
}
DIV_MAP = {"dollar": "USD", "dólar": "USD", "dolar": "USD", "euro": "EUR",
           "sterling": "GBP", "libra": "GBP", "franc": "CHF", "yen": "JPY"}


def _noop(*a, **k):
    pass


def _buscar(patrones, texto, grupo=1, flags=re.IGNORECASE):
    for pat in patrones:
        m = re.search(pat, texto, flags)
        if m:
            return m.group(grupo).strip()
    return None


def _tolerancia_por_sri(sri_str):
    if not sri_str:
        return None
    m = re.search(r"(\d)", sri_str)
    if not m:
        return None
    n = int(m.group(1))
    return ("Conservador" if n <= 2 else "Moderado" if n <= 4
            else "Decidido" if n == 5 else "Agresivo")


# =========================================================================
#  1 · LECTURA Y PARSEO DEL KID
# =========================================================================
def leer_texto_pdf(ruta_pdf):
    if pdfplumber is None:
        raise RuntimeError("Falta pdfplumber. Instala: pip install pdfplumber")
    paginas = []
    with pdfplumber.open(ruta_pdf) as pdf:
        for p in pdf.pages:
            paginas.append(p.extract_text() or "")
    return "\n".join(paginas)


def parsear_kid(texto):
    """Extrae los campos del KID. Soporta KID PRIIP y KIID UCITS, en ES e EN."""
    t = re.sub(r"[ \t]+", " ", texto)
    tl = t.lower()
    d = {}

    # --- Nombre del producto ---
    d["nombre"] = _buscar([
        r"\bProduct\s+([A-Z][^\n]{5,90}?)\s+ISIN",
        r"\bProducto\s+([A-Z][^\n]{5,90})",
        r"\bProduct\s+([A-Z][^\n]{5,90})",
    ], t)

    # --- Gestora / Productor ---
    d["gestora"] = _buscar([
        r"La sociedad gestora es\s+([A-Z][^\n(,]{3,70})",
        r"sociedad gestora[,:\s]+([A-Z][^\n(,]{3,70})",
        r"(?:This Fund is managed by|managed by|gestionad[oa] por)\s+([A-Z][^\n,]{3,70})",
        r"Productor\s*[:]\s*([A-Z0-9][^\n]{3,80})",
        r"PRIIP\s+manufacturer\s*[:]?\s*([A-Z0-9][^\n]{3,80})",
        r"Gestora\s*[:]\s*([A-Z0-9][^\n]{3,80})",
    ], t)

    # --- Divisa ---
    div = _buscar([
        r"moneda de(?:l subfondo| este producto) es (?:el |la )?([A-Z]{3})",
        r"divisa (?:base|del fondo)?[:\s]*([A-Z]{3})",
        r"(?:base currency|moneda base)[:\s]*([A-Za-z.\s]{3,20})",
        r"currency of (?:the|this) (?:product|fund) is (?:the )?([A-Z]{3})",
        r"\b(EUR|USD|GBP|CHF|JPY|SEK|DKK|NOK)\b",
    ], t)
    if div and len(div) > 3:
        for kk, vv in DIV_MAP.items():
            if kk in div.lower():
                div = vv
                break
    d["divisa"] = div

    # --- SRI / SRRI ---
    sri = _buscar([
        r"clase de riesgo (\d)\b",
        r"categor[íi]a de riesgo (\d)\b",
        r"risk class (\d)\b",
        r"classified (?:this product )?as (\d)\s*out of\s*7",
        r"ranked at (\d)",
        r"clasificad[oa][^\d]{0,25}(\d)\b",
        r"\b([1-7])\s*(?:out of|/|de)\s*7",
    ], t)
    d["sri"] = f"{sri} / 7" if sri else None

    # --- Coste total / TER (gastos corrientes; NO costes de operación ni RIY) ---
    coste = _buscar([
        r"(?:Gastos corrientes|Ongoing charges?)\s*[:\s]*([\d.,]+)\s*%",
        r"\bTER\b[^%\n]{0,30}?(\d+[.,]\d+)\s*%",
        r"(?:total expense ratio|ratio de gastos totales)[^%\n]{0,30}?(\d+[.,]\d+)\s*%",
        r"Comisiones? de\s+gesti[óo]n y otros costes[^%]{0,70}?(\d+[.,]\d+)\s*%",
        r"Comisi[óo]n(?:es)? de gesti[óo]n\s*[:\s]*([\d.,]+)\s*%",
    ], t)
    d["coste"] = coste.replace(".", ",") if coste else None

    # --- Horizonte / periodo recomendado ---
    anios = _buscar([
        r"[Pp]er[íi]odo de mantenimiento recomendado[:\s]*(?:de\s*)?(\d+)\s*a[ñn]os",
        r"recommended holding period[:\s]*(\d+)\s*years?",
        r"withdraw (?:their|your) money within (\d+)\s*years",
        r"horizonte de inversi[óo]n a medio plazo \((cinco|\d+)",
        r"horizonte (?:de inversi[óo]n|temporal)[^.\n]{0,30}?(\d+)\s*a[ñn]os",
    ], t)
    if anios and not anios.isdigit():
        anios = "5"  # "a medio plazo (cinco años)"
    d["anios_horizonte"] = int(anios) if (anios and anios.isdigit()) else None

    # --- Tipo de activo ---
    # Inmobiliario/REITs e infraestructura cotizada se clasifican como Renta Variable
    # (son acciones). "Alternativo" se reserva a estrategias alternativas reales.
    if re.search(r"materias primas|\bcommodit|retorno absoluto|absolute return|market neutral|long/short|hedge fund|capital riesgo|private equity|managed futures", tl):
        d["tipo_activo"] = "Alternativo"
    elif re.search(r"fondo monetario|money market fund|fondo del mercado monetario|\bfmm\b", tl):
        d["tipo_activo"] = "Monetario"
    elif re.search(r"producto estructurad|structured product", tl):
        d["tipo_activo"] = "Estructurado"
    elif re.search(r"renta fija|bonos|deuda|fixed income|\bbond", tl) and re.search(r"renta variable|acciones|equit|\bstock|shares", tl):
        d["tipo_activo"] = "Mixto"
    elif re.search(r"renta fija|bonos|deuda|fixed income|\bbond", tl):
        d["tipo_activo"] = "Renta Fija"
    elif re.search(r"renta variable|\bacciones\b|equit|\bstock|shares", tl):
        d["tipo_activo"] = "Renta Variable"
    else:
        d["tipo_activo"] = None

    # --- Complejidad MiFID II ---
    # Los UCITS/OICVM son NO complejos aunque usen derivados para cobertura;
    # solo se marca Complejo en productos estructurados, apalancados o no-UCITS.
    if d["tipo_activo"] == "Estructurado" or re.search(
            r"producto complejo|complex product|producto estructurad|structured product|"
            r"apalancad|leveraged|inverse etf|non-ucits|no ucits|contingent convertible|\bcoco\b", tl):
        d["complejidad"] = "Complejo"
    else:
        d["complejidad"] = "No complejo"

    # --- Benchmark / índice de referencia ---
    # Se busca sobre el texto con los saltos de línea unidos, porque en el PDF el
    # nombre del índice suele partirse en dos renglones.
    tn = re.sub(r"\s+", " ", texto)
    bm = _buscar([
        r"(?:Benchmark|[ÍI]ndice de referencia|Reference (?:index|benchmark))\s*[:\-]?\s*([A-Z][^.()]{3,70}?Index)",
        r"(?:Benchmark|[ÍI]ndice de referencia|Reference (?:index|benchmark))\s*[:\-]?\s*([A-Z][^.()]{3,70})",
        r"r[ée]pli\w+ el rendimiento del [íi]ndice\s+([A-Z0-9][^.()]{3,60})",
        r"(?:outperform|replicate|track(?:s|ing)?)\s+the\s+([A-Z][^.()]{4,70}?Index)",
        r"(?:with )?reference to the\s+([A-Z][^.()]{4,70}?Index)",
        r"del? [íi]ndice\s+([A-Z][^.()]{4,60})",
    ], tn)
    if bm:
        bm = re.sub(r"^(Name|Nombre|el|the)\s+", "", bm, flags=re.IGNORECASE).strip(" .:-")
    d["benchmark"] = bm or None

    # --- Fecha de lanzamiento ---
    d["fecha_lanzamiento"] = _buscar([
        r"launched on\s+([0-9]{1,2}\s+\w+\s+\d{4})",
        r"was launched on\s+([^.\n]{4,30}?\d{4})",
        r"se (?:constituy[óo]|lanz[óo]) el\s+(\d{1,2}[/.]\d{1,2}[/.]\d{4})",
        r"fecha de (?:lanzamiento|inicio)[:\s]+([^\n]{4,30}?\d{4})",
    ], t)

    # --- Tipo de réplica ---
    # Réplica: por defecto FÍSICA; solo Sintética/Híbrida si se indica expresamente.
    if re.search(r"r[ée]plica sint[ée]tica|replicaci[óo]n sint[ée]tica|synthetic(?:ally)? replicat|synthetic replication|swap[- ]based|basada en (?:un )?swap", tl):
        d["tipo_replica"] = "Sintética"
    elif re.search(r"r[ée]plica h[íi]brida|replicaci[óo]n h[íi]brida|hybrid replication", tl):
        d["tipo_replica"] = "Híbrida"
    else:
        d["tipo_replica"] = "Física"

    # --- Liquidez ---
    if re.search(r"todos los d[íi]as de valoraci[óo]n|reembolsarse (?:todos los d[íi]as|diariamente)|daily|cada d[íi]a h[áa]bil", tl):
        d["liquidez"] = "Diaria"
    else:
        d["liquidez"] = None

    # --- Mercado objetivo positivo (apartado "inversor al que va dirigido") ---
    d["tipo_cliente"] = ("Minorista" if re.search(r"clientes? minorista|inversor(?:es)? minorista|retail client", tl)
                         else "Profesional" if re.search(r"cliente[s]? profesional|professional client", tl)
                         else "Contraparte elegible" if re.search(r"contraparte[s]? elegible|eligible counterpart", tl)
                         else None)
    con = ("Avanzado" if re.search(r"conocimientos?[^.\n]{0,30}avanzad|advanced knowledge", tl)
           else "Informado" if re.search(r"conocimientos?[^.\n]{0,30}(informad|medio)|informed investor", tl)
           else "Básico" if re.search(r"conocimientos?[^.\n]{0,30}b[áa]sic|basic knowledge", tl)
           else None)
    if con is None:
        # Por defecto Básico; si es complejo se deja sin marcar (elegir Informado/Avanzado a mano)
        con = None if d.get("complejidad") == "Complejo" else "Básico"
    d["conocimientos"] = con
    if re.search(r"superiores? al (capital |importe )?invertid|exceed[^.\n]{0,30}invested", tl):
        d["perdida_max"] = "Superiores al invertido"
    elif re.search(r"(?:hasta la |la )?cantidad total invertida|totalidad de (?:su|la) inversi|p[ée]rdida total|lose all|total invertid", tl):
        d["perdida_max"] = "Total invertido"
    elif re.search(r"p[ée]rdidas? (?:limitad|parcial)|limited loss", tl):
        d["perdida_max"] = "Limitadas"
    elif re.search(r"sin p[ée]rdidas|capital (?:garantiz|protegid)|no loss", tl):
        d["perdida_max"] = "Sin pérdidas"
    else:
        d["perdida_max"] = "Total invertido"  # por defecto en fondos no garantizados
    if re.search(r"crecimiento|acumulaci[óo]n (?:general )?de capital|growth|capital appreciation", tl):
        d["objetivo_inversion"] = "Crecimiento"
    elif re.search(r"\brentas?\b|\bincome\b|distribuci[óo]n de (?:rentas|dividend)", tl):
        d["objetivo_inversion"] = "Rentas"
    elif re.search(r"preservaci[óo]n|preservation|conservaci[óo]n del capital", tl):
        d["objetivo_inversion"] = "Preservación"
    elif re.search(r"cobertura|hedg", tl):
        d["objetivo_inversion"] = "Cobertura"
    elif re.search(r"especulaci[óo]n|speculat", tl):
        d["objetivo_inversion"] = "Especulación"
    else:
        d["objetivo_inversion"] = None
    d["tolerancia"] = _tolerancia_por_sri(d["sri"])

    # --- Clasificación ESG (SFDR, Reglamento UE 2019/2088) ---
    if re.search(r"art[íi]culo\s*9\b", tl) or "article 9" in tl or "objetivo de inversión sostenible" in tl:
        d["esg"] = "Artículo 9 (objetivo de inversión sostenible)"
    elif re.search(r"art[íi]culo\s*8\b", tl) or "promueve caracter" in tl or "article 8" in tl:
        d["esg"] = "Artículo 8 (promueve características ESG)"
    elif re.search(r"art[íi]culo\s*6\b", tl) or "article 6" in tl:
        d["esg"] = "Artículo 6 (sin objetivo ESG)"
    else:
        d["esg"] = "Artículo 6 (sin objetivo ESG)"

    return d


def parsear_factsheet(texto):
    """Del factsheet interesa sobre todo el patrimonio (AUM)."""
    t = re.sub(r"[ \t]+", " ", texto)
    d = {}
    d["aum"] = _buscar([
        r"(?:Fund size|Total net assets|Net assets|Assets under [Mm]anagement|AUM)\s*[:\-]?\s*([€$]?\s?[\d.,]+\s*(?:billion|million|mil|bn|bln|mn|m|b|M|€|EUR|USD|\$)?)",
        r"(?:Patrimonio(?: neto| del fondo| total)?|Volumen del fondo|Activos netos|Activos gestionados)\s*[:\-]?\s*([€$]?\s?[\d.,]+\s*(?:mill(?:ones)?|M|€|EUR|USD|\$)?)",
    ], t)
    bm = _buscar([
        r"(?:Benchmark|[íi]ndice de referencia)\s*[:\-]?\s*(?:Name\s+)?([A-Z][^\n]{4,70})",
    ], t)
    if bm:
        bm = re.sub(r"^(Name|Nombre)\s+", "", bm, flags=re.IGNORECASE).strip(" .:-")
    d["benchmark"] = bm
    d["fecha_lanzamiento"] = _buscar([
        r"(?:Inception date|Launch date|Fecha de lanzamiento|Fecha de inicio)\s*[:\-]?\s*([0-9][^\n]{4,28})",
    ], t)
    return {k: v for k, v in d.items() if v}


def parsear_prospectus(texto):
    """Busca el mercado objetivo negativo en el folleto/otros documentos."""
    t = re.sub(r"[ \t]+", " ", texto)
    m = re.search(
        r"(?:mercado objetivo negativo|inversor(?:es)? incompatibles?|no (?:es|resulta) adecuado para)\s*[:\-.]?\s*([^\n]{15,250})",
        t, re.IGNORECASE)
    return {"mercado_negativo": m.group(1).strip()} if m else {}


# =========================================================================
#  2 · ENRIQUECIMIENTO ONLINE (Finect, por ISIN, sin navegador)
# =========================================================================
def cargar_config():
    if os.path.exists(CONFIG):
        with open(CONFIG, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}


def domicilio_por_isin(isin):
    if isin and len(isin) >= 2:
        return PAIS_ISIN.get(isin[:2].upper())
    return None


def _html_a_texto(htmltxt):
    t = re.sub(r"(?is)<(script|style)[^>]*>.*?</\1>", " ", htmltxt)
    t = re.sub(r"<[^>]+>", "\n", t)
    t = _html.unescape(t)
    t = re.sub(r"[ \t]+", " ", t)
    t = re.sub(r"\n\s*\n+", "\n", t)
    return t


def scraping_finect(isin, log=_noop):
    """Finect resuelve el ISIN por redirección y sirve la ficha sin JavaScript."""
    if requests is None:
        log("  ⚠ Falta 'requests' para la búsqueda en Finect.")
        return {}
    url = f"https://www.finect.com/fondos-inversion/{isin}-x"
    try:
        log("  · Consultando Finect...")
        r = requests.get(url, headers={"User-Agent": UA}, timeout=25, allow_redirects=True)
        if r.status_code != 200:
            log(f"      ⚠ Finect respondió {r.status_code}")
            return {}
        texto = _html_a_texto(r.text)
    except Exception as e:
        log(f"      ⚠ Finect no disponible ({str(e)[:60]})")
        return {}

    res = {}
    nb = _buscar([r"<h1[^>]*>\s*([^<]{5,110}?)\s*</h1>",
                  r"<title>\s*[A-Z]{2}[A-Z0-9]{9}\d\s*[-–]\s*([^<]{5,110}?)\s*</title>"], r.text)
    if nb:
        res["nombre"] = re.sub(r"\s+", " ", _html.unescape(nb)).strip()
    aum = _buscar([r"Patrimonio del fondo\s+([\d.,]+\s*[MmKkBb]?\s*€?)",
                   r"Patrimonio de la clase\s+([\d.,]+\s*[MmKkBb]?\s*€?)"], texto)
    if aum:
        res["aum"] = re.sub(r"\s+", "", aum)
    bm = _buscar([r"Benchmark\s+([^\n]{3,70})"], texto)
    if bm and bm.strip() not in ("-", "n/a", "N/A"):
        res["benchmark"] = bm.strip()
    fch = _buscar([r"Fecha de inicio\s+(\d{1,2}/\d{1,2}/\d{4})"], texto)
    if fch:
        res["fecha_lanzamiento"] = fch
    gst = _buscar([r"Gestora\s+([^\n]{3,60})"], texto)
    if gst:
        res["gestora"] = gst.strip()
    cst = _buscar([r"Gastos corrientes\s+([\d.,]+)\s*%"], texto)
    if cst:
        res["coste"] = cst.replace(".", ",")
    rsg = _buscar([r"Riesgo\s*([1-7])\s*/\s*7"], texto)
    if rsg:
        res["sri"] = f"{rsg} / 7"
    for k, v in res.items():
        log(f"      ✓ {k}: {v}  (Finect)")
    return res


def enriquecer(isin, cfg, datos_factsheet=None, online=True, log=_noop):
    info = {"domicilio": domicilio_por_isin(isin)}
    if info["domicilio"]:
        log(f"  ✓ Domicilio (por ISIN): {info['domicilio']}")
    if datos_factsheet:
        for k, v in datos_factsheet.items():
            info[k] = v
            log(f"  ✓ {k}: {v}  (factsheet)")
    if online:
        for k, v in scraping_finect(isin, log=log).items():
            info.setdefault(k, v)
    return info


# =========================================================================
#  3 · ESCRITURA DE LA FICHA (localizando campos por su etiqueta)
# =========================================================================
def marcar_casilla(texto_celda, etiquetas):
    if not texto_celda:
        return texto_celda
    out = texto_celda
    for et in etiquetas:
        if not et:
            continue
        pos = out.find(et)
        if pos == -1:
            continue
        box = out.rfind("☐", 0, pos)
        if box != -1:
            out = out[:box] + "☒" + out[box + 1:]
    return out


def horizonte_bucket(anios):
    if anios is None:
        return None
    if anios < 1:
        return "< 1 año"
    if anios <= 3:
        return "1-3 años"
    if anios <= 5:
        return "3-5 años"
    if anios <= 10:
        return "5-10 años"
    return "> 10 años"


def mercado_objetivo_negativo(dk):
    """Deriva el mercado objetivo NEGATIVO invirtiendo el positivo (criterio ESMA):
    los clientes incompatibles son el reverso del perfil al que va dirigido."""
    partes = []
    anios = dk.get("anios_horizonte")
    if anios:
        partes.append(f"inversores con un horizonte de inversión inferior a {anios} años")
    if dk.get("perdida_max") in ("Total invertido", "Superiores al invertido", "Significativas"):
        partes.append("inversores que no pueden asumir pérdidas de capital o que buscan "
                      "preservación/garantía del capital")
    obj = dk.get("objetivo_inversion")
    if obj == "Crecimiento":
        partes.append("inversores cuyo objetivo principal sea la obtención de rentas "
                      "periódicas a corto plazo")
    elif obj == "Rentas":
        partes.append("inversores que busquen exclusivamente el crecimiento del capital "
                      "a largo plazo")
    if dk.get("tolerancia") in ("Moderado", "Decidido", "Agresivo"):
        partes.append("inversores con perfil conservador o baja tolerancia al riesgo")
    if dk.get("conocimientos") in ("Informado", "Avanzado"):
        partes.append("inversores sin los conocimientos o la experiencia necesarios "
                      "para comprender el producto")
    if not partes:
        return None
    return "Incompatible con " + "; ".join(partes) + "."


def _localizar(ws):
    """Mapea cada campo a su fila buscando la etiqueta en la columna B.
    Hace la ficha inmune a filas insertadas, movidas o renombradas."""
    defs = [
        ("isin", ["isin"]),
        ("nombre", ["nombre del activo", "nombre del producto", "nombre del fondo", "nombre", "denominación", "denominacion"]),
        ("benchmark", ["benchmark", "índice de referencia", "indice de referencia"]),
        ("gestora", ["productor", "gestora"]),
        ("domicilio", ["domicilio"]),
        ("replica", ["réplica", "replica"]),
        ("divisa", ["divisa"]),
        ("fecha_lanz", ["fecha lanzamiento", "fecha de lanzamiento"]),
        ("aum", ["patrimonio"]),
        ("fecha_alta", ["fecha propuesta alta"]),
        ("tipo_activo", ["tipo de activo"]),
        ("complejidad", ["complejidad"]),
        ("coste", ["coste total"]),
        ("sri", ["perfil riesgo", "sri / srri", "sri/srri"]),
        ("esg", ["esg"]),
        ("liquidez", ["liquidez"]),
        ("tipo_cliente", ["tipo de cliente"]),
        ("conocimientos", ["conocimientos"]),
        ("perdida_max", ["pérdida máxima", "perdida maxima", "situación financiera", "situacion financiera"]),
        ("tolerancia", ["tolerancia"]),
        ("objetivo", ["objetivo de inversión", "objetivo de inversion"]),
        ("horizonte", ["horizonte"]),
        ("neg", ["incompatibles"]),
        ("fuentes", ["documentos consultados"]),
    ]
    M = {}
    for row in range(1, (ws.max_row or 80) + 1):
        v = ws.cell(row=row, column=2).value
        if not isinstance(v, str):
            continue
        vl = v.lower()
        for key, kws in defs:
            if key in M:
                continue
            if any(re.search(r"\b" + re.escape(kw) + r"\b", vl) for kw in kws):
                M[key] = row
                break
    return M


def rellenar(isin, dk, dw, ruta_salida):
    if not os.path.exists(PLANTILLA):
        raise FileNotFoundError(
            "No encuentro 'Ficha Alta de Activos.xlsx'. Debe estar en esta carpeta "
            f"o en la carpeta superior:\n  {AQUI}")
    wb = load_workbook(PLANTILLA)
    ws = wb["Ficha Alta Producto"]
    M = _localizar(ws)
    hoy = dt.date.today().strftime("%d/%m/%Y")

    def put(key, valor):
        if key in M:
            ws.cell(row=M[key], column=3).value = valor if valor not in (None, "") else REVISAR

    def marca(key, etiqueta):
        if key in M and etiqueta:
            c = ws.cell(row=M[key], column=3)
            c.value = marcar_casilla(c.value, [etiqueta])

    # 1 · Identificación
    put("isin", isin)
    put("nombre", dw.get("nombre") or dk.get("nombre"))
    put("benchmark", dw.get("benchmark") or dk.get("benchmark"))
    put("gestora", dk.get("gestora") or dw.get("gestora") or dw.get("nombre"))
    put("domicilio", dw.get("domicilio"))
    put("replica", dk.get("tipo_replica") or dw.get("tipo_replica")
        or ("Física (ETF)" if dw.get("nota_tipo") else None))
    put("divisa", dk.get("divisa") or dw.get("divisa"))
    put("fecha_lanz", dk.get("fecha_lanzamiento") or dw.get("fecha_lanzamiento"))
    put("aum", dw.get("aum"))
    put("fecha_alta", hoy)

    # 2 · Caracterización
    marca("tipo_activo", dk.get("tipo_activo"))
    marca("complejidad", dk.get("complejidad"))
    coste_val = dk.get("coste") or dw.get("coste")
    if "coste" in M and coste_val:
        ws.cell(row=M["coste"], column=3).value = f"  {coste_val} %  anual"
    put("sri", dk.get("sri") or dw.get("sri"))
    put("esg", dk.get("esg"))
    marca("liquidez", dk.get("liquidez") or "Diaria")

    # 3 · Mercado objetivo positivo
    marca("tipo_cliente", dk.get("tipo_cliente") or "Minorista")
    marca("conocimientos", dk.get("conocimientos"))
    marca("perdida_max", dk.get("perdida_max"))
    marca("tolerancia", dk.get("tolerancia"))
    marca("objetivo", dk.get("objetivo_inversion"))
    marca("horizonte", horizonte_bucket(dk.get("anios_horizonte")))

    # 4 · Mercado objetivo negativo (del folleto si se aportó; si no, derivado del positivo)
    neg = dw.get("mercado_negativo") or mercado_objetivo_negativo(dk)
    if neg:
        put("neg", neg)

    # 6 · Fuentes
    if "fuentes" in M:
        fuentes = ["KID PRIIP"]
        if dw.get("_factsheet"):
            fuentes.append("Factsheet")
        if dw.get("_prospectus"):
            fuentes.append("Folleto")
        if dw.get("_finect"):
            fuentes.append("Finect / Morningstar")
        c = ws.cell(row=M["fuentes"], column=3)
        c.value = marcar_casilla(c.value, fuentes)

    wb.save(ruta_salida)
    return ruta_salida


# =========================================================================
#  ORQUESTACIÓN
# =========================================================================
def carpeta_salida_por_defecto():
    """Las fichas se guardan en 'Fichas generadas', en la carpeta superior
    (junto a la plantilla). Se crea si no existe."""
    base = os.path.dirname(AQUI) or AQUI
    out = os.path.join(base, "Fichas generadas")
    try:
        os.makedirs(out, exist_ok=True)
        return out
    except Exception:
        return AQUI


def procesar(isin, ruta_kid, ruta_factsheet=None, ruta_prospectus=None,
             carpeta_salida=None, online=True, log=_noop):
    isin = isin.strip().upper()
    cfg = cargar_config()

    log(f"Procesando {isin} ...")
    log("Leyendo el KID...")
    dk = parsear_kid(leer_texto_pdf(ruta_kid))
    for k, v in dk.items():
        if v:
            log(f"  ✓ {k}: {v}")

    datos_factsheet = None
    if ruta_factsheet:
        log("Leyendo el factsheet...")
        datos_factsheet = parsear_factsheet(leer_texto_pdf(ruta_factsheet))

    datos_prosp = {}
    if ruta_prospectus:
        log("Leyendo el folleto/otros...")
        datos_prosp = parsear_prospectus(leer_texto_pdf(ruta_prospectus))

    log("Completando datos que faltan...")
    dw = enriquecer(isin, cfg, datos_factsheet=datos_factsheet, online=online, log=log)
    dw.update(datos_prosp)
    dw["_factsheet"] = bool(datos_factsheet)
    dw["_prospectus"] = bool(datos_prosp)
    dw["_finect"] = bool(online)

    carpeta_salida = carpeta_salida or carpeta_salida_por_defecto()
    salida = os.path.join(carpeta_salida, f"Ficha {isin} {dt.date.today():%Y-%m-%d}.xlsx")
    rellenar(isin, dk, dw, salida)
    log(f"\n✔ Ficha generada: {salida}")
    log(f"Revisa los campos marcados como {REVISAR}.")
    return salida


# =========================================================================
#  INTERFAZ GRÁFICA
# =========================================================================
def lanzar_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
    import threading
    import subprocess

    AZUL = "#1f4e8c"
    GRIS = "#f4f6f9"

    try:
        from tkinterdnd2 import TkinterDnD, DND_FILES
        root = TkinterDnD.Tk()
        dnd = True
    except Exception:
        root = tk.Tk()
        dnd = False

    root.title("Ficha de Alta de Producto · Addenda Capital")
    root.configure(bg=GRIS)
    root.geometry("640x720")
    root.minsize(600, 680)
    estado = {"kid": None, "factsheet": None, "prospectus": None}

    cab = tk.Frame(root, bg=AZUL, height=64)
    cab.pack(fill="x")
    tk.Label(cab, text="Ficha de Alta de Producto", bg=AZUL, fg="white",
             font=("Segoe UI", 16, "bold")).pack(side="left", padx=18, pady=12)
    tk.Label(cab, text="Addenda Capital A.V.", bg=AZUL, fg="#cfe0f5",
             font=("Segoe UI", 10)).pack(side="right", padx=18)

    cuerpo = tk.Frame(root, bg=GRIS)
    cuerpo.pack(fill="both", expand=True, padx=20, pady=10)

    tk.Label(cuerpo, text="ISIN del activo", bg=GRIS, fg="#333",
             font=("Segoe UI", 10, "bold")).pack(anchor="w")
    e_isin = tk.Entry(cuerpo, font=("Consolas", 13), width=24, relief="solid", bd=1)
    e_isin.pack(anchor="w", pady=(2, 8), ipady=4)

    def crear_zona(titulo, clave):
        tk.Label(cuerpo, text=titulo, bg=GRIS, fg="#333",
                 font=("Segoe UI", 9, "bold")).pack(anchor="w")
        base = ("Arrastra el PDF o haz clic" if dnd else "Haz clic para seleccionar el PDF")
        z = tk.Label(cuerpo, text=base, bg="white", fg="#666",
                     font=("Segoe UI", 9), relief="solid", bd=1, height=2, cursor="hand2")
        z.pack(fill="x", pady=(2, 6))

        def setf(ruta):
            if ruta and ruta.lower().endswith(".pdf"):
                estado[clave] = ruta
                z.config(text="✓ " + os.path.basename(ruta), fg=AZUL)
            else:
                messagebox.showwarning("Archivo no válido", "Selecciona un PDF.")

        def elegir(_=None):
            r = filedialog.askopenfilename(title=titulo, filetypes=[("PDF", "*.pdf")])
            if r:
                setf(r)

        z.bind("<Button-1>", elegir)
        if dnd:
            z.drop_target_register(DND_FILES)
            z.dnd_bind("<<Drop>>", lambda e: setf(e.data.strip("{}")))

    crear_zona("KID (PDF)  ·  obligatorio", "kid")
    crear_zona("Factsheet (PDF)  ·  opcional  ·  patrimonio (AUM)", "factsheet")
    crear_zona("Prospectus / otros (PDF)  ·  opcional  ·  mercado objetivo negativo", "prospectus")

    var_online = tk.BooleanVar(value=True)
    tk.Checkbutton(cuerpo, text="Si falta algún dato (AUM, fecha, benchmark...), buscarlo en Finect",
                   variable=var_online, bg=GRIS, font=("Segoe UI", 9),
                   activebackground=GRIS).pack(anchor="w", pady=(0, 6))

    barra = ttk.Progressbar(cuerpo, mode="indeterminate")
    barra.pack(fill="x", pady=(2, 6))
    log_txt = tk.Text(cuerpo, height=8, font=("Consolas", 9), bg="#0f1b2d",
                      fg="#d7e3f4", relief="flat", state="disabled")
    log_txt.pack(fill="both", expand=True)

    def log(msg):
        log_txt.config(state="normal")
        log_txt.insert("end", msg + "\n")
        log_txt.see("end")
        log_txt.config(state="disabled")
        root.update_idletasks()

    def generar():
        isin = e_isin.get().strip()
        if not isin:
            messagebox.showerror("Falta el ISIN", "Escribe el ISIN."); return
        if not estado["kid"]:
            messagebox.showerror("Falta el KID", "Selecciona el PDF del KID."); return
        btn.config(state="disabled")
        barra.start(12)
        log_txt.config(state="normal"); log_txt.delete("1.0", "end"); log_txt.config(state="disabled")

        def tarea():
            try:
                salida = procesar(isin, estado["kid"], estado["factsheet"],
                                  estado["prospectus"], None,
                                  online=var_online.get(), log=log)
                if messagebox.askyesno("Hecho", "Ficha generada.\n¿Abrir el archivo?"):
                    try:
                        os.startfile(salida)
                    except AttributeError:
                        subprocess.call(["open", salida])
            except Exception as ex:
                log("\n✖ ERROR: " + str(ex))
                messagebox.showerror("Error", str(ex))
            finally:
                barra.stop(); btn.config(state="normal")

        threading.Thread(target=tarea, daemon=True).start()

    btn = tk.Button(cuerpo, text="Generar ficha", bg=AZUL, fg="white",
                    font=("Segoe UI", 12, "bold"), relief="flat", cursor="hand2",
                    activebackground="#163a6b", command=generar)
    btn.pack(fill="x", pady=(8, 0), ipady=8)

    root.mainloop()


def main():
    ap = argparse.ArgumentParser(description="Rellena la ficha de alta desde un KID PRIIP")
    ap.add_argument("--isin")
    ap.add_argument("--kid")
    ap.add_argument("--factsheet")
    ap.add_argument("--prospectus")
    ap.add_argument("--salida")
    ap.add_argument("--sin-online", action="store_true", help="No buscar en Finect")
    args = ap.parse_args()
    if args.isin and args.kid:
        procesar(args.isin, args.kid, args.factsheet, args.prospectus, args.salida,
                 online=not args.sin_online, log=print)
    else:
        lanzar_gui()


if __name__ == "__main__":
    main()
