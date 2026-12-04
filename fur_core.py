"""
Lógica del rellenado de FUR (Formulario Único de Reevaluación).

- leer_campos(plantilla): lista los campos de formulario (texto y casillas) de la
  plantilla .docx, con una etiqueta legible deducida de la tabla donde están.
- extraer_estado_avance(archivo): saca el texto del estado de avance (.docx, .pdf, .txt)
  y lo divide en apartados (título + contenido).
- proponer_valores(campos, documento): propone un valor para cada campo a partir del
  estado de avance (datos de identificación por patrones y apartados por temas).
- rellenar(plantilla, valores): devuelve el .docx completado (bytes).

Todo funciona en el computador: no se envía nada a internet.
"""
from __future__ import annotations

import copy
import io
import re
import shutil
import subprocess
import tempfile
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

import docx
from docx.oxml.ns import qn

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

PLANTILLAS = {
    "DEA": ("Dificultades Específicas del Aprendizaje (DEA)", "DEA.docx"),
    "DI": ("Discapacidad Intelectual", "DI.docx"),
    "FIL": ("Funcionamiento Intelectual Limítrofe (FIL)", "FIL.docx"),
    "TDA": ("Trastorno por Déficit Atencional (TDA)", "TDA.docx"),
    "TEA": ("Trastorno del Espectro Autista (TEA)", "TEA.docx"),
    "TL": ("Trastorno del Lenguaje (TL / TEL)", "TL.docx"),
}
CARPETA_PLANTILLAS = Path(__file__).parent / "plantillas"


# --------------------------------------------------------------------------- utilidades
def norm(s: str) -> str:
    s = unicodedata.normalize("NFD", s or "")
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", s.lower()).strip()


def limpiar(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "").replace("\u2002", " ").replace("\xa0", " ")).strip(" /:-")


def texto_de(el) -> str:
    """Texto visible de un elemento, sin los resultados de campos de formulario."""
    partes = []
    for p in el.iter(W + "p"):
        en_resultado = False
        for node in p.iter():
            if node.tag == W + "fldChar":
                t = node.get(W + "fldCharType")
                if t == "separate":
                    en_resultado = True
                elif t == "end":
                    en_resultado = False
            elif node.tag == W + "t" and not en_resultado:
                partes.append(node.text or "")
        partes.append(" ")
    return limpiar("".join(partes))


def ancestro(el, tag):
    while el is not None and el.tag != tag:
        el = el.getparent()
    return el


# --------------------------------------------------------------------------- campos
@dataclass
class Campo:
    idx: int
    tipo: str  # "texto" | "casilla"
    etiqueta: str
    seccion: str
    contexto: str = ""  # texto extra para clasificar (fila de arriba, etc.)
    largo: bool = False  # respuesta extensa
    clave: str | None = None  # dato de identificación reconocido (nombre, run...)
    fila_prof: str | None = None  # fila de la tabla "profesionales que han participado"
    col_prof: int = -1  # 0 nombre, 1 profesión/cargo, 2 fono/e-mail, 3 registro


def _grilla(tbl):
    """Para cada fila: lista de (tc, col_inicio, ancho)."""
    filas = []
    for tr in tbl.findall(W + "tr"):
        col, celdas = 0, []
        gb = tr.find(W + "trPr/" + W + "gridBefore")
        if gb is not None:
            col += int(gb.get(W + "val", "0"))
        for tc in tr.findall(W + "tc"):
            span = tc.find(W + "tcPr/" + W + "gridSpan")
            n = int(span.get(W + "val")) if span is not None else 1
            celdas.append((tc, col, n))
            col += n
        filas.append((tr, celdas))
    return filas


def _tiene_campos(el) -> bool:
    return el.find(".//" + W + "ffData") is not None


def _celda_en(fila_celdas, col):
    for tc, c0, n in fila_celdas:
        if c0 <= col < c0 + n:
            return tc
    return None


def _cabecera_tabla(tbl) -> str:
    tr = tbl.find(W + "tr")
    if tr is None:
        return ""
    t = texto_de(tr)
    return t if 0 < len(t) <= 140 else ""


def _comienzos(doc_el):
    return [fc for fc in doc_el.iter(W + "fldChar")
            if fc.get(W + "fldCharType") == "begin" and fc.find(W + "ffData") is not None]


def leer_campos(ruta_plantilla) -> list[Campo]:
    d = docx.Document(str(ruta_plantilla))
    body = d.element.body
    campos: list[Campo] = []
    seccion_actual = ""
    tbl_previa = None
    tablas = list(body.iter(W + "tbl"))
    idx_tabla = {id(t): k for k, t in enumerate(tablas)}
    es_tabla_prof = {id(t): ("nombre completo" in norm(texto_de(t)) and "registro profesional" in norm(texto_de(t)))
                     for t in tablas}

    for i, fc in enumerate(_comienzos(body)):
        ff = fc.find(W + "ffData")
        tipo = "casilla" if ff.find(W + "checkBox") is not None else "texto"
        tc = ancestro(fc, W + "tc")
        tbl = ancestro(fc, W + "tbl")
        etiqueta, contexto = "", ""

        if tbl is not None and tbl is not tbl_previa:
            cab = _cabecera_tabla(tbl)
            if cab:
                seccion_actual = cab
            tbl_previa = tbl

        if tipo == "casilla":
            etiqueta = _etiqueta_casilla(fc, tc, tbl)
        elif tc is not None:
            etiqueta, contexto = _etiqueta_texto(tc, tbl)
            previos = [x for x in _comienzos(tc) if x.find(W + "ffData/" + W + "checkBox") is None]
            n = next((k for k, x in enumerate(previos) if x is fc), 0) + 1
            if n > 1:
                etiqueta = f"{etiqueta} ({n})"
        else:
            p = ancestro(fc, W + "p")
            etiqueta = texto_de(p) if p is not None else ""

        etiqueta = etiqueta or seccion_actual or f"Campo {i + 1}"
        c = Campo(i, tipo, etiqueta[:220], seccion_actual[:140], contexto[:300])
        c.largo = tipo == "texto" and _es_largo(c)
        if tipo == "texto" and tbl is not None and es_tabla_prof.get(id(tbl)):
            tr = ancestro(fc, W + "tr")
            textos_fila = [x for x in _comienzos(tr) if x.find(W + "ffData/" + W + "checkBox") is None]
            c.fila_prof = f"{idx_tabla[id(tbl)]}-{list(tbl.findall(W + 'tr')).index(tr)}"
            c.col_prof = next(k for k, x in enumerate(textos_fila) if x is fc)
            c.largo = False
        campos.append(c)

    _asignar_claves(campos)
    return campos


def _etiqueta_casilla(fc, tc, tbl):
    p = ancestro(fc, W + "p")
    run = ancestro(fc, W + "r")
    # texto inmediatamente después de la casilla, en el mismo párrafo
    despues, pasado_fin, empezado = [], False, False
    for node in p.iter():
        if node is fc:
            empezado = True
            continue
        if not empezado:
            continue
        if node.tag == W + "fldChar":
            t = node.get(W + "fldCharType")
            if t == "end" and not pasado_fin:
                pasado_fin = True
                continue
            if t == "begin" and pasado_fin:
                break
        elif node.tag == W + "t" and pasado_fin:
            despues.append(node.text or "")
    et = limpiar("".join(despues))
    if et:
        return et
    if tc is not None:
        t = texto_de(tc)
        if t:
            return t
        # columna SI/NO: cabecera de arriba + primera celda de la fila
        filas = _grilla(tbl)
        for r, (tr, celdas) in enumerate(filas):
            for c, c0, n in celdas:
                if c is tc:
                    k = [x[0] for x in celdas].index(tc)
                    if k > 0 and texto_de(celdas[k - 1][0]) and not _tiene_campos(celdas[k - 1][0]):
                        return texto_de(celdas[k - 1][0])
                    cab = ""
                    for rr in range(r - 1, -1, -1):
                        cc = _celda_en(filas[rr][1], c0)
                        if cc is not None and texto_de(cc):
                            cab = texto_de(cc)
                            break
                    primera = texto_de(celdas[0][0]) if celdas[0][0] is not tc else ""
                    return limpiar(f"{primera} · {cab}" if primera else cab)
    return ""


def _etiqueta_texto(tc, tbl):
    propia = texto_de(tc)
    filas = _grilla(tbl)
    pos = None
    for r, (tr, celdas) in enumerate(filas):
        for c, c0, n in celdas:
            if c is tc:
                pos = (r, c0, celdas)
    if pos is None:
        return propia, ""
    r, c0, celdas = pos

    arriba, arriba_largo = "", ""
    for rr in range(r - 1, -1, -1):
        cc = _celda_en(filas[rr][1], c0)
        t = texto_de(cc) if cc is not None else ""
        if t and not arriba:
            arriba = t
            continue
        if t and len(t) > 40:
            arriba_largo = t
            break

    if len(propia) >= 2:
        return propia, (arriba if len(arriba) > 40 else arriba_largo)

    # a) etiqueta en la fila de abajo (formato "dato / etiqueta" de identificación)
    if r + 1 < len(filas):
        tr_ab, celdas_ab = filas[r + 1]
        cc = _celda_en(celdas_ab, c0)
        if cc is not None and not _tiene_campos(cc):
            t = texto_de(cc)
            if 0 < len(t) <= 60:
                return t, ""

    # b) tabla tipo grilla: primera celda de la fila + cabecera de columna
    primera = celdas[0][0]
    if primera is not tc:
        t1 = texto_de(primera)
        if t1:
            cab = ""
            for rr in range(r - 1, -1, -1):
                cc = _celda_en(filas[rr][1], c0)
                t = texto_de(cc) if cc is not None else ""
                if t and len(t) <= 40:
                    cab = t
                    break
            return limpiar(f"{t1} · {cab}" if cab else t1), ""

    # c) pregunta en la fila de arriba
    return arriba, arriba_largo


def _es_largo(c: Campo) -> bool:
    if re.match(r"^(profesion|fono|registro profesional|n. documentos)", norm(c.etiqueta)):
        return False
    n = norm(c.etiqueta + " " + c.contexto)
    return any(k in n for k in ("describa", "senale", "resuma", "observaciones", "comentarios",
                                "registre", "fundament", "indique", "en la lectura", "en la escritura",
                                "matematic", "otros", "progres", "aspectos"))


# Datos de identificación: (clave, patrón en la etiqueta, patrón en la sección o '' )
CLAVES_ID = [
    ("run_estudiante", r"^run estudiante", ""),
    ("nombre_estudiante", r"^nombres? y apellidos del/? ?la estudiante", ""),
    ("nombre_estudiante", r"^nombres? y apellidos", r"estudiante|identific|indentific|datos|sintesis general"),
    ("anio", r"^ano actual|^ano escolar", ""),
    ("fecha_nacimiento", r"fecha nac", ""),
    ("edad", r"^edad", ""),
    ("run_estudiante", r"^run$", r"estudiante|identific|indentific|datos|sintesis general|egreso"),
    ("curso", r"^curso", ""),
    ("establecimiento", r"establecimiento", ""),
    ("rbd", r"^rbd", ""),
    ("director", r"director", ""),
    ("nombre_profesional", r"^nombres? y apellidos", r"profesional"),
    ("run_profesional", r"^ru[nt]$", r"profesional"),
    ("profesion", r"^profesion/ ?especialidad$", r"profesional"),
    ("cargo", r"^cargo$", ""),
    ("fono", r"^fono contacto", ""),
    ("email", r"^e-?mail contacto", ""),
    ("fecha_registro", r"^fecha( de registro.*)?$", r"profesional"),
    ("fecha_diagnostico", r"fecha emision", ""),
]


def _asignar_claves(campos):
    for c in campos:
        if c.tipo != "texto":
            continue
        et, sec = norm(c.etiqueta), norm(c.seccion)
        if len(et) > 60:
            continue
        for clave, pe, ps in CLAVES_ID:
            if re.search(pe, et) and (not ps or re.search(ps, sec)):
                c.clave = clave
                c.largo = False
                break


# --------------------------------------------------------------------------- estado de avance
@dataclass
class Apartado:
    titulo: str
    contenido: str


@dataclass
class EstadoAvance:
    texto: str
    apartados: list[Apartado] = field(default_factory=list)


def _texto_docx(datos: bytes) -> list[tuple[str, bool]]:
    """Devuelve líneas (texto, es_titulo) en orden del documento, incluyendo tablas."""
    d = docx.Document(io.BytesIO(datos))
    lineas = []
    for el in d.element.body.iterchildren():
        if el.tag == W + "p":
            p = docx.text.paragraph.Paragraph(el, d)
            t = limpiar(p.text)
            if not t:
                continue
            estilo = (p.style.name or "").lower() if p.style is not None else ""
            runs = [r for r in p.runs if r.text.strip()]
            negrita = bool(runs) and all(r.bold for r in runs)
            titulo = ("heading" in estilo or "título" in estilo or "titulo" in estilo
                      or (negrita and len(t) <= 100))
            lineas.append((t, titulo))
        elif el.tag == W + "tbl":
            tabla = docx.table.Table(el, d)
            for fila in tabla.rows:
                celdas, prev = [], None
                for c in fila.cells:
                    if c._tc is prev:
                        continue
                    prev = c._tc
                    t = limpiar(c.text)
                    if t:
                        celdas.append(t)
                if not celdas:
                    continue
                if len(celdas) == 1:
                    lineas.append((celdas[0], len(celdas[0]) <= 60 and celdas[0].isupper()))
                elif len(celdas) == 2 and len(celdas[0]) <= 80:
                    k = celdas[0].rstrip(":")
                    if len(celdas[1]) > 120:  # pregunta/tema + respuesta larga
                        lineas.append((k, True))
                        lineas.append((celdas[1], False))
                    else:
                        lineas.append((f"{k}: {celdas[1]}", False))
                else:
                    lineas.append((" | ".join(celdas), False))
    return lineas


ETIQUETAS_ID = (r"nombre(?:s)?(?: y apellidos)?(?: completo)?(?: del? (?:la |el )?(?:estudiante|alumn[oa](?:\(a\))?))?"
                r"|estudiante|alumn[oa](?:\(a\))?|run|rut|fecha de nacimiento|edad|curso(?: actual)?|nivel"
                r"|establecimiento(?: educacional)?|escuela|colegio|liceo|rbd|director(?:\(a\)|a)?"
                r"|profesional(?: responsable)?|educador(?:a)? diferencial|profesi[oó]n|especialidad|cargo"
                r"|tel[eé]fono|fono|correo(?: electr[oó]nico)?|e-?mail|fecha(?: de (?:emisi[oó]n|elaboraci[oó]n))?"
                r"|diagn[oó]stico|a[nñ]o(?: escolar)?")


def _normalizar_etiquetas(lineas: list[tuple[str, bool | None]]) -> list[tuple[str, bool | None]]:
    """Texto sin formato (PDF, TXT, RTF, DOC): convierte 'Etiqueta' + 'valor' en 'Etiqueta: valor'."""
    out, i = [], 0
    while i < len(lineas):
        t, es = lineas[i]
        if es is None and ":" not in t:
            if re.fullmatch(ETIQUETAS_ID, t, re.I) and i + 1 < len(lineas) and len(lineas[i + 1][0]) <= 120:
                out.append((f"{t}: {lineas[i + 1][0]}", False))
                i += 2
                continue
            m = re.match(rf"^({ETIQUETAS_ID})\s+(\S.*)$", t, re.I)
            if m and len(t) <= 70 and len(m.group(2).split()) <= 8:
                out.append((f"{m.group(1)}: {m.group(2)}", False))
                i += 1
                continue
        out.append((t, es))
        i += 1
    return out


def _texto_plano(texto: str) -> list[tuple[str, bool]]:
    return [(limpiar(l), None) for l in texto.splitlines() if limpiar(l)]


def _a_docx_con_libreoffice(datos: bytes, ext: str) -> bytes | None:
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    for cand in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                 "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if not exe and Path(cand).exists():
            exe = cand
    if not exe:
        return None
    with tempfile.TemporaryDirectory() as tmp:
        src = Path(tmp) / f"entrada{ext}"
        src.write_bytes(datos)
        subprocess.run([exe, "--headless", "--convert-to", "docx", "--outdir", tmp, str(src)],
                       capture_output=True, timeout=120)
        out = Path(tmp) / "entrada.docx"
        return out.read_bytes() if out.exists() else None


# ----- otros formatos: .doc, .odt, .rtf, .txt -------------------------------------------------
def _a_docx_con_word(datos: bytes, ext: str) -> bytes | None:
    """En Windows con Microsoft Word instalado: convierte a .docx usando Word (vía PowerShell)."""
    import sys
    if sys.platform != "win32":
        return None
    with tempfile.TemporaryDirectory() as tmp:
        src = Path(tmp) / f"entrada{ext}"
        out = Path(tmp) / "salida.docx"
        src.write_bytes(datos)
        ps = (
            "$ErrorActionPreference='Stop';"
            "$w=New-Object -ComObject Word.Application;$w.Visible=$false;$w.DisplayAlerts=0;"
            f"try{{$d=$w.Documents.Open('{src}',$false,$true,$false);"
            f"$d.SaveAs2('{out}',16);$d.Close($false)}}finally{{$w.Quit()}}"
        )
        try:
            subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps],
                           capture_output=True, timeout=180,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        except Exception:  # noqa: BLE001
            return None
        return out.read_bytes() if out.exists() else None


def _filas_a_lineas(filas: list[list[str]]) -> list[tuple[str, bool | None]]:
    lineas = []
    for celdas in filas:
        celdas = [limpiar(c) for c in celdas if limpiar(c)]
        if not celdas:
            continue
        if len(celdas) == 2 and len(celdas[0]) <= 80:
            k = celdas[0].rstrip(":")
            if len(celdas[1]) > 120:
                lineas += [(k, True), (celdas[1], False)]
            else:
                lineas.append((f"{k}: {celdas[1]}", False))
        elif len(celdas) == 1:
            lineas.append((celdas[0], None))
        else:
            lineas.append((" | ".join(celdas), False))
    return lineas


def _texto_doc_binario(datos: bytes) -> list[tuple[str, bool | None]]:
    """Lee el texto de un .doc (Word 97-2003) directamente, sin Word ni LibreOffice."""
    import struct
    import olefile

    ole = olefile.OleFileIO(io.BytesIO(datos))
    wd = ole.openstream("WordDocument").read()
    flags = struct.unpack_from("<H", wd, 0x0A)[0]
    tabla = "1Table" if (flags >> 9) & 1 else "0Table"
    tb = ole.openstream(tabla).read()
    pos = 32
    csw = struct.unpack_from("<H", wd, pos)[0]; pos += 2 + csw * 2
    cslw = struct.unpack_from("<H", wd, pos)[0]; pos += 2 + cslw * 4
    pos += 2  # cbRgFcLcb
    fc_clx, lcb_clx = struct.unpack_from("<II", wd, pos + 33 * 8)
    clx = tb[fc_clx:fc_clx + lcb_clx]
    i = 0
    while i < len(clx) and clx[i] == 0x01:  # Prc
        i += 3 + struct.unpack_from("<H", clx, i + 1)[0]
    if i >= len(clx) or clx[i] != 0x02:
        raise ValueError("estructura .doc no reconocida")
    lcb = struct.unpack_from("<I", clx, i + 1)[0]
    plc = clx[i + 5:i + 5 + lcb]
    n = (lcb - 4) // 12
    cps = struct.unpack_from(f"<{n + 1}I", plc, 0)
    partes = []
    for k in range(n):
        fc = struct.unpack_from("<I", plc, (n + 1) * 4 + k * 8 + 2)[0]
        largo = cps[k + 1] - cps[k]
        if fc & 0x40000000:
            ini = (fc & 0x3FFFFFFF) // 2
            partes.append(wd[ini:ini + largo].decode("cp1252", errors="replace"))
        else:
            partes.append(wd[fc:fc + largo * 2].decode("utf-16-le", errors="replace"))
    texto = "".join(partes)
    texto = re.sub(r"\x13[^\x13\x14\x15]*\x14", "", texto)  # códigos de campo
    texto = re.sub(r"\x13[^\x13\x14\x15]*\x15", "", texto)
    texto = texto.replace("\x15", "").replace("\x0b", "\r").replace("\x0c", "\r")
    texto = re.sub(r"[\x00-\x06\x08\x0e-\x1f]", "", texto)
    # \r = fin de párrafo; \x07 = fin de celda; \x07 justo después de otro \x07 = fin de fila
    lineas: list[tuple[str, bool | None]] = []
    fila: list[str] = []
    actual: list[str] = []
    en_tabla = False
    previo = ""
    for ch in texto:
        if ch == "\x07":
            if previo == "\x07" and not actual:
                lineas += _filas_a_lineas([fila])
                fila, en_tabla = [], False
            else:
                fila.append("".join(actual))
                actual, en_tabla = [], True
        elif ch == "\r":
            if en_tabla or fila:
                actual.append(" ")
            else:
                t = limpiar("".join(actual))
                if t:
                    lineas.append((t, None))
                actual = []
        else:
            actual.append(ch)
        previo = ch
    if fila:
        lineas += _filas_a_lineas([fila])
    t = limpiar("".join(actual))
    if t:
        lineas.append((t, None))
    return lineas


def _texto_odt(datos: bytes) -> list[tuple[str, bool | None]]:
    """Lee un .odt (LibreOffice/OpenOffice) directamente."""
    import zipfile
    from lxml import etree

    T = "{urn:oasis:names:tc:opendocument:xmlns:text:1.0}"
    TB = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
    root = etree.fromstring(zipfile.ZipFile(io.BytesIO(datos)).read("content.xml"))

    def txt(el):
        partes = []
        for node in el.iter():
            if node.tag == T + "s":
                partes.append(" " * int(node.get(T + "c", "1")))
            elif node.tag in (T + "tab", T + "line-break"):
                partes.append(" ")
            if node.text and node.tag not in (T + "note-citation",):
                partes.append(node.text)
            if node is not el and node.tail:
                partes.append(node.tail)
        return limpiar("".join(partes))

    lineas: list[tuple[str, bool | None]] = []

    def recorrer(el):
        for ch in el:
            if ch.tag == T + "h":
                t = txt(ch)
                if t:
                    lineas.append((t, True))
            elif ch.tag == T + "p":
                t = txt(ch)
                if t:
                    lineas.append((t, None))
            elif ch.tag == TB + "table":
                filas = [[txt(c) for c in tr.iter(TB + "table-cell")] for tr in ch.iter(TB + "table-row")]
                lineas.extend(_filas_a_lineas(filas))
            else:
                recorrer(ch)

    recorrer(root)
    return lineas


def _decodificar_texto(datos: bytes) -> str:
    if datos.startswith((b"\xff\xfe", b"\xfe\xff")):
        return datos.decode("utf-16")
    for cod in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return datos.decode(cod)
        except UnicodeDecodeError:
            continue
    return datos.decode("utf-8", errors="replace")


def _texto_rtf(datos: bytes) -> list[tuple[str, bool | None]]:
    from striprtf.striprtf import rtf_to_text

    crudo = datos.decode("latin-1")  # el RTF es ASCII; los acentos vienen como \'e1 o \uNNNN
    m = re.search(r"\\ansicpg(\d+)", crudo)
    cod = f"cp{m.group(1)}" if m else "cp1252"
    try:
        texto = rtf_to_text(crudo, encoding=cod, errors="replace")
    except LookupError:
        texto = rtf_to_text(crudo, errors="replace")
    filas = []
    for linea in texto.splitlines():
        if "|" in linea:
            filas.append([c for c in linea.split("|")])
        else:
            filas.append([linea])
    return _filas_a_lineas(filas)


STRICT_W = "http://purl.oclc.org/ooxml/wordprocessingml/main"


def _texto_docx_xml(datos: bytes) -> list[tuple[str, bool]]:
    """Lectura de respaldo: abre el .docx como zip y lee el XML del documento directamente.
    Sirve para archivos que python-docx no acepta (formato "Strict", partes mal declaradas, etc.)."""
    import zipfile
    from lxml import etree

    try:
        z = zipfile.ZipFile(io.BytesIO(datos))
    except zipfile.BadZipFile:
        raise ValueError("el archivo no es un documento de Word válido (.docx). "
                         "Ábralo en Word y use Archivo > Guardar como > Documento de Word (.docx).")
    nombres = z.namelist()
    parte = None
    if "[Content_Types].xml" in nombres:
        ct = z.read("[Content_Types].xml").decode("utf-8", "replace")
        m = re.search(r'PartName="/([^"]+)"\s+ContentType="[^"]*(?:document\.main|template\.main|macroEnabled\.main)', ct)
        if m and m.group(1) in nombres:
            parte = m.group(1)
    if parte is None:
        parte = next((n for n in nombres if re.match(r"^word/document\d*\.xml$", n)), None)
    if parte is None:
        parte = next((n for n in nombres if n.startswith("word/") and n.endswith(".xml")
                      and b"<w:body" in z.read(n)), None)
    if parte is None:
        raise ValueError("el archivo no contiene texto de Word. "
                         "Ábralo en Word y use Archivo > Guardar como > Documento de Word (.docx).")
    xml = z.read(parte).replace(STRICT_W.encode(), W[1:-1].encode())
    root = etree.fromstring(xml, etree.XMLParser(recover=True, huge_tree=True))
    body = root.find(W + "body")
    if body is None:
        body = root

    def txt(el):
        return limpiar("".join(t.text or "" for t in el.iter(W + "t")))

    lineas = []
    for el in body.iterchildren():
        if el.tag == W + "p":
            t = txt(el)
            if not t:
                continue
            estilo = el.find(f"{W}pPr/{W}pStyle")
            est = (estilo.get(W + "val") or "").lower() if estilo is not None else ""
            runs = [r for r in el.iter(W + "r") if "".join(x.text or "" for x in r.iter(W + "t")).strip()]
            negrita = bool(runs) and all(r.find(f"{W}rPr/{W}b") is not None for r in runs)
            lineas.append((t, "heading" in est or "titulo" in est or "ttulo" in est or (negrita and len(t) <= 100)))
        elif el.tag == W + "tbl":
            for tr in el.iter(W + "tr"):
                celdas = [txt(tc) for tc in tr.findall(W + "tc")]
                celdas = [c for c in celdas if c]
                if not celdas:
                    continue
                if len(celdas) == 2 and len(celdas[0]) <= 80:
                    k = celdas[0].rstrip(":")
                    if len(celdas[1]) > 120:
                        lineas += [(k, True), (celdas[1], False)]
                    else:
                        lineas.append((f"{k}: {celdas[1]}", False))
                elif len(celdas) == 1:
                    lineas.append((celdas[0], len(celdas[0]) <= 60 and celdas[0].isupper()))
                else:
                    lineas.append((" | ".join(celdas), False))
    return lineas


def extraer_estado_avance(nombre: str, datos: bytes) -> EstadoAvance:
    ext = Path(nombre).suffix.lower()
    lineas = None
    if ext in (".doc", ".dot"):
        convertido = _a_docx_con_word(datos, ext) or _a_docx_con_libreoffice(datos, ext)
        if convertido:
            datos, ext = convertido, ".docx"
        else:
            try:
                lineas = _texto_doc_binario(datos)
            except Exception:  # noqa: BLE001
                if datos[:4] == b"PK\x03\x04":  # en realidad es un .docx con otra extensión
                    ext = ".docx"
                elif datos.lstrip()[:5] == b"{\\rtf":
                    ext = ".rtf"
                else:
                    raise ValueError("no se pudo leer este .doc. Ábralo en Word y use Archivo > Guardar como > "
                                     "Documento de Word (.docx).")
    if lineas is not None:
        pass
    elif ext in (".docx", ".docm", ".dotx"):
        try:
            lineas = _texto_docx(datos)
        except Exception:  # noqa: BLE001  archivo .docx poco común: lectura de respaldo
            lineas = _texto_docx_xml(datos)
        if not lineas:
            lineas = _texto_docx_xml(datos)
        if not lineas:
            convertido = _a_docx_con_libreoffice(datos, ".docx")
            if convertido:
                lineas = _texto_docx(convertido)
        if not lineas:
            raise ValueError("no se encontró texto en el documento. Revise que sea el estado de avance "
                             "y que no sea una imagen escaneada.")
    elif ext == ".pdf":
        from pypdf import PdfReader
        r = PdfReader(io.BytesIO(datos))
        lineas = _texto_plano("\n".join(p.extract_text() or "" for p in r.pages))
    elif ext in (".txt", ".md", ".csv"):
        lineas = _texto_plano(_decodificar_texto(datos))
    elif ext == ".odt":
        try:
            lineas = _texto_odt(datos)
        except Exception:  # noqa: BLE001
            conv = _a_docx_con_word(datos, ext) or _a_docx_con_libreoffice(datos, ext)
            if not conv:
                raise ValueError("no se pudo leer este .odt. Guárdelo como .docx y vuelva a subirlo.")
            lineas = _texto_docx(conv)
    elif ext == ".rtf":
        try:
            lineas = _texto_rtf(datos)
        except Exception:  # noqa: BLE001
            conv = _a_docx_con_word(datos, ext) or _a_docx_con_libreoffice(datos, ext)
            if not conv:
                raise ValueError("no se pudo leer este .rtf. Guárdelo como .docx y vuelva a subirlo.")
            lineas = _texto_docx(conv)
    else:
        raise ValueError(f"formato no soportado ({ext}). Use DOCX, DOC, PDF, TXT, ODT o RTF.")
    if not lineas:
        raise ValueError("no se encontró texto en el documento. Si es un PDF escaneado (una imagen), "
                         "la app no puede leerlo.")

    lineas = _normalizar_etiquetas(lineas)
    texto = "\n".join(t for t, _ in lineas)
    return EstadoAvance(texto, _dividir_apartados(lineas))


def _parece_titulo(t: str) -> bool:
    if len(t) > 90:
        return False
    letras = [c for c in t if c.isalpha()]
    mayus = letras and sum(c.isupper() for c in letras) / len(letras) > 0.8
    numerado = re.match(r"^([IVX]+|\d+|[a-zA-Z])[\.\)]\s+\S", t) is not None and len(t) <= 70
    dos_puntos = t.endswith(":") and len(t) <= 80
    return bool(mayus or numerado or dos_puntos)


def _dividir_apartados(lineas) -> list[Apartado]:
    apartados: list[Apartado] = []
    titulo, cuerpo = "Inicio", []

    def cerrar():
        if cuerpo:
            txt = ""
            for linea in cuerpo:  # une líneas cortadas (PDF) y separa párrafos
                if not txt:
                    txt = linea
                elif re.search(r"[\.:;!?]$", txt):
                    txt += "\n" + linea
                else:
                    txt += " " + linea
            apartados.append(Apartado(titulo, txt.strip()))

    for k, (t, es_titulo) in enumerate(lineas):
        if es_titulo is None:
            es_titulo = _parece_titulo(t)
            if not es_titulo and len(t) <= 70 and not re.search(r"[\.,;]$", t) and t[:1].isupper() \
                    and k + 1 < len(lineas) and len(lineas[k + 1][0]) >= 60 \
                    and not re.match(r"^[^:]{2,45}:\s", t):
                es_titulo = True
        # "Tema: texto largo" en una misma línea -> apartado propio
        m = re.match(r"^([^:]{3,70}):\s+(.{100,})$", t)
        if not es_titulo and re.match(r"^[^:]{2,45}:\s+.{1,99}$", t):
            continue  # dato "Etiqueta: valor" (identificación), no es un apartado
        if not es_titulo and m:
            cerrar()
            titulo, cuerpo = m.group(1), [m.group(2)]
            continue
        if es_titulo:
            cerrar()
            titulo, cuerpo = t.rstrip(":"), []
        else:
            cuerpo.append(t)
    cerrar()
    return apartados


# --------------------------------------------------------------------------- propuesta de valores
PATRONES_ID = {
    "nombre_estudiante": r"(?:nombre(?:s)?(?: y apellidos)?(?: completo)?(?: del? (?:la |el )?(?:estudiante|alumn[oa](?:\(a\))?))?|estudiante|alumn[oa](?:\(a\))?)\s*[:\-]\s*(.+)",
    "run_estudiante": r"\b(?:run|rut)\b(?: del? (?:la |el )?(?:estudiante|alumn[oa]))?\s*[:\-]?\s*(\d{1,2}\.?\d{3}\.?\d{3}\s*-\s*[\dkK])",
    "fecha_nacimiento": r"fecha de nacimiento\s*[:\-]\s*([0-9]{1,2}[/\-\.][0-9]{1,2}[/\-\.][0-9]{2,4}|.+)",
    "edad": r"\bedad\b\s*[:\-]\s*(.+)",
    "curso": r"\bcurso(?: actual)?(?: ?/ ?nivel)?\s*[:\-]\s*(.+)",
    "establecimiento": r"(?:establecimiento(?: educacional)?|escuela|colegio|liceo)\s*[:\-]\s*(.+)",
    "rbd": r"\brbd\b\s*[:\-]?\s*([\d\-]+)",
    "director": r"director(?:\(a\)|a)?\s*[:\-]\s*(.+)",
    "nombre_profesional": r"(?:profesional(?: responsable)?|educador(?:a)? diferencial|profesor(?:a)? diferencial|docente(?: pie| diferencial)?|especialista|elaborado por|responsable)\s*[:\-]\s*(.+)",
    "profesion": r"(?:profesi[oó]n|especialidad)\s*[:\-]\s*(.+)",
    "cargo": r"\bcargo\b\s*[:\-]\s*(.+)",
    "fono": r"(?:fono|tel[eé]fono)\s*[:\-]\s*([\d\s\+\-]{6,})",
    "email": r"([\w\.\-]+@[\w\.\-]+\.\w+)",
    "fecha_registro": r"\bfecha(?: de (?:emisi[oó]n|elaboraci[oó]n|informe))?\s*[:\-]\s*([0-9]{1,2}[/\-\.][0-9]{1,2}[/\-\.][0-9]{2,4})",
    "anio": r"\ba[nñ]o(?: escolar| actual| lectivo)?\s*[:\-]?\s*(20\d\d)\b",
    "fecha_diagnostico": r"fecha (?:de )?(?:emisi[oó]n )?(?:del? )?diagn[oó]stico\s*[:\-]\s*(\S+)",
}

TEMAS = {
    "progreso": ["progres", "avance", "logr", "cambio", "evolucion", "fortaleza", "desempeno", "mejor"],
    "dificultad": ["dificultad", "no logr", "debilidad", "por lograr", "en proceso", "descend",
                   "requiere continuar", "necesidad", "nee"],
    "enfasis": ["enfasis", "sugerencia", "recomendac", "proximo periodo", "desafio", "proyeccion",
                "continuar trabajando", "metas", "objetivos"],
    "familia": ["familia", "hogar", "apoderad", "padre", "madre"],
    "lectura": ["lectura", "lector", "leer"],
    "escritura": ["escritura", "escrib", "ortograf", "caligraf"],
    "matematica": ["matematic", "calculo", "operaciones"],
    "lenguaje": ["lenguaje", "comunicacion", "habla", "expresiv", "comprensiv", "fonolog",
                 "morfosint", "semantic", "pragmatic", "oral"],
    "social": ["social", "interaccion", "convivencia", "socioafectiv", "emocional", "afectiv"],
    "cognitiva": ["cognitiv", "atencion", "memoria", "funciones ejecutivas", "razonamiento"],
    "motora": ["motor", "motriz"],
    "sensorial": ["sensorial"],
    "curricular": ["curricular", "asignatura", "academic", "contenidos", "aula", "escolar"],
    "estrategias": ["estrategia", "metodolog"],
    "apoyos": ["apoyo", "adecuacion", "paci"],
    "observaciones": ["observacion", "comentario"],
    "evaluacion": ["instrumento", "prueba", "test", "evaluacion aplicada", "resultados", "puntaje"],
    "conducta": ["conducta", "comportamiento", "autorregulacion", "impulsiv", "hiperactiv"],
    "autonomia": ["autonom", "autocuidado", "habitos", "desempeno personal"],
    "decision": ["egreso", "continuidad", "decision"],
}
VACIAS = set("de la el los las del en y a con para por que su sus se al o un una es lo como".split())


GENERICOS = {"progreso", "dificultad", "enfasis", "observaciones", "apoyos", "decision"}


def temas_de(texto: str) -> set[str]:
    n = norm(texto)
    sin_no = re.sub(r"\bno (logr|alcanz)\w*", " ", n)
    r = {t for t, kws in TEMAS.items()
         if any(re.search(r"\b" + re.escape(k), sin_no if t == "progreso" else n) for k in kws)}
    return r


def peso(temas: set[str]) -> float:
    return sum(1 if t in GENERICOS else 3 for t in temas)


def temas_campo(c: "Campo") -> set[str]:
    t = temas_de(c.etiqueta)
    if len(c.etiqueta) <= 45:
        t |= temas_de(c.contexto)
    return t


def _palabras(texto: str) -> set[str]:
    return {w[:6] for w in re.findall(r"[a-zñ]{4,}", norm(texto)) if w not in VACIAS}


def proponer_valores(campos: list[Campo], ea: EstadoAvance) -> dict[int, object]:
    valores: dict[int, object] = {}

    # 1) Datos de identificación por patrones "Etiqueta: valor"
    encontrados: dict[str, str] = {}
    for linea in ea.texto.splitlines():
        ln = linea.strip()
        for clave, pat in PATRONES_ID.items():
            if clave in encontrados:
                continue
            m = re.search(pat, ln, flags=re.IGNORECASE)
            if m:
                v = limpiar(m.group(1))
                # cortar en el siguiente "Etiqueta:" si viene todo en una línea
                v = re.split(r"\s{2,}|\s\|\s|\s(?=[A-ZÁÉÍÓÚ][\wáéíóú\.\s]{1,25}:)", v)[0].strip(" ,;")
                if v and len(v) <= 120:
                    encontrados[clave] = v
    for c in campos:
        if c.clave and c.clave in encontrados:
            v = encontrados[c.clave]
            if c.clave == "anio" and norm(c.etiqueta).endswith(" 20"):
                v = v[2:]  # "AÑO ESCOLAR 20__"
            valores[c.idx] = v

    # 2) Apartados por tema -> campo de respuesta extensa más parecido
    largos = [c for c in campos if c.tipo == "texto" and c.largo and not c.clave and " · " not in c.etiqueta
              and not norm(c.etiqueta).startswith(("diagnostico", "senale el numero"))]
    asignados: dict[int, list[Apartado]] = {}
    for ap in ea.apartados:
        if norm(ap.titulo) in ("inicio",) and len(ap.contenido) < 80:
            continue
        if len(ap.contenido) < 25:
            continue
        t_ap = temas_de(ap.titulo) or temas_de(ap.contenido[:200])
        if not t_ap:
            continue
        p_ap = _palabras(ap.titulo + " " + ap.contenido[:300])
        mejor, mejor_c = (0.0, 0), None
        for c in largos:
            t_c = temas_campo(c)
            comunes = t_ap & t_c
            if not comunes:
                continue
            puntaje = (peso(comunes) - 0.3 * peso(t_c - t_ap), len(p_ap & _palabras(c.etiqueta)))
            if puntaje > mejor:
                mejor, mejor_c = puntaje, c
        if mejor_c is not None and mejor[0] >= 0.5:
            asignados.setdefault(mejor_c.idx, []).append(ap)

    for idx, aps in asignados.items():
        if len(aps) == 1:
            valores[idx] = aps[0].contenido
        else:
            valores[idx] = "\n".join(f"{a.titulo}: {a.contenido}" for a in aps)
    return valores


# --------------------------------------------------------------------------- rellenar
def _rpr_de(run):
    rpr = run.find(W + "rPr")
    return copy.deepcopy(rpr) if rpr is not None else None


def _poner_texto(fc, valor: str):
    run_ini = ancestro(fc, W + "r")
    p = run_ini.getparent()
    hermanos = list(p)
    i = hermanos.index(run_ini)
    sep, fin = None, None
    for j in range(i + 1, len(hermanos)):
        fcs = hermanos[j].find(W + "fldChar")
        if fcs is not None:
            t = fcs.get(W + "fldCharType")
            if t == "separate" and sep is None:
                sep = j
            elif t == "end":
                fin = j
                break
    if sep is None or fin is None:
        return False
    resultado = [h for h in hermanos[sep + 1:fin] if h.tag == W + "r"]
    rpr = _rpr_de(hermanos[sep])
    for r in resultado:
        p.remove(r)
    nuevo = p.makeelement(W + "r", {})
    if rpr is not None:
        nuevo.append(rpr)
    for k, linea in enumerate(str(valor).split("\n")):
        if k:
            nuevo.append(nuevo.makeelement(W + "br", {}))
        t = nuevo.makeelement(W + "t", {})
        t.text = linea
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        nuevo.append(t)
    hermanos[sep].addnext(nuevo)
    # sin límite de caracteres
    ti = fc.find(W + "ffData/" + W + "textInput")
    if ti is not None:
        for ml in ti.findall(W + "maxLength"):
            ti.remove(ml)
    # que la fila crezca con el texto
    tr = ancestro(fc, W + "tr")
    if tr is not None:
        h = tr.find(W + "trPr/" + W + "trHeight")
        if h is not None and h.get(W + "hRule") == "exact":
            h.set(W + "hRule", "atLeast")
    return True


def _marcar(fc, marcado: bool):
    cb = fc.find(W + "ffData/" + W + "checkBox")
    for ch in cb.findall(W + "checked"):
        cb.remove(ch)
    if marcado:
        el = cb.makeelement(W + "checked", {})
        el.set(W + "val", "1")
        cb.append(el)


_CONTENEDORES_LADO = {"tcBorders", "tblBorders", "pBdr", "tblCellMar", "tcMar", "tblPrEx"}
_LADO = {"start": "left", "end": "right"}


def _compatibilidad_word(datos: bytes) -> bytes:
    """Cambia la notación nueva (start/end) por la clásica (left/right) que entienden
    todas las versiones de Word. Sin esto, Word 2010 o anterior muestra
    'error en la línea 2, columna ...' al abrir el archivo."""
    import zipfile
    from lxml import etree

    zin = zipfile.ZipFile(io.BytesIO(datos))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("word/") and item.filename.endswith(".xml"):
                root = etree.fromstring(data)
                cambiado = False
                for el in root.iter():
                    if not isinstance(el.tag, str) or not el.tag.startswith(W):
                        continue
                    local = el.tag[len(W):]
                    padre = el.getparent()
                    if local in _LADO and padre is not None and padre.tag[len(W):] in _CONTENEDORES_LADO:
                        el.tag = W + _LADO[local]
                        cambiado = True
                    if local == "ind":
                        for a, b in (("start", "left"), ("end", "right"),
                                     ("startChars", "leftChars"), ("endChars", "rightChars")):
                            if el.get(W + a) is not None:
                                el.set(W + b, el.attrib.pop(W + a))
                                cambiado = True
                    if local in ("jc", "lvlJc") and el.get(W + "val") in _LADO:
                        el.set(W + "val", _LADO[el.get(W + "val")])
                        cambiado = True
                if cambiado:
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(item, data)
    return out.getvalue()


_CTRL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")


def rellenar(ruta_plantilla, valores: dict[int, object]) -> bytes:
    d = docx.Document(str(ruta_plantilla))
    comienzos = _comienzos(d.element.body)
    for idx, v in valores.items():
        if idx >= len(comienzos):
            continue
        fc = comienzos[idx]
        if fc.find(W + "ffData/" + W + "checkBox") is not None:
            _marcar(fc, bool(v))
        elif v not in (None, ""):
            _poner_texto(fc, _CTRL.sub("", str(v).replace("\r\n", "\n").replace("\r", "\n")))
    out = io.BytesIO()
    d.save(out)
    return _compatibilidad_word(out.getvalue())


# --------------------------------------------------------------------------- .doc con Word
def word_disponible() -> bool:
    """True solo en Windows con Microsoft Word instalado (en la versión web no existe)."""
    import sys
    if sys.platform != "win32":
        return False
    try:
        import winreg
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CLSID"))
        return True
    except OSError:
        return False


def rellenar_doc_con_word(tipo: str, campos: list[Campo], valores: dict[int, object]) -> bytes:
    """Rellena la plantilla original .doc usando Microsoft Word (solo Windows con Word).
    El resultado conserva exactamente el formato del modelo."""
    import json

    original = CARPETA_PLANTILLAS / "originales" / f"{tipo}.doc"
    script = Path(__file__).parent / "llenar_doc_word.ps1"
    tipos = {c.idx: c.tipo for c in campos}
    lista = []
    for idx, v in valores.items():
        if tipos.get(idx) == "casilla":
            lista.append({"i": idx, "tipo": "casilla", "v": bool(v)})
        elif v not in (None, ""):
            lista.append({"i": idx, "tipo": "texto", "v": _CTRL.sub("", str(v))})
    with tempfile.TemporaryDirectory() as tmp:
        js = Path(tmp) / "valores.json"
        js.write_text(json.dumps({"total": len(campos), "campos": lista}, ensure_ascii=False), encoding="utf-8")
        salida = Path(tmp) / "FUR.doc"
        r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script),
                            str(original.resolve()), str(js), str(salida)],
                           capture_output=True, timeout=300,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        if not salida.exists():
            err = (r.stderr or r.stdout or b"").decode("utf-8", "replace").strip()
            raise RuntimeError(err[-400:] or "Word no generó el archivo")
        return salida.read_bytes()


# --------------------------------------------------------------------------- reglas del colegio
ESTABLECIMIENTO = "Escuela República de Grecia"
PROFESION_RESPONSABLE = "Educadora Diferencial"

TITULOS_PROF = [
    (r"educador[a]?s? diferencial(?:es)?|profesor[a]? diferencial|profesor[a]? de educaci[oó]n diferencial",
     "Educadora Diferencial"),
    (r"psic[oó]log[oa]", "Psicólogo/a"),
    (r"fonoaudi[oó]log[oa]", "Fonoaudiólogo/a"),
    (r"psicopedagog[oa]", "Psicopedagogo/a"),
    (r"terapeuta ocupacional", "Terapeuta Ocupacional"),
    (r"kinesi[oó]log[oa]", "Kinesiólogo/a"),
    (r"asistente social|trabajador[a]? social", "Trabajador/a Social"),
    (r"neur[oó]log[oa](?: infantil)?", "Neurólogo/a"),
    (r"psiquiatra(?: infantil)?", "Psiquiatra"),
    (r"m[eé]dic[oa](?: general| pediatra)?|pediatra", "Médico/a"),
    (r"profesor[a]? jefe|docente de aula|profesor[a]? de aula|profesor[a]? de asignatura", "Profesor/a de aula"),
    (r"coordinador[a]? (?:del? )?pie", "Coordinador/a PIE"),
]
_NOMBRE = r"((?:[A-ZÁÉÍÓÚÑ][a-záéíóúñü]+|[A-ZÁÉÍÓÚÑ]\.)(?:\s+(?:de(?:l| la| los)?\s+)?(?:[A-ZÁÉÍÓÚÑ][a-záéíóúñü]+|[A-ZÁÉÍÓÚÑ]\.)){1,5})"


@dataclass
class Profesional:
    nombre: str
    profesion: str
    contacto: str = ""
    registro: str = ""


def _profesion_de(texto: str) -> str | None:
    n = texto.lower()
    for pat, nombre in TITULOS_PROF:
        if re.search(r"\b(?:" + pat + r")", n):
            return nombre
    return None


def extraer_profesionales(texto: str) -> list[Profesional]:
    """Busca profesionales nombrados en los documentos (psicóloga, fonoaudióloga, educadora diferencial...)."""
    encontrados: list[Profesional] = []
    vistos: set[str] = set()
    lineas = texto.splitlines()
    titulos = "|".join(p for p, _ in TITULOS_PROF)

    def agregar(nombre, profesion, linea):
        nombre = limpiar(nombre)
        palabras = nombre.split()
        if len(palabras) < 2 or norm(nombre) in vistos:
            return
        if _profesion_de(nombre) or re.search(r"\b(estudiante|alumn|informe|apoyo|escuela|colegio)", norm(nombre)):
            return
        vistos.add(norm(nombre))
        mail = re.search(r"[\w\.\-]+@[\w\.\-]+\.\w+", linea)
        fono = re.search(r"\+?\d[\d\s]{7,}\d", linea)
        reg = re.search(r"(?:registro|reg\.)(?:\s+(?:sis|profesional|superintendencia))?\s*(?:n[°º]\.?)?\s*[:\-]?\s*(\d[\d\.\-]{3,})",
                        linea, re.I)
        contacto = " / ".join(x.group(0).strip() for x in (fono, mail) if x)
        encontrados.append(Profesional(nombre, profesion, contacto, reg.group(1) if reg else ""))

    for k, linea in enumerate(lineas):
        # "Psicóloga: Ana Pérez Soto"
        m = re.search(rf"(?i:\b({titulos}))(?:\s*\(a\))?(?:\s+(?:responsable|tratante|del? pie))?\s*[:\-–]\s*{_NOMBRE}", linea)
        if m:
            agregar(m.group(2), _profesion_de(m.group(1)), linea)
        # "Ana Pérez Soto, Psicóloga" / "Ana Pérez Soto – Fonoaudióloga" / "Ana Pérez (Psicóloga)"
        for m in re.finditer(rf"{_NOMBRE}\s*(?:,|–|-|\(|/)\s*(?i:({titulos}))", linea):
            agregar(m.group(1), _profesion_de(m.group(2)), linea)
        # "Profesional responsable: X" + "Profesión: Y"
        m = re.search(rf"(?i:profesional(?: responsable)?|elaborado por|responsable)\s*[:\-]\s*{_NOMBRE}", linea)
        if m:
            prof = None
            for ln in lineas[k:k + 4]:
                mm = re.search(r"(?i:profesi[oó]n|especialidad|cargo)\s*[:\-]\s*(.+)", ln)
                if mm and _profesion_de(mm.group(1)):
                    prof = _profesion_de(mm.group(1))
                    break
            agregar(m.group(1), prof or PROFESION_RESPONSABLE, " ".join(lineas[k:k + 6]))
    # la educadora diferencial (rol de quien completa) va primero
    encontrados.sort(key=lambda p: 0 if p.profesion == "Educadora Diferencial" else 1)
    return encontrados


CASILLAS_DIAG = {
    "DEA": r"dificultad especifica del aprendizaje",
    "DI": r"^discapacidad intelectual",
    "FIL": r"funcionamiento intelectual limitrofe",
    "TDA": r"deficit atencional|trastorno por deficit",
    "TEA": r"^trastorno del espectro autista",
    "TL": r"trastorno especifico del lenguaje|trastorno del lenguaje",
}


def completar_reglas(campos: list[Campo], ea: "EstadoAvance", valores: dict[int, object],
                     tipo: str, n_archivos: int = 1) -> list[Profesional]:
    """Reglas fijas del colegio y datos derivados (rol: educadora diferencial)."""
    import datetime as _dt

    for c in campos:
        if c.tipo != "texto":
            continue
        if c.clave == "establecimiento":
            valores[c.idx] = ESTABLECIMIENTO
        elif c.clave == "profesion" and not valores.get(c.idx):
            valores[c.idx] = PROFESION_RESPONSABLE
        elif c.clave == "fecha_registro" and not valores.get(c.idx):
            valores[c.idx] = _dt.date.today().strftime("%d/%m/%Y")
        elif re.match(r"^n. documentos", norm(c.etiqueta)) and not valores.get(c.idx):
            valores[c.idx] = str(n_archivos)
        elif c.clave == "anio" and not valores.get(c.idx):
            m = re.search(r"\b(?:pie|ano escolar|ano)\s*(20\d\d)\b", norm(ea.texto))
            anio = m.group(1) if m else str(_dt.date.today().year)
            valores[c.idx] = anio[2:] if norm(c.etiqueta).endswith(" 20") else anio
        elif norm(c.etiqueta) == "desde" and not valores.get(c.idx):
            m = re.search(r"(?:ingres\w*|incorpor\w*|participa\w*) (?:al|en el) (?:pie|programa de integracion)"
                          r"[^.\n]{0,40}?\b(20\d\d)\b|en (?:el )?pie desde (?:el (?:ano )?)?(20\d\d)", norm(ea.texto))
            if m:
                valores[c.idx] = m.group(1) or m.group(2)

    # profesionales que participaron
    profesionales = extraer_profesionales(ea.texto)
    resp = next((valores.get(c.idx) for c in campos if c.clave == "nombre_profesional" and valores.get(c.idx)), None)
    if resp and norm(resp) not in {norm(p.nombre) for p in profesionales}:
        contacto = " / ".join(str(valores.get(c.idx)) for c in campos
                              if c.clave in ("fono", "email") and valores.get(c.idx))
        profesionales.insert(0, Profesional(resp, PROFESION_RESPONSABLE, contacto))
    filas: dict[str, list[Campo]] = {}
    for c in campos:
        if c.fila_prof:
            filas.setdefault(c.fila_prof.split("-")[0], []).append(c)
    for _, cs in filas.items():  # cada tabla de profesionales
        orden: list[str] = []
        for c in cs:
            if c.fila_prof not in orden:
                orden.append(c.fila_prof)
        for p, fila in zip(profesionales, orden):
            for c in cs:
                if c.fila_prof != fila:
                    continue
                v = {0: p.nombre, 1: p.profesion, 2: p.contacto, 3: p.registro}.get(c.col_prof, "")
                if v:
                    valores[c.idx] = v

    # casillas evidentes
    profs = {p.profesion for p in profesionales}
    texto_n = norm(ea.texto)
    vistas: set[str] = set()
    for c in campos:
        if c.tipo != "casilla":
            continue
        et = norm(c.etiqueta)
        if et in vistas:  # solo la primera casilla con ese nombre (p. ej. sección de documentos)
            continue
        vistas.add(et)
        if re.search(CASILLAS_DIAG.get(tipo, r"^$"), et):
            if tipo == "TDA" and "hiperkinesia" in et:
                hiper = bool(re.search(r"hiperkines|hiperactiv|tdah|tda-h|tda h", texto_n))
                valores[c.idx] = hiper == ("con hiperkinesia" in et)
            else:
                valores[c.idx] = True
        elif et == "pie":
            valores[c.idx] = True
        elif tipo == "DI" and et in ("leve", "moderado", "grave", "profundo") and re.search(
                r"discapacidad intelectual[^.\n]{0,40}\b" + et[:5], texto_n):
            valores[c.idx] = True
        elif et.startswith("reevaluacion de proceso"):
            valores[c.idx] = True
        elif et in ("psicologica", ". psicologica") and "Psicólogo/a" in profs:
            valores[c.idx] = True
        elif et == "fonoaudiologica" and "Fonoaudiólogo/a" in profs:
            valores[c.idx] = True
        elif et == "pedagogica" and "Educadora Diferencial" in profs:
            valores[c.idx] = True
        elif et == "entrevista a la familia" and re.search(r"entrevista (a la |con la )?(familia|apoderad|madre|padre)", texto_n):
            valores[c.idx] = True
        elif et == "anamnesis" and "anamnesis" in texto_n:
            valores[c.idx] = True
        elif et == "pauta de observacion" and "pauta de observacion" in texto_n:
            valores[c.idx] = True
    return profesionales


def unir_estados(estados: list["EstadoAvance"]) -> "EstadoAvance":
    """Combina varios documentos subidos en uno solo."""
    if len(estados) == 1:
        return estados[0]
    return EstadoAvance("\n".join(e.texto for e in estados), [a for e in estados for a in e.apartados])


# --------------------------------------------------------------------------- III. Evaluación de los apoyos
NOMBRE_DIAG = {
    "DEA": "Dificultad Específica del Aprendizaje",
    "DI": "Discapacidad Intelectual",
    "FIL": "Funcionamiento Intelectual Limítrofe",
    "TDA": "Trastorno por Déficit Atencional",
    "TEA": "Trastorno del Espectro Autista",
    "TL": "Trastorno Específico del Lenguaje",
}

APOYO_CURRICULAR = "Lenguaje y Matemática"
EFECTIVIDAD_CURRICULAR = "Media"

ESTRATEGIAS_DIAG = {
    "DEA": (
        "Se trabajó en codocencia entre la educadora diferencial y los profesores de Lenguaje y Matemática, "
        "planificando clases con el Diseño Universal para el Aprendizaje (DUA). En aula común se utilizaron "
        "instrucciones breves y segmentadas, apoyo visual, organizadores gráficos, lectura compartida y "
        "modelamiento de la escritura. En aula de recursos se reforzaron la conciencia fonológica, la fluidez "
        "y comprensión lectora, la producción de textos y el razonamiento matemático con material concreto. "
        "Se aplicaron evaluaciones diversificadas (más tiempo, lectura de enunciados y apoyo de la docente) "
        "y se entregaron orientaciones a la familia para reforzar la lectura diaria en el hogar."
    ),
    "DI": (
        "Se trabajó en codocencia entre la educadora diferencial y el equipo de aula con un Plan de Apoyo "
        "Individual (PAI) y adecuaciones curriculares en objetivos priorizados de Lenguaje y Matemática. Se "
        "utilizaron material concreto y visual, aprendizaje paso a paso con modelamiento, rutinas "
        "anticipadas, refuerzo positivo y actividades funcionales ligadas a la vida diaria. En aula de "
        "recursos se fortalecieron la lectoescritura funcional, el cálculo y las habilidades de autonomía. "
        "Se diversificaron las evaluaciones y se coordinó con la familia el trabajo de hábitos y autonomía "
        "en el hogar."
    ),
    "FIL": (
        "Se trabajó en codocencia entre la educadora diferencial y los docentes de aula, aplicando estrategias "
        "del Diseño Universal para el Aprendizaje (DUA). Se usaron instrucciones simples y graduadas, apoyo "
        "visual, material concreto, ejemplos resueltos y repaso frecuente de los contenidos clave. En aula de "
        "recursos se reforzaron la comprensión lectora, la producción escrita y la resolución de problemas "
        "matemáticos, junto con estrategias de memoria y organización. Se aplicaron evaluaciones "
        "diversificadas y se mantuvo comunicación con la familia para apoyar los hábitos de estudio."
    ),
    "TDA": (
        "Se trabajó en codocencia entre la educadora diferencial y el equipo de aula, ubicando al estudiante "
        "cerca de la docente y lejos de distractores. Se usaron instrucciones cortas y una a la vez, "
        "segmentación de las tareas en pasos, agendas y rutinas visuales, pausas activas, tiempos acotados y "
        "refuerzo positivo inmediato. En aula de recursos se trabajaron la atención sostenida, las funciones "
        "ejecutivas (planificación y organización) y la autorregulación, junto con los contenidos de Lenguaje "
        "y Matemática. Se diversificaron las evaluaciones (más tiempo y supervisión) y se acordaron con la "
        "familia rutinas de estudio en el hogar."
    ),
    "TEA": (
        "Se trabajó en codocencia entre la educadora diferencial, los docentes y los profesionales de apoyo, "
        "anticipando cambios de rutina mediante agendas y apoyos visuales. Se utilizaron instrucciones claras "
        "y concretas, historias sociales, organización estructurada del espacio y del tiempo, y los intereses "
        "del estudiante como motivación. En aula de recursos se reforzaron la comunicación, las habilidades "
        "sociales, la regulación emocional y los contenidos de Lenguaje y Matemática. Se ofrecieron espacios "
        "de calma ante la sobrecarga sensorial, se diversificaron las evaluaciones y se coordinaron "
        "estrategias comunes con la familia."
    ),
    "TL": (
        "Se trabajó en codocencia entre la educadora diferencial, la fonoaudióloga y los docentes de aula. Se "
        "usaron apoyos visuales, instrucciones breves con modelamiento del lenguaje, ampliación de vocabulario "
        "por temas, lectura compartida y preguntas guiadas para favorecer la comprensión. En aula de recursos "
        "se reforzaron la conciencia fonológica, la expresión oral, la comprensión de textos y la producción "
        "escrita, junto con los aprendizajes de Matemática. Se diversificaron las evaluaciones (lectura de "
        "enunciados y respuestas orales) y se entregaron orientaciones a la familia para estimular el "
        "lenguaje en el hogar."
    ),
}

NUEVOS_APOYOS_DIAG = {
    "DEA": "incorporar un plan de lectura diaria con monitoreo de la velocidad y la comprensión lectora, "
           "talleres de producción de textos con pautas de escritura y el uso de material concreto y "
           "estrategias de resolución de problemas en Matemática",
    "DI": "fortalecer las adecuaciones curriculares de su PAI en Lenguaje y Matemática, incorporar más "
          "actividades funcionales de la vida diaria y ampliar el trabajo de autonomía y habilidades sociales",
    "FIL": "incorporar estrategias de estudio y memoria, guías con ejemplos resueltos, mayor uso de "
           "material concreto en Matemática y apoyo sistemático en comprensión lectora",
    "TDA": "incorporar el uso de agenda y listas de verificación, tiempos de trabajo más cortos con pausas "
           "activas y un trabajo sistemático de funciones ejecutivas y autorregulación",
    "TEA": "incorporar más apoyos visuales y anticipación de rutinas, un trabajo específico de habilidades "
           "sociales y comunicativas, y estrategias de regulación emocional en el aula",
    "TL": "mantener el trabajo coordinado con fonoaudiología e incorporar apoyos visuales para el vocabulario, "
          "la comprensión de instrucciones y la producción oral y escrita",
}

DIFICULTADES_DEFECTO = {
    "DEA": "la lectura, la escritura y el razonamiento matemático",
    "DI": "los aprendizajes de Lenguaje y Matemática y la autonomía",
    "FIL": "la comprensión lectora, la producción escrita y la resolución de problemas",
    "TDA": "la atención sostenida, la organización de sus tareas y la autorregulación",
    "TEA": "la comunicación, la interacción social y la flexibilidad ante los cambios",
    "TL": "el lenguaje oral, la comprensión lectora y la producción escrita",
}

AREAS = [
    (r"comprension lector|comprende|comprension de (textos|lectura)", "comprensión lectora"),
    (r"velocidad lector|fluidez|\blee\b|\blectura\b", "lectura"),
    (r"produccion de textos|textos escritos|redacci|escritura|escrib", "producción escrita"),
    (r"ortograf", "ortografía"),
    (r"resolucion de problemas|problemas matematic", "resolución de problemas matemáticos"),
    (r"calculo|adicion|sustraccion|multiplicac|matematic", "cálculo y razonamiento matemático"),
    (r"conciencia fonolog|segmentacion silabic", "conciencia fonológica"),
    (r"lenguaje oral|expresion oral|vocabulario|lenguaje expresiv|lenguaje comprensiv", "lenguaje oral"),
    (r"atencion|concentraci", "atención y concentración"),
    (r"funciones ejecutivas|planificaci|organizaci", "funciones ejecutivas"),
    (r"autorregulaci|conducta|impulsiv|frustraci", "autorregulación"),
    (r"participaci|levanta la mano|trabaja en grupo", "participación en clases"),
    (r"social|interaccion|companer", "relación con sus compañeros"),
    (r"autonom", "autonomía"),
    (r"autoestima|motivad|segur", "motivación y seguridad personal"),
]


def _areas(texto: str) -> list[str]:
    n = norm(texto)
    r: list[str] = []
    for pat, nombre in AREAS:
        if re.search(pat, n) and nombre not in r:
            r.append(nombre)
    return [a for a in r if _REDUNDANTES.get(a) not in r]


_REDUNDANTES = {"lectura": "comprensión lectora",
                "cálculo y razonamiento matemático": "resolución de problemas matemáticos"}


def _lista(items: list[str]) -> str:
    items = items[:4]
    return items[0] if len(items) == 1 else ", ".join(items[:-1]) + " y " + items[-1]


_PLANTILLA_TXT = re.compile(r"^(describa|senale|refierase|indique|registre|considerando)")


def parrafo_nuevos_apoyos(ea: "EstadoAvance", tipo: str, nombre: str = "") -> str:
    """Interpreta el estado de avance y redacta un párrafo como educadora diferencial."""
    prog, dif = "", ""
    for ap in ea.apartados:
        cont = ap.contenido.strip()
        if len(cont) < 25 or _PLANTILLA_TXT.match(norm(cont)):
            continue
        t = norm(ap.titulo)
        if re.search(r"no logr|dificultad|necesidad|debilidad|enfasis|sugerencia|desafio|por lograr", t):
            dif += " " + cont
        elif re.search(r"avance|progres|logr|fortaleza|evaluacion", t):
            prog += " " + cont
    # frases con "persisten/aún presenta/dificultad" dentro de los avances también son necesidades
    for frase in re.split(r"(?<=[.;])\s+", prog):
        if re.search(r"persist|aun presenta|dificultad|requiere|no logr", norm(frase)):
            dif += " " + frase
    a_dif = _areas(dif)
    a_prog = [a for a in _areas(prog) if a not in a_dif] or _areas(prog)
    quien = nombre.split()[0] if nombre else "el/la estudiante"
    diag = NOMBRE_DIAG.get(tipo, "")
    partes = ["Desde la educación diferencial, y a partir del análisis del estado de avance y de los "
              "informes del equipo, "]
    if a_prog:
        partes.append(f"se observa que {quien} ha logrado avances en {_lista(a_prog)}, lo que muestra una "
                      "respuesta positiva a los apoyos entregados durante el período. ")
    else:
        partes.append(f"se observa que {quien} ha respondido de manera favorable a los apoyos entregados "
                      "durante el período. ")
    partes.append(f"Sin embargo, aún presenta necesidades de apoyo en {_lista(a_dif) if a_dif else DIFICULTADES_DEFECTO.get(tipo, 'algunas áreas del currículo')}"
                  + (f", asociadas a su {diag}. " if diag else ". "))
    partes.append(f"Por ello, se considera que sí requiere nuevos apoyos para favorecer su aprendizaje y "
                  f"participación: {NUEVOS_APOYOS_DIAG.get(tipo, 'reforzar los apoyos en Lenguaje y Matemática')}. ")
    partes.append("Estos apoyos complementarán los ya implementados en aula común y aula de recursos, y su "
                  "efectividad se revisará en conjunto con el equipo de aula y la familia durante el próximo período.")
    return "".join(partes)


def completar_evaluacion_apoyos(campos: list[Campo], ea: "EstadoAvance", valores: dict[int, object], tipo: str):
    """Punto III: ámbitos, fila CURRICULAR, estrategias y nuevos apoyos."""
    # fila CURRICULAR (apoyo, efectividad, continuidad SI)
    fila_cur = None
    for c in campos:
        et = norm(c.etiqueta)
        if not re.match(r"^curricular(es)?( · |$)", et):
            continue
        fila_cur = c.idx if fila_cur is None else fila_cur
        if c.tipo == "texto" and " · " not in et:
            valores[c.idx] = APOYO_CURRICULAR
        elif c.tipo == "texto" and et.endswith("· efectividad"):
            valores[c.idx] = EFECTIVIDAD_CURRICULAR
        elif c.tipo == "casilla" and et.endswith("· si"):
            valores[c.idx] = True
        elif c.tipo == "casilla" and et.endswith("· no"):
            valores[c.idx] = False
    # ámbitos generales: "curricular general" y "otro(s)" justo antes de la tabla
    if fila_cur is not None:
        previos = [c for c in campos if fila_cur - 30 <= c.idx < fila_cur and c.tipo == "casilla"]
        cg = next((c for c in previos if norm(c.etiqueta) == "curricular general"), None)
        if cg is not None:
            valores[cg.idx] = True
            otro = next((c for c in previos if c.idx > cg.idx and norm(c.etiqueta).startswith("otro")), None)
            if otro is not None:
                valores[otro.idx] = True
    nombre = next((str(valores[c.idx]) for c in campos if c.clave == "nombre_estudiante" and valores.get(c.idx)), "")
    for c in campos:
        if c.tipo != "texto":
            continue
        et = norm(c.etiqueta)
        if re.match(r"^describa (brevemente )?las estrategias de trabajo", et):
            previo = str(valores.get(c.idx) or "").strip()
            texto = ESTRATEGIAS_DIAG.get(tipo, "")
            if previo and not _PLANTILLA_TXT.match(norm(previo)) and norm(previo)[:60] not in norm(texto):
                # primero lo que efectivamente se hizo según el estado de avance; luego el marco general
                propio = " ".join(pulir(p, nombre) for p in re.split(r"\n+", previo) if p.strip())
                texto = propio + "\n\nComo marco general del trabajo con estudiantes con " + \
                    NOMBRE_DIAG.get(tipo, "NEE") + ": " + texto[0].lower() + texto[1:]
            valores[c.idx] = texto
        elif re.search(r"requiere (nuevos|otros) apoyos|describa los nuevos apoyos", et):
            valores[c.idx] = parrafo_nuevos_apoyos(ea, tipo, nombre)


# --------------------------------------------------------------------------- redacción técnica (rol: educación diferencial)
# Reescribe lo que viene en los informes con un lenguaje técnico-pedagógico y completa los campos
# que quedan en blanco con textos propios de la educación diferencial. No usa servicios externos.

AREAS_R = {
    "lectura": r"\blee\b|lectur|lector|\bleer\b|decodific|fluidez|palabras por minuto|comprension de textos|"
               r"textos breves|inferencia|informacion explicita|objetivos de lenguaje",
    "escritura": r"escrit|escrib|ortograf|caligraf|produccion de textos|redact|omision|sustitucion|"
                 r"segmentacion (?!silabic)",
    "matematica": r"matematic|calculo|numer|adicion|sustraccion|multiplic|division|problemas matematic|"
                  r"resolucion de problemas|\bsum[ao]|\brest[ao]",
    "expresivo": r"expresiv|vocabulario|articula|morfosint|relat|narra|\bhabla\b",
    "comprensivo": r"comprensiv|comprende (instrucciones|ordenes|preguntas)|comprension oral|instrucciones",
    "pragmatico": r"pragmatic|comunicativ|turnos (de habla|conversacional)|conversaci|intencion comunicativa",
    "fonologico": r"fonolog|silabic",
    "atencion": r"atencion|atencional|concentra|distrae|distraccion",
    "impulsividad": r"impulsiv|esperar (su )?turno|respeta\w* (los )?turnos|interrump|autorregul|frustraci",
    "hiperactividad": r"inquiet|hiperactiv|se levanta",
    "social": r"social|companer|\bpares\b|interacc|en grupo|convivencia",
    "emocional": r"emocion|autoestima|motivad|motivacion|\bsegur|confianza",
    "conducta": r"conduct|comportamiento|normas|rutinas|regulaci",
    "autonomia": r"autonom|autocuidado|habitos|independ|vida diaria|menor apoyo",
    "participacion": r"particip|levanta la mano|opina",
    "familia": r"familia|madre|padre|apoderad|hogar|en casa|tutor",
    "sensorial": r"sensorial|tactil|vestibular|ruido",
    "motora": r"motor[ae]?s?\b|motric|grafomot",
    "cognitiva": r"cognitiv|memoria|razonamiento logico|funciones ejecutivas|planific|wisc|wppsi|\bcit\b|"
                 r"coeficiente intelectual|rango promedio",
    "comunicacion": r"comunicaci|verbal|lenguaje oral",
}
AREA_NOMBRE = {
    "lectura": "lectura", "escritura": "escritura", "matematica": "matemática",
    "expresivo": "lenguaje expresivo", "comprensivo": "comprensión del lenguaje",
    "pragmatico": "uso social del lenguaje", "fonologico": "conciencia fonológica", "atencion": "atención",
    "impulsividad": "autorregulación", "hiperactividad": "control de la inquietud motora",
    "social": "interacción social", "emocional": "motivación y seguridad personal",
    "conducta": "adaptación a normas y rutinas", "autonomia": "autonomía", "participacion": "participación en clases",
    "familia": "participación familiar", "sensorial": "procesamiento sensorial", "motora": "habilidades motoras",
    "cognitiva": "habilidades cognitivas", "comunicacion": "comunicación",
}
ENFASIS_AREA = {
    "lectura": "Fortalecer la fluidez y la comprensión lectora, avanzando hacia la realización de inferencias y la lectura de textos más extensos.",
    "escritura": "Fortalecer la producción de textos con coherencia y cohesión, la ortografía y la correcta segmentación de palabras.",
    "matematica": "Reforzar la resolución de problemas, el cálculo y la comprensión de las operaciones con apoyo de material concreto.",
    "expresivo": "Ampliar el vocabulario y favorecer la construcción de oraciones completas y relatos ordenados.",
    "comprensivo": "Fortalecer la comprensión de instrucciones, preguntas y textos orales de complejidad creciente.",
    "pragmatico": "Favorecer el respeto de turnos, la mantención del tema en la conversación y el uso del lenguaje en distintos contextos.",
    "fonologico": "Reforzar la conciencia fonológica, especialmente la segmentación y manipulación de sílabas y fonemas.",
    "atencion": "Favorecer la atención sostenida mediante tareas segmentadas, pausas activas y apoyos visuales.",
    "impulsividad": "Fortalecer la autorregulación y el respeto de turnos mediante normas claras, anticipación y refuerzo positivo.",
    "hiperactividad": "Canalizar la inquietud motora con pausas activas, responsabilidades dentro de la sala y tiempos de trabajo acotados.",
    "social": "Favorecer la interacción con sus pares mediante el trabajo colaborativo y juegos reglados.",
    "emocional": "Fortalecer su autoestima académica y la tolerancia a la frustración frente a tareas desafiantes.",
    "conducta": "Mantener rutinas claras y anticipadas, y reforzar positivamente el cumplimiento de normas.",
    "autonomia": "Promover la autonomía en sus rutinas escolares y en la organización de sus materiales.",
    "participacion": "Promover su participación activa en clases, dando oportunidades para opinar y exponer.",
    "familia": "Mantener la comunicación periódica con el equipo PIE y reforzar en el hogar los hábitos de estudio y la lectura diaria.",
    "sensorial": "Anticipar situaciones de sobrecarga sensorial y ofrecer espacios de calma cuando lo requiera.",
    "motora": "Reforzar la motricidad fina y la grafomotricidad mediante actividades graduadas.",
    "cognitiva": "Fortalecer las funciones ejecutivas, la memoria de trabajo y las estrategias de planificación.",
    "comunicacion": "Favorecer la comunicación funcional en distintos contextos, apoyándose en recursos visuales.",
}
AREAS_DIAG = {
    "DEA": ["lectura", "escritura", "matematica"],
    "DI": ["autonomia", "social", "lectura", "matematica"],
    "FIL": ["lectura", "escritura", "matematica", "cognitiva"],
    "TDA": ["atencion", "impulsividad", "conducta"],
    "TEA": ["comunicacion", "social", "conducta"],
    "TL": ["expresivo", "comprensivo", "pragmatico"],
}
AMBITOS_OTROS = {
    "DEA": "Lectoescritura y razonamiento matemático", "DI": "Autonomía y habilidades adaptativas",
    "FIL": "Funciones cognitivas y hábitos de estudio", "TDA": "Atención y funciones ejecutivas",
    "TL": "Lenguaje oral y comprensión", "TEA": "Comunicación y habilidades sociales",
}
RECOMENDACIONES_AULA = {
    "DEA": "entregar instrucciones breves, leer en voz alta los enunciados, otorgar más tiempo en las evaluaciones y apoyar la escritura con pautas y modelos",
    "DI": "priorizar objetivos funcionales según su PAI, utilizar material concreto y visual, y evaluar de manera diversificada",
    "FIL": "graduar la complejidad de las tareas, utilizar ejemplos resueltos y repasar con frecuencia los contenidos clave",
    "TDA": "ubicarle cerca de la docente, segmentar las tareas, incorporar pausas activas y reforzar positivamente sus logros",
    "TEA": "anticipar los cambios de rutina, utilizar apoyos visuales e instrucciones concretas, y respetar sus tiempos de regulación",
    "TL": "utilizar apoyos visuales, modelar el lenguaje, verificar la comprensión de instrucciones y permitir respuestas orales",
}

_COLOQUIAL = [
    (r"\bmuy bien\b", "de forma destacada"), (r"\bbien\b", "adecuadamente"),
    (r"\ble cuesta(n)?\b", "presenta dificultades para"), (r"\bno sabe\b", "aún no logra"),
    (r"\bno puede\b", "aún no logra"), (r"\bsabe\b", "logra"), (r"\bmás o menos\b", "parcialmente"),
    (r"\bla mam[aá]\b", "la madre"), (r"\bel pap[aá]\b", "el padre"), (r"\bmam[aá]\b", "madre"), (r"\bpap[aá]\b", "padre"),
    (r"\bse porta mal\b", "presenta conductas disruptivas"),
    (r"\bno pone atenci[oó]n\b", "presenta dificultades para mantener la atención"),
    (r"\bflojo\b|\bfloja\b", "con baja motivación"), (r"\bharto\b", "bastante"), (r"\bla t[ií]a\b", "la educadora"),
    (r"\bprofe\b", "docente"), (r"\bhemos trabajado\b", "se ha trabajado"), (r"\btrabajamos\b", "se trabajó"),
    (r"\brealizamos\b", "se realizó"), (r"\bobservamos\b", "se observa"), (r"\bhemos observado\b", "se ha observado"),
    (r"\bsugerimos\b", "se sugiere"), (r"\brecomendamos\b", "se recomienda"), (r"\baplicamos\b", "se aplicó"),
]
_TILDES = {
    "mas": "más", "tambien": "también", "ademas": "además", "matematica": "matemática", "matematicas": "matemáticas",
    "numeros": "números", "numero": "número", "dificil": "difícil", "facil": "fácil", "rapido": "rápido",
    "rapida": "rápida", "lapiz": "lápiz", "periodo": "período", "basico": "básico",
    "academico": "académico", "academica": "académica", "logico": "lógico", "silabas": "sílabas", "silaba": "sílaba",
    "dia": "día", "dias": "días", "aun": "aún", "todavia": "todavía",
    "ortografia": "ortografía", "caligrafia": "caligrafía", "psicologa": "psicóloga", "fonoaudiologa": "fonoaudióloga",
    "fonologica": "fonológica", "comprension": "comprensión", "atencion": "atención",
}
_ENCABEZADOS = re.compile(r"\s(?=(?:Familia|Sugerencias|Dificultades|Avances|Logros|Observaciones|Fortalezas|"
                          r"Debilidades|Estrategias|Desafíos|Desafios)\b)")
_INSTRUCCION = re.compile(r"\b(describa|senale|senalar|indique|registre|refierase|resuma|adjunte|marque con|"
                          r"escriba con letra|este recuadro|incluya si)\b")
_DIF = re.compile(r"\b(aun|todavia)\b|persist|dificultad|no logra|no ha logrado|por lograr|en proceso|descendid|"
                  r"bajo lo esperado|requiere apoyo|errores|le cuesta")
_ENF = re.compile(r"enfasis|se sugiere|se recomienda|recomend|sugerencia|"
                  r"^(mantener|continuar|reforzar|priorizar|fortalecer|favorecer|trabajar|potenciar)\b")
_EVAL = re.compile(r"se aplic|evaluacion (psicologica|fonoaudiologica|pedagogica|psicopedagogica)|\bwisc|\btest\b|"
                   r"prueba|puntaje|percentil|protocolo|instrumento|rango (promedio|normal)")
_ESTRAT = re.compile(r"codocencia|se trabaj|estrategia|organizadores|aula de recursos|sesiones")


def pulir(texto: str, nombre: str = "") -> str:
    """Mejora la redacción de una frase: lenguaje técnico, mayúscula inicial y punto final."""
    t = re.sub(r"\s+", " ", str(texto or "")).strip(" -•*·\t")
    if not t:
        return ""
    for pat, rep in _COLOQUIAL:
        t = re.sub(pat, rep, t, flags=re.IGNORECASE)
    t = re.sub(r"\b(\w{2,})([cs])ion\b", r"\1\2ión", t)
    for sin, con in _TILDES.items():
        t = re.sub(r"\b" + sin + r"\b", con, t)
        t = re.sub(r"\b" + sin.capitalize() + r"\b", con.capitalize(), t)
    if nombre:
        t = re.sub(r"^(el niño|la niña|el alumno|la alumna|el estudiante|la estudiante|el menor|la menor)\b",
                   nombre.split()[0], t, flags=re.IGNORECASE)
        partes = nombre.split()
        if len(partes) > 1:
            t = t.replace(nombre, partes[0])
    t = re.sub(r"^(reforzar|mantener|continuar|fortalecer|favorecer|trabajar|potenciar|dar|priorizar|estimular|"
               r"promover|apoyar|incorporar)\b", lambda m: "Se sugiere " + m.group(1).lower(), t, flags=re.IGNORECASE)
    t = re.sub(r"\s+([,.;:])", r"\1", t).rstrip(" ,;:")
    if not t:
        return ""
    t = t[0].upper() + t[1:]
    if t[-1] not in ".!?":
        t += "."
    return t


CURRIC = ["lectura", "escritura", "matematica", "fonologico"]
DESARROLLO = ["participacion", "social", "emocional", "conducta", "autonomia", "atencion", "impulsividad"]
_ASIGNATURA = re.compile(r"lenguaje y (?:comunicacion|literatura)|ciencias naturales|historia|asignatura|"
                         r"objetivos de (?:lenguaje|matematica)|\bmatematica\b|\bingles\b")
_TITULO_EVAL = re.compile(r"^(?:evaluacion|reevaluacion|informe)\s+(psicologic\w*|fonoaudiologic\w*|psicopedagogic\w*|"
                          r"pedagogic\w*|medic\w*|neurologic\w*|terapia ocupacional\w*|social\w*)")
_MEDIDA = re.compile(r"palabras por minuto|tramo|nivel lector|puntaje|percentil|\d+\s?%|rango|"
                     r"esperado para su edad|nota|promedio")
_FUENTES = {"psicologic": "psicológica", "fonoaudiologic": "fonoaudiológica", "psicopedagogic": "psicopedagógica",
            "pedagogic": "pedagógica", "medic": "médica", "neurologic": "neurológica", "social": "social",
            "terapia ocupacional": "de terapia ocupacional"}
SIN_ANTECEDENTES = ("No se registran antecedentes de esta área en los informes del período. "
                    "Completar con la observación directa del equipo de aula.")


def _areas_texto(n: str) -> set:
    """Áreas que menciona un texto normalizado (el nombre de la asignatura «Lenguaje y Comunicación» no cuenta)."""
    n = re.sub(r"lenguaje y (?:comunicacion|literatura)", " ", n)
    return {a for a, p in AREAS_R.items() if re.search(p, n)}


@dataclass
class Oracion:
    texto: str
    areas: set
    polaridad: str  # logro | dificultad | enfasis
    evaluacion: bool
    estrategia: bool
    asignatura: bool = False
    lead: str = ""      # comienzo común cuando la oración original enumeraba varias áreas
    item: str = ""      # elemento de la enumeración
    grupo: int = 0      # oración original de la que proviene
    orden: int = 0
    fuente: str = ""    # tipo de evaluación del apartado (psicológica, fonoaudiológica, ...)


_ART = r"(?:en\s+)?(?:la|el|los|las)\s"
_ENUM = re.compile(r"^(?P<lead>.*?\b(?:en|a)\s)(?P<items>(?:la|el|los|las)\s.+)$", re.I)
_SEP = re.compile(r",\s+(?:y\s+)?(?=" + _ART + r")|\s+y\s+(?=" + _ART + r")", re.I)
_CORTE = re.compile(r"\s+y\s+(?=en\s+(?:matem[aá]tica|lenguaje|lectura|escritura|ciencias)\b)", re.I)


def _clausulas(frase: str) -> list[tuple[str, str]]:
    """Divide una oración que enumera aspectos de áreas distintas («dificultades en X, en Y y en Z»)
    para poder llevar cada aspecto solo al apartado del FUR que le corresponde."""
    f = frase.strip().rstrip(".")
    partes = _CORTE.split(f)
    if len(partes) > 1:
        res = []
        for p in partes:
            res += _clausulas(p[0].upper() + p[1:])
        if len({frozenset(_areas_texto(norm(ld + it))) for ld, it in res}) > 1:
            return res
        return [("", f)]
    m = _ENUM.match(f)
    if m:
        items = [re.sub(r"^en\s+", "", i, flags=re.I) for i in _SEP.split(m.group("items"))]
        if len(items) > 1 and len({frozenset(_areas_texto(norm(i))) for i in items}) > 1:
            return [(m.group("lead"), i) for i in items]
    return [("", f)]


def _oraciones(ea: "EstadoAvance", nombre: str) -> list[Oracion]:
    vistas, r = set(), []
    grupo = 0
    for ap in ea.apartados:
        tit = norm(ap.titulo)
        if _INSTRUCCION.search(tit):
            continue
        m_ev = _TITULO_EVAL.match(tit)
        fuente_ap = ""
        if m_ev and "apoyo" not in tit:
            fuente_ap = next((v for k, v in _FUENTES.items() if m_ev.group(1).startswith(k)), m_ev.group(1))
        areas_tit = _areas_texto(tit) - {"participacion"} if not re.search(r"familia|hogar", tit) else set()
        for linea in ap.contenido.splitlines():
            if "|" in linea or _INSTRUCCION.search(norm(linea)):
                continue  # tablas o instrucciones de formularios
            piezas, tit_local = [], tit
            for trozo in _ENCABEZADOS.split(linea):
                m = re.match(r"(Familia|Sugerencias|Dificultades|Avances|Logros|Observaciones|Fortalezas|Debilidades|"
                             r"Estrategias|Desaf[ií]os)\b[:\s]*", trozo)
                if m:
                    tit_local = norm(m.group(1))
                    trozo = trozo[m.end():]
                piezas += [(f, tit_local) for f in re.split(r"(?<=[.;!?])\s+", trozo)]
            for frase, tit_f in piezas:
                n = norm(frase)
                if len(n) < 20 or n in vistas or _DATOS.search(n):
                    continue
                vistas.add(n)
                pulida = pulir(frase, nombre)
                n_frase = norm(pulida)
                grupo += 1
                es_eval = bool(_EVAL.search(n_frase))
                es_estr = bool(_ESTRAT.search(n_frase)) or "estrategia" in tit_f
                for lead, item in _clausulas(pulida):
                    texto = (lead + item).strip()
                    texto = texto[0].upper() + texto[1:] + "."
                    n = norm(texto)
                    areas = _areas_texto(n) or set(areas_tit)
                    if "familia" in tit_f or "hogar" in tit_f:
                        areas.add("familia")
                    if _ENF.search(n) or re.search(r"sugerencia|enfasis|proximo periodo", tit_f):
                        pol = "enfasis"
                    elif _DIF.search(n) or re.search(r"no logr|dificultad", tit_f):
                        pol = "dificultad"
                    else:
                        pol = "logro"
                    r.append(Oracion(texto, areas, pol, es_eval, es_estr, bool(_ASIGNATURA.search(n)),
                                     lead, item, grupo, len(r), fuente_ap))
    return r


def _render(lista: list[Oracion]) -> list[str]:
    """Vuelve a unir en una sola oración los aspectos de una misma enumeración."""
    salida, grupos = [], {}
    for o in sorted(lista, key=lambda o: o.orden):
        if o.lead:
            if o.grupo in grupos:
                grupos[o.grupo].append(o.item)
                continue
            grupos[o.grupo] = [o.item]
            salida.append(("g", o.grupo, o.lead))
        else:
            salida.append(("t", o.texto, ""))
    textos = []
    for kind, val, lead in salida:
        if kind == "g":
            items = grupos[val]
            t = lead + (items[0] if len(items) == 1 else ", ".join(items[:-1]) + " y " + items[-1])
            textos.append(t[0].upper() + t[1:] + ".")
        else:
            textos.append(val)
    return textos


_DATOS = re.compile(r"\d[\d\s]{6,}|@|\bfono\b|equipo que particip|\brun\b|\brut\b|fecha de nacimiento")
_INSTRUMENTOS = re.compile(r"\b(?:WISC|WPPSI|WAIS|ADOS|ADI-R|M-CHAT|TEPSI|TECAL|STSG|PECFO|IDTEL|TEPROSIF|"
                           r"EVAL[UÚ]A|CLP|CEPA|CONNERS|SNAP|PROLEC|PROESC|ABAS|ICAP|VINELAND|BRIEF|BEVTA)"
                           r"(?:[-‑ ]?(?:[IVX]+|\d+|R))?\b")
# qué área evalúa cada instrumento (para no poner un test cognitivo en el área motora, por ejemplo)
_AREA_INSTRUMENTO = [
    (r"WISC|WPPSI|WAIS", {"cognitiva"}),
    (r"TECAL|STSG|PECFO|IDTEL|TEPROSIF|BEVTA|TEPSI", {"comunicacion", "expresivo", "comprensivo", "pragmatico"}),
    (r"ADOS|ADI|M-CHAT", {"comunicacion", "social", "conducta"}),
    (r"EVAL|CLP|PROLEC|PROESC|CEPA", {"lectura", "escritura", "matematica"}),
    (r"CONNERS|SNAP|BRIEF", {"atencion", "conducta", "impulsividad", "cognitiva"}),
    (r"ABAS|ICAP|VINELAND", {"autonomia", "social", "conducta"}),
]
_CONECTORES = ["", "Asimismo, ", "", "Además, ", "", "Por otra parte, "]


def _unir(frases: list[str], proteger: set[str]) -> str:
    salida = []
    for i, f in enumerate(frases):
        con = _CONECTORES[i % len(_CONECTORES)] if i else ""
        primera = f.split()[0] if f.split() else ""
        if con and primera not in proteger and not primera.isupper() and len(primera) > 1:
            f = f[0].lower() + f[1:]
        elif con:
            con = ""
        salida.append(con + f)
    return " ".join(salida)


def _areas_campo(texto: str) -> list[str] | None:
    n = norm(texto)
    reglas = [
        (r"aprendizajes (\()?curriculares (y|y/o) de desarrollo", CURRIC + ["_desarrollo"]),
        (r"aprendizajes curriculares|asignaturas en las que", CURRIC),
        (r"habilidades para aprender y (para )?participar", ["participacion", "social", "atencion", "autonomia",
                                                            "emocional", "conducta"]),
        (r"comportamiento en aula|interaccion con pares", ["atencion", "impulsividad", "hiperactividad", "conducta", "social"]),
        (r"comunicacion verbal|lenguaje y comunicacion", ["expresivo", "comprensivo", "pragmatico", "comunicacion"]),
        (r"^en la lectura$", ["lectura"]), (r"^en la escritura$", ["escritura"]),
        (r"matematic", ["matematica"]) if len(n) < 45 else (r"^$", []),
        (r"^atencion$", ["atencion"]), (r"^impulsividad$", ["impulsividad"]), (r"hiperactividad", ["hiperactividad"]),
        (r"nivel expresivo", ["expresivo"]), (r"nivel comprensivo", ["comprensivo"]), (r"pragmatico", ["pragmatico"]),
        (r"^otros$", ["emocional", "social", "autonomia", "participacion", "conducta"]),
        (r"autonomia, participacion", ["autonomia", "participacion", "comunicacion", "social", "lectura", "escritura",
                                       "matematica"]),
        (r"lectura, escritura", ["lectura", "escritura", "matematica"]),
        (r"desarrollo del lenguaje", ["expresivo", "comprensivo", "pragmatico", "fonologico", "comunicacion"]),
        (r"desempeno personal y social", ["autonomia", "social", "emocional", "participacion", "conducta"]),
        (r"tactil|vestibular", ["sensorial"]),
        (r"area cognitiva", ["cognitiva", "atencion"]), (r"area motora", ["motora"]), (r"sensorial", ["sensorial"]),
        (r"area academica", CURRIC), (r"desempeno personal", ["autonomia", "social", "emocional", "participacion", "conducta"]),
        (r"conducta|comportamiento", ["conducta", "emocional", "impulsividad"]),
    ]
    for pat, areas in reglas:
        if areas and re.search(pat, n):
            return list(areas)
    return None


def _modo_campo(c: Campo) -> tuple[str, list[str] | None] | None:
    et, ctx, sec = norm(c.etiqueta), norm(c.contexto or ""), norm(c.seccion or "")
    corto = len(et) <= 45
    if c.tipo != "texto" or c.clave or " · " in et or c.fila_prof:
        return None
    reglas = [
        (r"^registre nuevas evaluaciones", "evaluacion"),
        (r"^registre (fecha, )?resultados", "evaluacion_deficit"),
        (r"^senale fuentes de informacion", "fuentes"),
        (r"aplicacion de instrumento", "instrumentos"),
        (r"indique modificaciones o (un )?nuevo diagnostico", "diag_sin_cambio"),
        (r"aspecto importante de enfatizar respecto", "sintesis"),
        (r"efectividad de las estrategias de apoyo", "familia_efectividad"),
        (r"(enfasis.*familia|familia.*enfasis|apoyo a la familia)", "enfasis_familia"),
        (r"participacion de la familia", "logro_familia"),
        (r"respecto del curso|implementados durante el periodo respecto del curso", "curso"),
        (r"estrategias de trabajo|nuevos apoyos|otros apoyos distintos", None),
        (r"comentarios, observaciones y sugerencias", "comentarios_periodo"),
        (r"^considerando los progresos", None),
        (r"fundamentos de la decision", "fundamentos"),
        (r"^comentarios, recomendaciones", "recomendaciones"),
        (r"principales progresos del estudiante en su proceso educativo", "progreso_sintesis"),
        (r"logros relevantes", "mixto"),
        (r"no logrados|resuma las principales areas|mantiene dificultades", "dificultad"),
        (r"^otro\(s\) \(especificar\)", "otros_docs"),
        (r"^senale ambitos generales|^curricular general asignaturas", "ambitos_otros"),
        (r"^observaciones$", "observaciones"),
    ]
    for pat, modo in reglas:
        if re.search(pat, et):
            return (modo, None) if modo else None
    if et.startswith("(autonomia, participacion"):
        return "enfasis", _areas_campo(et)
    if "enfasis" in et and "familiar" in sec:
        return "enfasis_familia", None
    if "enfasis" in et:
        return "enfasis", _areas_campo(et) or _areas_campo(sec)
    if re.search(r"progresos|logrados|cambios mas relevantes|aprendizajes curriculares|principales aprendizajes", et):
        return "logro", _areas_campo(et) or _areas_campo(sec)
    if corto and _areas_campo(et):
        return ("enfasis" if "enfasis" in ctx else "logro"), _areas_campo(et)
    return None


def _lista_areas(areas) -> str:
    nombres = [AREA_NOMBRE[a] for a in areas if a in AREA_NOMBRE]
    return _lista(nombres) if nombres else ""


_A_ENFASIS = [  # convierte una dificultad registrada en el aspecto a enfatizar
    (r"^(?:aun |todavia )?(?:presenta|mantiene|muestra)\s+(?:\w+\s+)?dificultad(?:es)?(?:\s+\w+)?\s+(?:en|para|de)\s+", ""),
    (r"^persiste(?:n)?\s+dificultad(?:es)?\s+(?:\w+\s+)?(?:de|en|para)\s+", ""),
    (r"^persiste(?:n)?\s+(?=errores)", "disminuir los "),
    (r"^persiste(?:n)?\s+", ""),
    (r"^requiere(?:n)?\s+(?:mayor\s+)?apoyos?\s+(?:en|para)\s+", ""),
    (r"^(?:se sugiere\s+)?dar enfasis (?:a|en)\s+", ""),
    (r"^(?:aun )?no logra\s+", "lograr "),
    (r"^le cuesta\s+", ""),
]


def _aspecto(o: Oracion) -> str | None:
    """«Aún presenta dificultades en la ortografía acentual» -> «la ortografía acentual»."""
    t = unicodedata.normalize("NFC", (o.lead + o.item) if o.lead else o.texto).strip().rstrip(".")
    n = norm(t)
    if len(n) != len(t):
        return None
    for pat, pref in _A_ENFASIS:
        m = re.match(pat, n)
        if m:
            resto = t[m.end():].strip()
            return (pref + resto) if resto else None
    return None


def redactar_campos(campos: list[Campo], ea: "EstadoAvance", valores: dict[int, object], tipo: str,
                    n_archivos: int = 1) -> None:
    """Completa y reescribe los campos de desarrollo con redacción técnica de educación diferencial.

    Cada apartado del FUR recibe solo la información que pide: aprendizajes curriculares en los campos
    curriculares, desarrollo personal y social en los suyos, familia en los de familia, evaluaciones en los de
    evaluación. Las oraciones que enumeran varias áreas se dividen para no mezclar contenidos, y se evita
    repetir la misma oración en varios campos. Si un área no aparece en los informes, se deja una nota para
    completar en vez de inventar avances."""
    nombre = next((str(valores[c.idx]) for c in campos if c.clave == "nombre_estudiante" and valores.get(c.idx)), "")
    quien = nombre.split()[0] if nombre else "el/la estudiante"
    proteger = set(nombre.split()) | {"Lenguaje", "Matemática", "PIE", "En", "La", "El", "Nivel"}
    diag = NOMBRE_DIAG.get(tipo, "sus necesidades educativas especiales")
    ors = _oraciones(ea, nombre)
    texto_n = norm(ea.texto)
    usos: dict[int, int] = {}
    desarrollo_diag = [a for a in AREAS_DIAG.get(tipo, []) if a not in CURRIC]

    def expandir(areas):
        if not areas:
            return areas
        r = []
        for a in areas:
            for x in (desarrollo_diag if a == "_desarrollo" else [a]):
                if x not in r:
                    r.append(x)
        return r

    def sel(pols, areas=None, excluir_eval=True, maximo=5, contar=True):
        areas = expandir(areas)
        curric = bool(set(areas or []) & set(CURRIC))
        r = [o for o in ors if o.polaridad in pols
             and (areas is None or o.areas & set(areas) or (curric and o.asignatura and not o.areas))
             and ("familia" in (areas or []) or "familia" not in o.areas)
             and not (excluir_eval and (o.evaluacion or o.estrategia))]
        r = sorted(r, key=lambda o: usos.get(o.orden, 0))[:maximo]  # primero lo que aún no se ha usado
        r.sort(key=lambda o: o.orden)
        if contar:
            for o in r:
                usos[o.orden] = usos.get(o.orden, 0) + 1
        return r

    def areas_de(lista, limite=None):
        vistos = []
        for o in lista:
            for a in AREAS_R:
                if a in o.areas and a not in vistos and a != "familia" and (limite is None or a in limite):
                    vistos.append(a)
        return vistos

    def prioridad(areas):  # primero las áreas propias del diagnóstico y las curriculares
        orden = AREAS_DIAG.get(tipo, []) + CURRIC
        return sorted(areas, key=lambda a: orden.index(a) if a in orden else len(orden))

    def texto_de(lista):
        return _unir(_render(lista), proteger)

    mencionadas = {a for o in ors for a in o.areas}
    a_prog = areas_de(sel({"logro"}, maximo=50, contar=False))
    a_dif = areas_de(sel({"dificultad", "enfasis"}, maximo=50, contar=False))
    a_prog = prioridad([a for a in a_prog if a not in a_dif] or a_prog)[:4]
    a_dif = prioridad(a_dif)[:4] or AREAS_DIAG.get(tipo, [])
    egreso = bool(re.search(r"\begres(?:o|a|ar|e|ara)\b", texto_n)) and not re.search(
        r"continu\w+ en el (pie|programa)", texto_n)
    otros_doc_hecho = False
    ultimo, ultima_sec = None, None

    def texto_enfasis(areas):
        """Aspectos a enfatizar el próximo período, a partir de las dificultades y sugerencias registradas."""
        areas = expandir(areas) or a_dif
        dif = [o for o in sel({"dificultad", "enfasis"}, areas, maximo=8) if o.areas]
        aspectos, sugerencias = [], []
        for o in dif:
            asp = _aspecto(o)
            if asp:
                na = norm(asp)
                if any(na in norm(x) or norm(x) in na for x in aspectos):
                    continue
                aspectos.append(asp[0].lower() + asp[1:] if not asp[:2].isupper() else asp)
            elif o.polaridad == "enfasis" and not re.search(r"continuar en el pie|egres", norm(o.texto)):
                sugerencias.append(o)
        con_dif = areas_de(dif, areas)
        solo_logro = [a for a in areas_de(sel({"logro"}, areas, maximo=20, contar=False), areas) if a not in con_dif]
        partes = []
        if len(areas) == 1:
            base = [o for o in sel({"logro"}, areas, maximo=6, contar=False)
                    if _MEDIDA.search(norm(o.texto)) or re.search(r"comienza|inicia|en proceso", norm(o.texto))][:1]
            if base:
                partes.append("Nivel actual: " + _render(base)[0])
        if aspectos:
            partes.append("Se sugiere dar énfasis a " + _lista(aspectos) + ".")
        if sugerencias:
            partes.append(texto_de(sugerencias))
        if solo_logro and len(areas) > 1:
            partes.append(f"Se sugiere consolidar los avances logrados en {_lista_areas(solo_logro[:3])}.")
        foco = prioridad(con_dif)[:2] or solo_logro[:2]
        if not foco and len(areas) == 1 and areas[0] in mencionadas:
            foco = areas
        partes += [ENFASIS_AREA[a] for a in foco if a in ENFASIS_AREA]
        if not partes:
            return SIN_ANTECEDENTES if not (set(areas) & mencionadas) else ENFASIS_AREA.get(areas[0], "")
        return " ".join(partes)

    def texto_evaluaciones(detalle: bool):
        por_fuente: dict[str, list[Oracion]] = {}
        for o in ors:
            if o.fuente:
                por_fuente.setdefault(o.fuente, []).append(o)
        sueltas = [o for o in ors if o.evaluacion and not o.fuente]
        lineas = []
        for f, lista in por_fuente.items():
            lista = lista[:(4 if detalle else 2)]
            lineas.append(f"Evaluación {f}: " + " ".join(_render(lista)))
        if sueltas:
            lineas.append(" ".join(_render(sueltas[:3])))
        medidas = [o for o in ors if not o.fuente and not o.evaluacion and o.polaridad != "enfasis"
                   and "familia" not in o.areas and _MEDIDA.search(norm(o.texto))]
        ped = "Evaluación pedagógica (educadora diferencial): observación en aula común y aula de recursos, revisión de trabajos y pruebas de aprendizaje"
        if detalle and medidas:
            ped += ". Resultados: " + " ".join(_render(medidas[:3]))
        lineas.append(ped.rstrip(".") + ".")
        return lineas

    for c in campos:
        modo_areas = _modo_campo(c)
        if modo_areas is None:
            continue
        modo, areas = modo_areas
        if modo == "dificultad" and areas is None:
            areas = _areas_campo(norm(c.etiqueta))  # p. ej. «aprendizajes curriculares no logrados» -> solo currículo
        areas = expandir(areas)
        propias = expandir(_areas_campo(norm(c.etiqueta))) if modo in ("logro", "enfasis") else None
        if c.seccion != ultima_sec:
            ultimo, ultima_sec = None, c.seccion
        if modo == "logro" and propias:
            ultimo = propias
        elif modo == "enfasis" and not propias and ultimo:
            areas = ultimo
        unico = areas is not None and len(areas) == 1
        texto = ""
        if modo == "logro":
            s = sel({"logro"}, areas)
            if s:
                intro = "" if unico else (f"Durante el período evaluado, {quien} ha mostrado avances en "
                                          f"{_lista_areas(prioridad(areas_de(s, areas))) or 'su proceso de aprendizaje'}. ")
                texto = intro + texto_de(s)
            elif areas and not (set(areas) & mencionadas):
                texto = SIN_ANTECEDENTES
            elif areas:
                texto = (f"En {_lista_areas(areas[:3])} no se registran avances significativos durante el período; "
                         "se mantiene el trabajo con apoyos especializados.")
            else:
                texto = SIN_ANTECEDENTES
        elif modo == "progreso_sintesis":
            ped = [o for o in sel({"logro"}, CURRIC, maximo=8, contar=False)]
            per = [o for o in sel({"logro"}, DESARROLLO + ["comunicacion", "cognitiva"], maximo=8, contar=False)
                   if o not in ped]
            a_ped, a_per = prioridad(areas_de(ped, CURRIC)), areas_de(per)
            partes = [f"Durante el período, {quien} ha evolucionado favorablemente con los apoyos especializados "
                      f"asociados a su {diag}."]
            if a_ped:
                dato = [o for o in ped if _MEDIDA.search(norm(o.texto))][:1] or ped[:1]
                partes.append(f"En el ámbito pedagógico presenta avances en {_lista_areas(a_ped)}: "
                              + _render(dato)[0][0].lower() + _render(dato)[0][1:])
            if a_per:
                partes.append(f"En el ámbito personal y social destacan sus avances en {_lista_areas(a_per[:3])}.")
            texto = " ".join(partes)
        elif modo == "dificultad":
            sintesis = "sintesis" in norm(c.seccion or "")
            s = sel({"dificultad"}, areas, maximo=3 if sintesis else 6) or sel({"enfasis"}, areas, maximo=3)
            lista_a = _lista_areas(prioridad(areas_de(s)) or a_dif)
            intro = (f"Pese a los avances logrados, {quien} aún requiere apoyos especializados en {lista_a}"
                     + (f", asociados a su {diag}. " if sintesis else ". "))
            texto = intro + texto_de(s)
        elif modo == "enfasis":
            texto = texto_enfasis(areas)
        elif modo == "mixto":
            areas_m = ["participacion", "social", "emocional", "conducta", "autonomia", "atencion", "impulsividad"]
            lo = sel({"logro"}, areas_m, maximo=3)
            di = sel({"dificultad"}, areas_m, maximo=2)
            texto = (texto_de(lo) if lo else
                     f"{quien} participa de las actividades de aula con los apoyos entregados.")
            if di:
                texto += " En cuanto a sus dificultades para participar, " + texto_de(di)[0].lower() + texto_de(di)[1:]
            fam = sel({"logro"}, ["familia"], maximo=1)
            if fam and "familiar" in norm(c.etiqueta):
                texto += " En el contexto familiar, " + texto_de(fam)[0].lower() + texto_de(fam)[1:]
        elif modo == "logro_familia":
            s = sel({"logro"}, ["familia"])
            texto = texto_de(s) if s else (
                "No se registran antecedentes sobre la participación de la familia en los informes del período. "
                "Completar con el registro de entrevistas y reuniones.")
        elif modo == "enfasis_familia":
            s = sel({"enfasis", "dificultad"}, ["familia"], maximo=3)
            texto = (texto_de(s) + " " if s else "") + ENFASIS_AREA["familia"]
        elif modo == "familia_efectividad":
            s = sel({"logro"}, ["familia"], maximo=2)
            rec = sel({"enfasis"}, ["familia"], maximo=2)
            texto = ("Las estrategias de apoyo implementadas con la familia (entrevistas, reuniones con el equipo PIE "
                     "y orientaciones para el trabajo en el hogar) han resultado efectivas"
                     + (": " + texto_de(s)[0].lower() + texto_de(s)[1:] + " " if s else ". ")
                     + "Para el próximo período se recomienda "
                     + (texto_de(rec)[0].lower() + texto_de(rec)[1:].rstrip(".") + ", " if rec else "")
                     + "mantener reuniones periódicas con el equipo PIE y la comunicación con la profesora jefe.")
            texto = re.sub(r"recomienda se sugiere ", "recomienda ", texto)
        elif modo == "evaluacion":
            lineas = texto_evaluaciones(detalle=False)
            cambio = re.search(r"nuevo diagnostico|cambio de diagnostico|modifica\w* (el )?diagnostico", texto_n)
            texto = " ".join(lineas) + ("" if cambio else " No se registran modificaciones al diagnóstico.")
        elif modo == "evaluacion_deficit":
            texto = " ".join(texto_evaluaciones(detalle=True))
        elif modo == "instrumentos":
            siglas = sorted(set(re.findall(_INSTRUMENTOS, ea.texto)))
            # el área es la del campo «Describa los progresos ... en esta área» que sigue al de instrumentos
            sig = next((x for x in campos if x.idx > c.idx and x.seccion == c.seccion and _modo_campo(x)
                        and _modo_campo(x)[0] == "logro"), None)
            area_sec = set(expandir((_modo_campo(sig) or ("", None))[1]) or _areas_campo(c.seccion or "") or []) \
                if sig else set(_areas_campo(c.seccion or "") or [])
            if area_sec:
                siglas = [s for s in siglas if any(re.search(p, s.upper()) and (ar & area_sec)
                                                   for p, ar in _AREA_INSTRUMENTO)]
            if "familiar" in norm(c.seccion or ""):
                siglas = ["Entrevista a la familia"] if re.search(r"entrevista", texto_n) else []
            texto = ", ".join(siglas[:4]) if siglas else "Pauta de observación y registro de trabajos en aula"
        elif modo == "fuentes":
            fuentes = ["Observación en aula común y aula de recursos"]
            if re.search(r"entrevista (a la |con la )?(familia|apoderad|madre|padre)", texto_n):
                fuentes.insert(0, "Entrevista a la familia")
            fuentes.append("revisión de trabajos y evaluaciones de aprendizaje")
            texto = "; ".join(fuentes) + "."
        elif modo == "diag_sin_cambio":
            if not re.search(r"nuevo diagnostico|cambio de diagnostico|modifica\w* (el )?diagnostico", texto_n):
                texto = f"Se mantiene el diagnóstico de {diag}."
        elif modo == "sintesis":
            texto = (f"No hay cambios en el diagnóstico. Con los apoyos entregados, {quien} ha mostrado avances en "
                     f"{_lista_areas(a_prog) or 'su proceso de aprendizaje'}; se mantiene la necesidad de apoyos "
                     f"especializados en {_lista_areas(a_dif)}.")
        elif modo == "comentarios_periodo":
            s = [o for o in sel({"enfasis"}, maximo=6, contar=False)
                 if "familia" not in o.areas and not re.search(r"continuar en el pie|egres", norm(o.texto))][:3]
            prom = next((o.texto for o in ors if re.search(r"promovid|promocion", norm(o.texto))), "")
            texto = (texto_de(s) + " " if s else "") + (
                f"Se sugiere que {quien} " + ("egrese del Programa de Integración Escolar, " if egreso else
                                              "continúe en el Programa de Integración Escolar (PIE) durante el próximo período, ")
                + "manteniendo la coordinación entre el equipo de aula y la familia. ") + (
                prom or "Su promoción de curso se resolverá de acuerdo con el reglamento de evaluación y promoción del establecimiento.")
        elif modo == "curso":
            estr = [o for o in ors if o.estrategia and o.polaridad == "logro" and "familia" not in o.areas][:2]
            texto = ("El curso y el establecimiento han favorecido la disminución de barreras para el aprendizaje mediante "
                     "el trabajo colaborativo en codocencia, la planificación con el Diseño Universal para el Aprendizaje "
                     "(DUA), la diversificación de la enseñanza y de la evaluación, y la promoción de un clima de aula "
                     "inclusivo y respetuoso de la diversidad.")
            if estr:
                texto += " En particular, " + texto_de(estr)[0].lower() + texto_de(estr)[1:]
        elif modo == "fundamentos":
            texto = (f"La decisión se fundamenta en que {quien} ha logrado avances en {_lista_areas(a_prog) or 'su proceso de aprendizaje'}"
                     + (", alcanzando los objetivos propuestos. " if egreso else
                        f"; sin embargo, aún requiere apoyos especializados en {_lista_areas(a_dif)} para progresar en su "
                        f"aprendizaje y participación, en relación con su {diag}. ")
                     + "Se adjuntan como evidencia el informe de estado de avance"
                     + (" y las evaluaciones del equipo." if n_archivos > 1 or any(o.fuente for o in ors) else "."))
        elif modo == "recomendaciones":
            texto = (f"Para el aula, se recomienda {RECOMENDACIONES_AULA.get(tipo, 'mantener la enseñanza diversificada')}. "
                     "Para la familia, se recomienda mantener rutinas de estudio en el hogar, la lectura diaria y la "
                     "comunicación periódica con el equipo PIE.")
        elif modo == "observaciones":
            s = [o for o in sel({"logro"}, ["emocional", "participacion", "social"], maximo=4, contar=False)
                 if usos.get(o.orden, 0) == 0][:2]
            for o in s:
                usos[o.orden] = 1
            texto = (texto_de(s) + " " if s else "") + (
                "Se sugiere continuar monitoreando sus avances en conjunto con el equipo de aula y la familia.")
        elif modo == "otros_docs":
            texto = "" if otros_doc_hecho else ("Informe de estado de avance e informes del equipo de aula"
                                                 if n_archivos > 1 else "Informe de estado de avance")
            otros_doc_hecho = True
        elif modo == "ambitos_otros":
            texto = AMBITOS_OTROS.get(tipo, "")
        valores[c.idx] = re.sub(r"\s+", " ", texto).strip()

    # síntesis: ¿cambios en el diagnóstico? NO · ¿se mantienen las NEE? SÍ · ¿requiere continuar con apoyos? SÍ
    cambio = bool(re.search(r"nuevo diagnostico|cambio de diagnostico", texto_n))
    pares = [c for c in campos if c.tipo == "casilla" and norm(c.etiqueta) in ("si", "no")
             and "sintesis" in norm(c.seccion or "")]
    for i in range(0, len(pares) - 1, 2):
        si, no = pares[i], pares[i + 1]
        respuesta = cambio if i == 0 else (not egreso if i == 4 else True)
        valores[si.idx], valores[no.idx] = respuesta, not respuesta

    # casillas de la decisión del equipo
    for c in campos:
        if c.tipo != "casilla":
            continue
        et = norm(c.etiqueta)
        if et.startswith("el/la estudiante debe egresar"):
            valores[c.idx] = egreso
        elif et.startswith("el/la estudiante debe continuar") or (tipo == "TL" and et == "en el pie"):
            valores[c.idx] = not egreso
        elif et == "anual;":
            valores[c.idx] = True

    # pulir cualquier otro texto largo copiado de los informes
    for c in campos:
        v = valores.get(c.idx)
        if c.tipo == "texto" and c.largo and isinstance(v, str) and v and _modo_campo(c) is None and not c.clave:
            valores[c.idx] = " ".join(pulir(p, nombre) for p in re.split(r"\n+", v) if p.strip())

    # fecha de la decisión del equipo (campo de texto que sigue a las casillas de egreso/continuidad)
    fecha = next((str(valores[c.idx]) for c in campos if c.clave == "fecha_registro" and valores.get(c.idx)), "")
    for c in campos:
        if c.tipo == "texto" and norm(c.etiqueta).startswith(("considerando los progresos", "gresos en el aprendizaje")):
            valores[c.idx] = fecha


FILAS_APOYO = {
    "personal": ("Educadora diferencial en aula común y aula de recursos, con apoyo de los profesionales asistentes de la educación.",
                 "Se sugiere mantener este apoyo, coordinado con la profesora jefe."),
    "medios y recursos materiales": ("Material concreto, guías adaptadas, apoyos visuales y recursos tecnológicos.",
                                     "Los recursos han facilitado su acceso a los aprendizajes."),
    "organizativo": ("Codocencia en aula común, horas de aula de recursos y coordinación semanal del equipo de aula.",
                     "Se sugiere mantener los tiempos de coordinación del equipo."),
    "familiar": ("Entrevistas y reuniones con la familia, con orientaciones para el apoyo en el hogar.",
                 "Se sugiere mantener la comunicación periódica con la familia."),
    "curricular": ("Lenguaje y Matemática", "Se sugiere mantener el apoyo curricular en estas asignaturas."),
    "social": ("Actividades de trabajo colaborativo e integración con sus pares.",
               "Se sugiere continuar promoviendo su participación en actividades grupales."),
}


_MEDIOS = [
    (r"material concreto", "material concreto"), (r"organizadores? grafic", "organizadores gráficos"),
    (r"guias?", "guías de trabajo adaptadas"), (r"apoyos? visual|pictogram|agenda visual", "apoyos visuales"),
    (r"lectura compartida", "textos para lectura compartida"), (r"pautas? de escritura", "pautas de escritura"),
    (r"tecnolog|tablet|computador|software", "recursos tecnológicos"),
]


def completar_filas_apoyo(campos: list[Campo], valores: dict[int, object], profesionales=None,
                          ea: "EstadoAvance | None" = None) -> None:
    """Punto III: completa las filas de apoyo (personal, medios, organizativo, familiar, social).
    Los medios y las horas de apoyo se toman del estado de avance cuando aparecen."""
    profs = [p.profesion for p in (profesionales or []) if p.profesion and "Profesor" not in p.profesion]
    texto_n = norm(ea.texto) if ea else ""
    medios = [nombre for pat, nombre in _MEDIOS if re.search(pat, texto_n)]
    m = re.search(r"(\d+)\s*horas?\s*(?:pedagogicas\s*)?(?:semanales|a la semana|por semana)", texto_n)
    horas = m.group(1) if m else ""
    for c in campos:
        et = norm(c.etiqueta)
        fila, _, col = et.partition(" · ")
        fila = re.sub(r"(es|s)$", "", fila) if fila not in FILAS_APOYO else fila
        fila = {"personale": "personal", "organizativo": "organizativo", "familiar": "familiar"}.get(fila, fila)
        if fila not in FILAS_APOYO:
            continue
        desc, obs = FILAS_APOYO[fila]
        if fila == "medios y recursos materiales" and medios:
            desc = "Uso de " + _lista(medios) + "."
        if fila == "organizativo" and horas:
            desc = (f"Codocencia en aula común y apoyo en aula de recursos ({horas} horas semanales), "
                    "con coordinación del equipo de aula.")
        if fila == "personal" and profs:
            desc = "Apoyo especializado de: " + ", ".join(dict.fromkeys(profs)) + ", en aula común y aula de recursos."
        if c.tipo == "texto" and not col and not valores.get(c.idx):
            valores[c.idx] = desc
        elif c.tipo == "texto" and col == "efectividad" and not valores.get(c.idx):
            valores[c.idx] = EFECTIVIDAD_CURRICULAR
        elif c.tipo == "texto" and col and col != "efectividad" and not valores.get(c.idx):
            valores[c.idx] = obs  # columna de observaciones
        elif c.tipo == "casilla" and col == "si":
            valores[c.idx] = True
        elif c.tipo == "casilla" and col == "no":
            valores[c.idx] = False
