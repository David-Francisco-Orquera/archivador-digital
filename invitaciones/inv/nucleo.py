"""Lógica del Generador de invitaciones: leer la matriz, agrupar, llenar la plantilla Word."""
from __future__ import annotations

import copy
import datetime as dt
import difflib
import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

import docx
import openpyxl
from docx.oxml import OxmlElement

VERSION = "1.3"
ULTIMO_DIA = "2026-12-30"   # último día que el programa SÍ funciona (después ya no abre)

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre",
         "octubre", "noviembre", "diciembre"]
DIAS = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]

CAMPOS = ["OFICIO", "FECHA", "TRATAMIENTO", "NOMBRE", "CARGO", "DE_LAS_CALLES", "PERTENECE", "CALLES",
          "DIA", "HORA", "LUGAR", "FIRMA_NOMBRE", "FIRMA_CARGO", "PARROQUIA"]

# Nombres femeninos comunes (sin tildes, en mayúsculas) para proponer "Señora."
FEMENINOS = set("""
ANA MARIA MARIELA MARLENE XIMENA EDILMA SUSANA LAURA MAGDALENA MADGALENA JESSICA YOMAIRA MONICA MOINICA PILAR
JHENNY JENNY MATILDE PAMELA ROSA CARMEN GLORIA MARTHA MARTA LUCIA LUZ ELENA BLANCA PATRICIA VERONICA SANDRA
DIANA PAOLA CRISTINA KATHERINE KARINA CARLA ANDREA GABRIELA DANIELA ALEJANDRA FERNANDA SOFIA VALERIA ISABEL
TERESA ROCIO NANCY NORMA MIRIAM MYRIAM SILVIA YOLANDA BEATRIZ DOLORES PIEDAD ESPERANZA MERCEDES ALICIA INES
CECILIA ESTHER RUTH LILIANA JOHANNA JOHANA MAYRA MAIRA LORENA GISELA TANIA FANNY CLARA AMPARO NELLY LETICIA
GRACIELA OLGA ELSA ELVIA EMMA IRMA LIDIA LIGIA FLOR CONSUELO MARGARITA GUADALUPE ROSARIO VIVIANA ERIKA ERIKA
EVELYN JACQUELINE JAQUELINE TATIANA SARA ELIZABETH LUISA JUANA ANGELA MARISOL MAGALY MAGALI GEOVANNA GIOVANNA
DORIS LUCY JUDITH WILMA NATALIA ADRIANA CATALINA JIMENA SOLEDAD NARCISA DELIA ZOILA HILDA AIDA BERTHA ELOISA
""".split())
MASCULINOS_EN_A = {"LUCA", "BAUTISTA", "JOSUA", "GARCIA"}

MINUSCULAS = {"de", "del", "la", "las", "los", "y", "e", "da", "van", "von"}


def sin_tildes(t: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", t) if unicodedata.category(c) != "Mn")


def limpiar(t) -> str:
    if t is None:
        return ""
    return re.sub(r"\s+", " ", str(t)).strip()


def nombre_propio(t: str) -> str:
    """'MONICA DEL PILAR CAICEDO' -> 'Monica del Pilar Caicedo'."""
    palabras = limpiar(t).lower().split(" ")
    out = []
    for i, p in enumerate(palabras):
        if i > 0 and p in MINUSCULAS:
            out.append(p)
        else:
            out.append("-".join(x[:1].upper() + x[1:] for x in p.split("-")))
    return " ".join(out)


def tratamiento_para(nombre: str) -> str:
    if not limpiar(nombre):
        return "Señor(a)."
    primero = sin_tildes(limpiar(nombre)).upper().split(" ")[0]
    if primero in FEMENINOS or (primero.endswith("A") and primero not in MASCULINOS_EN_A):
        return "Señora."
    return "Señor."


def fecha_larga(d: dt.date, con_dia=False) -> str:
    t = f"{d.day} de {MESES[d.month - 1]} de {d.year}"
    return f"{DIAS[d.weekday()]} {t}" if con_dia else t


def unir_calles(calles: list[str]) -> str:
    calles = [c for c in calles if c]
    if not calles:
        return ""
    if len(calles) == 1:
        return calles[0] + "."
    return ", ".join(calles[:-1]) + " y " + calles[-1] + "."


# ---------------------------------------------------------------- matriz

@dataclass
class Fila:
    numero: str
    parroquia: str
    calle: str
    representante: str
    fila_excel: int


@dataclass
class Matriz:
    filas: list[Fila]
    titulo: str = ""          # p. ej. "PARROQUIA SAN FRANCISCO"
    columnas: dict = field(default_factory=dict)  # nombre -> índice (0..)
    encabezados: list[str] = field(default_factory=list)


CLAVES = {
    "numero": ["NO", "N", "NRO", "NUM", "NUMERO", "#", "ORD", "ORDEN"],
    "parroquia": ["PARROQUIA", "BARRIO", "SECTOR", "COMUNIDAD"],
    "calle": ["CALLE", "CALLES", "VIA", "PASAJE", "TRAMO", "NOMBRE DE LA CALLE"],
    "representante": ["REPRESENTANTE", "PRESIDENTE", "NOMBRE", "NOMBRES", "RESPONSABLE", "DIRIGENTE",
                      "REPRESENTANTE LEGAL", "CONTACTO"],
}


def _norm_enc(t) -> str:
    return re.sub(r"[^A-Z# ]", "", sin_tildes(limpiar(t)).upper()).strip()


def leer_matriz(ruta: str | Path, columnas: dict | None = None) -> Matriz:
    """Lee la primera hoja con datos. Detecta encabezados si existen; si no, usa
    el orden No. | Parroquia | Calle | Representante."""
    wb = openpyxl.load_workbook(str(ruta), data_only=True, read_only=True)
    ws = wb.worksheets[0]
    filas_crudas = []
    for i, r in enumerate(ws.iter_rows(values_only=True), start=1):
        valores = [limpiar(v) for v in r]
        if any(valores):
            filas_crudas.append((i, valores))
    wb.close()
    ancho = max((len(v) for _, v in filas_crudas), default=0)
    filas_crudas = [(i, v + [""] * (ancho - len(v))) for i, v in filas_crudas]

    titulo = ""
    encabezados: list[str] = []
    inicio = 0
    detectadas: dict = {}
    for k, (i, v) in enumerate(filas_crudas[:6]):
        llenas = [x for x in v if x]
        if len(llenas) == 1 and not detectadas and not re.fullmatch(r"\d+", llenas[0]):
            titulo = titulo or llenas[0]
            inicio = k + 1
            continue
        normas = [_norm_enc(x) for x in v]
        encontrados = {}
        for nombre, claves in CLAVES.items():
            for j, n in enumerate(normas):
                if n and any(n == c or n.startswith(c + " ") for c in claves) and j not in encontrados.values():
                    encontrados[nombre] = j
                    break
        if len(encontrados) >= 2 and not any(re.fullmatch(r"\d+", x) for x in v if x):
            detectadas = encontrados
            encabezados = v
            inicio = k + 1
            break
    if not encabezados:
        encabezados = [f"Columna {chr(65 + j)}" for j in range(ancho)]
    if not detectadas:
        if ancho >= 4:
            orden = ["numero", "parroquia", "calle", "representante"]
        elif ancho == 3:
            orden = ["parroquia", "calle", "representante"]
        else:  # lista simple de destinatarios: (N° |) Nombre
            primera = [v[0] for _, v in filas_crudas[inicio:] if v and v[0]]
            numerica = primera and sum(bool(re.fullmatch(r"\d+", x)) for x in primera) > len(primera) / 2
            orden = ["numero", "representante"] if (ancho == 2 and numerica) else (
                ["representante"])
        detectadas = {n: j for j, n in enumerate(orden) if j < ancho}
    if columnas:
        detectadas = {**detectadas, **columnas}

    def val(v, nombre):
        j = detectadas.get(nombre)
        return v[j] if j is not None and j >= 0 and j < len(v) else ""

    filas = []
    for i, v in filas_crudas[inicio:]:
        f = Fila(val(v, "numero"), val(v, "parroquia"), val(v, "calle"), val(v, "representante"), i)
        if re.fullmatch(r"TOTAL(ES)?:?", sin_tildes(limpiar(f.numero)).upper()):
            continue  # fila de total al final de la lista
        if f.calle or f.representante:
            filas.append(f)
    return Matriz(filas, titulo, detectadas, encabezados)


# ---------------------------------------------------------------- invitaciones

@dataclass
class Invitacion:
    tratamiento: str
    nombre: str
    cargo: str
    calles: list[str]
    parroquia: str
    filas_excel: list[int]
    nombres_vistos: list[str] = field(default_factory=list)
    oficio: str = ""
    oficio_manual: str | None = None   # código escrito a mano para esta invitación ("" = sin código)

    @property
    def aviso(self) -> str:
        avisos = []
        if not self.nombre:
            avisos.append("Sin representante en la matriz")
        if len(set(self.nombres_vistos)) > 1:
            avisos.append("Nombre escrito distinto: " + " / ".join(sorted(set(self.nombres_vistos))))
        return "; ".join(avisos)


def _clave_nombre(t: str) -> str:
    return re.sub(r"[^A-Z ]", "", sin_tildes(limpiar(t)).upper()).strip()


def mismo_representante(a: str, b: str) -> bool:
    a, b = _clave_nombre(a), _clave_nombre(b)
    if not a or not b:
        return False
    if a == b:
        return True
    pa, pb = a.split(), b.split()
    corto, largo = (pa, pb) if len(pa) <= len(pb) else (pb, pa)
    # "MONICA DEL PILAR CAICEDO" está dentro de "MONICA DEL PILAR CAICEDO ALBUJA"
    if len(corto) >= 3 and largo[:len(corto)] == corto:
        return True
    if difflib.SequenceMatcher(None, a, b).ratio() >= 0.92:
        return True
    if len(corto) >= 3 and largo[:len(corto)] != corto:
        prefijo = " ".join(largo[:len(corto)])
        return difflib.SequenceMatcher(None, " ".join(corto), prefijo).ratio() >= 0.92
    return False


TITULOS = {"SR", "SRA", "SRTA", "SRES", "SRAS", "SENOR", "SENORA", "SENORES", "ING", "INGA", "DR", "DRA", "DRES",
           "LCDO", "LCDA", "LIC", "LICDO", "LICDA", "ARQ", "MGS", "MSC", "MG", "ABG", "AB", "ECO", "ECON", "TLGO",
           "TLGA", "TNTE", "CRNL", "GRAL", "MAYOR", "CAP", "SGTO", "PROF", "PROFA", "AUDITORA", "AUDITOR", "PADRE",
           "HNO", "HNA", "SOR", "FAMILIA", "FLIA", "COOP", "CPA", "PSIC", "TEC"}


def empieza_con_titulo(nombre: str) -> bool:
    """'SR. OSCAR GUDIÑO', 'Crnl. PATRICIO FLORES', 'LCDO, PATRICIO VASQUEZ' -> True."""
    m = re.match(r"\s*([A-Za-zÁÉÍÓÚÑáéíóúñ]+)\s*[.,]?\s", limpiar(nombre) + " ")
    return bool(m) and sin_tildes(m.group(1)).upper() in TITULOS


def nombres_con_titulo(matriz: Matriz) -> bool:
    """La lista ya trae el título (SR., ING., DRA.…): entonces los nombres se escriben tal cual."""
    nombres = [f.representante for f in matriz.filas if f.representante]
    return bool(nombres) and sum(empieza_con_titulo(n) for n in nombres) >= len(nombres) * 0.3


def armar_invitaciones(matriz: Matriz, cargo: str, agrupar: bool = True,
                       tal_cual: bool | None = None) -> list[Invitacion]:
    """tal_cual: el nombre va como está en el Excel (sin adivinar Señor/Señora). None = decide solo."""
    if tal_cual is None:
        tal_cual = nombres_con_titulo(matriz)
    grupos: list[list[Fila]] = []
    for f in matriz.filas:
        if agrupar and f.representante:
            for g in grupos:
                if g[0].representante and mismo_representante(g[0].representante, f.representante):
                    g.append(f)
                    break
            else:
                grupos.append([f])
        else:
            grupos.append([f])
    invs = []
    for g in grupos:
        vistos = [limpiar(f.representante) for f in g if f.representante]
        nombre = ""
        if vistos:
            # el nombre más parecido a todos los demás (así un error de tipeo no gana); si empatan, el más largo
            claves = [_clave_nombre(n) for n in vistos]

            def puntaje(k):
                return (sum(difflib.SequenceMatcher(None, claves[k], o).ratio() for o in claves), len(claves[k]))
            mejor = vistos[max(range(len(vistos)), key=puntaje)]
            nombre = limpiar(mejor) if tal_cual else nombre_propio(mejor)
        calles = []
        for f in g:
            c = limpiar(f.calle).upper()
            if c and c not in calles:
                calles.append(c)
        parroquia = next((f.parroquia for f in g if f.parroquia), "")
        invs.append(Invitacion("" if tal_cual else tratamiento_para(nombre), nombre, cargo, calles, nombre_propio(parroquia),
                               [f.fila_excel for f in g], vistos))
    return invs


# ---------------------------------------------------------------- Word

def campos_en_plantilla(ruta: str | Path) -> set[str]:
    d = docx.Document(str(ruta))
    texto = "\n".join(p.text for p in _todos_los_parrafos(d))
    return set(re.findall(r"\{\{\s*([A-Z_]+)\s*\}\}", texto))


def _todos_los_parrafos(d):
    def de_contenedor(c):
        for p in c.paragraphs:
            yield p
        for t in c.tables:
            for fila in t.rows:
                for celda in fila.cells:
                    yield from de_contenedor(celda)
    yield from de_contenedor(d)
    for s in d.sections:
        for parte in (s.header, s.footer, s.first_page_header, s.first_page_footer):
            if parte is not None and not parte.is_linked_to_previous:
                yield from de_contenedor(parte)


PATRON = re.compile(r"\{\{\s*([A-Z_]+)\s*\}\}")


def reemplazar_en_parrafo(p, valores: dict) -> None:
    """Reemplaza {{CAMPO}} aunque Word lo haya partido en varios runs; conserva el formato
    del run donde empieza el campo."""
    for _ in range(50):
        runs = p.runs
        texto = "".join(r.text for r in runs)
        m = None
        for cand in PATRON.finditer(texto):
            if cand.group(1) in valores:
                m = cand
                break
        if not m:
            return
        ini, fin = m.span()
        pos = 0
        primero = True
        for r in runs:
            a, b = pos, pos + len(r.text)
            pos = b
            if b <= ini or a >= fin:
                continue
            t = r.text
            antes = t[:max(0, ini - a)]
            despues = t[max(0, fin - a):] if fin < b else ""
            if primero:
                r.text = antes + str(valores[m.group(1)]) + despues
                primero = False
            else:
                r.text = despues
    return


def _reemplazar_tramo(p, ini: int, fin: int, nuevo: str) -> None:
    """Cambia el texto p.text[ini:fin] por 'nuevo' conservando el formato del run donde empieza."""
    pos = 0
    primero = True
    for r in p.runs:
        a, b = pos, pos + len(r.text)
        pos = b
        if b <= ini or a >= fin:
            continue
        t = r.text
        antes = t[:max(0, ini - a)]
        despues = t[max(0, fin - a):] if fin < b else ""
        if primero:
            r.text = antes + nuevo + despues
            primero = False
        else:
            r.text = despues


def _clave_busqueda(t: str) -> str:
    return re.sub(r"[^A-Z0-9]", "", sin_tildes(t).upper())


def buscar_nombre_en_word(ruta: str | Path, nombres: list[str]) -> str | None:
    """Busca en el Word alguno de los nombres de la lista (el que dejaron de ejemplo).
    Devuelve el texto tal como está en el Word, o None."""
    d = docx.Document(str(ruta))
    claves = {}
    for n in nombres:
        k = _clave_busqueda(n)
        if len(k) >= 6:
            claves[k] = n
    for p in _todos_los_parrafos(d):
        for linea in p.text.split("\n"):
            k = _clave_busqueda(linea)
            if k and k in claves:
                return linea.strip()
    # nombre dentro de una línea más larga
    for p in _todos_los_parrafos(d):
        k_parrafo = _clave_busqueda(p.text)
        for k in sorted(claves, key=len, reverse=True):
            if len(k) >= 10 and k in k_parrafo:
                patron = r"[\W_]*".join(re.escape(c) for c in claves[k] if c.isalnum())
                m = re.search(patron, p.text, flags=re.I)
                if m:
                    return m.group(0)
    return None


def convertir_en_plantilla(ruta: str | Path, texto_ejemplo: str, destino: str | Path,
                           campo: str = "NOMBRE") -> int:
    """Copia el Word cambiando el nombre de ejemplo por {{NOMBRE}} (todas las veces que aparezca).
    Devuelve cuántas veces lo cambió."""
    d = docx.Document(str(ruta))
    buscado = limpiar(texto_ejemplo)
    if not buscado:
        return 0
    patron = re.compile(r"\s+".join(re.escape(x) for x in buscado.split(" ")), re.I)
    veces = 0
    for p in _todos_los_parrafos(d):
        for _ in range(20):
            m = patron.search(p.text)
            if not m:
                break
            _reemplazar_tramo(p, m.start(), m.end(), "{{%s}}" % campo)
            veces += 1
    if veces:
        Path(destino).parent.mkdir(parents=True, exist_ok=True)
        d.save(str(destino))
    return veces


SOLO_OFICIO = re.compile(r"^\s*Oficio\s+N(ro|o|°|º)?\.?\s*\{\{\s*OFICIO\s*\}\}\s*$", re.I)


def llenar(plantilla: str | Path, valores: dict) -> docx.Document:
    d = docx.Document(str(plantilla))
    for p in _todos_los_parrafos(d):
        if not valores.get("OFICIO") and SOLO_OFICIO.match(p.text):
            for r in p.runs:  # sin código: no queda "Oficio Nro." suelto
                r.text = ""
            continue
        if "{{" in p.text:
            reemplazar_en_parrafo(p, valores)
    return d


def valores_de(inv: Invitacion, comunes: dict) -> dict:
    v = dict(comunes)
    v.update({
        "OFICIO": inv.oficio,
        "TRATAMIENTO": inv.tratamiento,
        "NOMBRE": inv.nombre,
        "CARGO": inv.cargo,
        "CALLES": unir_calles(inv.calles),
        "PARROQUIA": inv.parroquia,
        "DE_LAS_CALLES": ("de la siguiente calle, perteneciente" if len(inv.calles) == 1
                          else "de las siguientes calles, pertenecientes"),
    })
    return v


def nombre_archivo(t: str) -> str:
    t = re.sub(r'[<>:"/\\|?*\n\r\t]', " ", t)
    return re.sub(r"\s+", " ", t).strip()[:120]


def juntar(documentos: list) -> docx.Document:
    """Un solo Word con todas las invitaciones, cada una en hoja nueva."""
    base = documentos[0]
    cuerpo = base.element.body
    sect = cuerpo.sectPr
    for d in documentos[1:]:
        elementos = [el for el in d.element.body if not el.tag.endswith("}sectPr")]
        for k, el in enumerate(elementos):
            nuevo = copy.deepcopy(el)
            if k == 0 and nuevo.tag.endswith("}p"):
                # la siguiente invitación empieza en hoja nueva (sin dejar hojas en blanco)
                ppr = nuevo.get_or_add_pPr()
                salto = OxmlElement("w:pageBreakBefore")
                ppr.insert(0, salto)
            if sect is not None:
                sect.addprevious(nuevo)
            else:
                cuerpo.append(nuevo)
    return base


NUMERACION = {"seguida": "Seguida", "igual": "El mismo código para todas", "sin": "Sin código de oficio"}


def codigos(invitaciones: list[Invitacion], prefijo: str, numero_inicial: int, modo: str = "seguida") -> list[str]:
    """El código de oficio de cada invitación (lo escrito a mano siempre manda)."""
    out = []
    for k, inv in enumerate(invitaciones):
        if inv.oficio_manual is not None:
            out.append(inv.oficio_manual)
        elif modo == "sin":
            out.append("")
        elif modo == "igual":
            out.append(f"{prefijo}{numero_inicial}")
        else:
            out.append(f"{prefijo}{numero_inicial + k}")
    return out


def generar(invitaciones: list[Invitacion], plantilla: str | Path, carpeta: str | Path, comunes: dict,
            prefijo: str, numero_inicial: int, juntar_todas: bool = True,
            progreso=None, modo: str = "seguida") -> dict:
    carpeta = Path(carpeta)
    carpeta.mkdir(parents=True, exist_ok=True)
    hechos = []
    docs = []
    lista = codigos(invitaciones, prefijo, numero_inicial, modo)
    usados = set()
    for k, inv in enumerate(invitaciones):
        inv.oficio = lista[k]
        d = llenar(plantilla, valores_de(inv, comunes))
        m = re.search(r"(\d+)\s*$", inv.oficio)
        orden = m.group(1) if (m and modo == "seguida" and inv.oficio_manual is None) else f"{k + 1:02d}"
        nombre = nombre_archivo(f"{orden} - {inv.nombre or 'Sin representante - ' + (inv.calles[0] if inv.calles else '')}")
        while nombre in usados:
            nombre += " (2)"
        usados.add(nombre)
        ruta = carpeta / f"{nombre}.docx"
        d.save(str(ruta))
        hechos.append(ruta)
        if juntar_todas:
            docs.append(llenar(plantilla, valores_de(inv, comunes)))
        if progreso:
            progreso(k + 1, len(invitaciones))
    todas = None
    if juntar_todas and docs:
        todas = carpeta / "TODAS LAS INVITACIONES (para imprimir).docx"
        juntar(docs).save(str(todas))
    registro = carpeta / "Registro de oficios.xlsx"
    _registro_excel(registro, invitaciones, comunes)
    siguiente = numero_inicial + len(invitaciones) if modo == "seguida" else (
        numero_inicial + 1 if modo == "igual" else numero_inicial)
    return {"archivos": hechos, "todas": todas, "registro": registro, "siguiente": siguiente}


def _registro_excel(ruta: Path, invitaciones: list[Invitacion], comunes: dict) -> None:
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Oficios"
    enc = ["Oficio Nro.", "Fecha", "Tratamiento", "Representante", "Cargo", "Calles", "Parroquia",
           "Filas de la matriz", "Aviso"]
    ws.append(enc)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="305496")
    for inv in invitaciones:
        ws.append([inv.oficio, comunes.get("FECHA", ""), inv.tratamiento, inv.nombre, inv.cargo,
                   unir_calles(inv.calles), inv.parroquia, ", ".join(str(x) for x in inv.filas_excel), inv.aviso])
    for col, ancho in zip("ABCDEFGHI", [24, 22, 12, 36, 34, 70, 18, 14, 40]):
        ws.column_dimensions[col].width = ancho
    for fila in ws.iter_rows(min_row=2):
        for c in fila:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"
    wb.save(str(ruta))
