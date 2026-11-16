"""Ayudas para editar el .docx sin perder el formato del modelo."""
from __future__ import annotations

import copy

from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

W_R, W_RPR, W_B, W_BCS, W_HYPER, W_T = qn("w:r"), qn("w:rPr"), qn("w:b"), qn("w:bCs"), qn("w:hyperlink"), qn("w:t")


def _rpr_base(p_el):
    for r in p_el.iter(W_R):
        rpr = r.find(W_RPR)
        if rpr is not None:
            return copy.deepcopy(rpr)
    ppr = p_el.find(qn("w:pPr"))
    if ppr is not None and ppr.find(W_RPR) is not None:
        return copy.deepcopy(ppr.find(W_RPR))
    return None


def poner_texto(p: Paragraph, segmentos, base=None) -> None:
    """Reemplaza el texto del párrafo por segmentos [(texto, negrita), …] o un str.
    Conserva la letra, el tamaño y el formato del párrafo (toma el primer run como base)."""
    if isinstance(segmentos, str):
        segmentos = [(segmentos, None)]
    el = p._p
    rpr = copy.deepcopy(base) if base is not None else _rpr_base(el)
    for hijo in list(el):
        if hijo.tag in (W_R, W_HYPER, qn("w:bookmarkStart"), qn("w:bookmarkEnd"), qn("w:proofErr"),
                        "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"):
            el.remove(hijo)
    for texto, negrita in segmentos:
        if not texto:
            continue
        r = el.makeelement(W_R, {})
        if rpr is not None:
            nuevo = copy.deepcopy(rpr)
            if negrita is not None:
                for etiqueta in (W_B, W_BCS):
                    for x in nuevo.findall(etiqueta):
                        nuevo.remove(x)
                if negrita:
                    nuevo.insert(0, nuevo.makeelement(W_BCS, {}))
                    nuevo.insert(0, nuevo.makeelement(W_B, {}))
            r.append(nuevo)
        elif negrita:
            rp = r.makeelement(W_RPR, {})
            rp.append(rp.makeelement(W_B, {}))
            r.append(rp)
        partes = texto.split("\t")
        for i, parte in enumerate(partes):
            if i:
                r.append(r.makeelement(qn("w:tab"), {}))
            if parte:
                t = r.makeelement(W_T, {})
                t.text = parte
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                r.append(t)
        el.append(r)


def clonar_despues(p_el, despues_de=None):
    """Copia el elemento (párrafo o tabla) y lo pone después de `despues_de` (o de sí mismo)."""
    nuevo = copy.deepcopy(p_el)
    (despues_de if despues_de is not None else p_el).addnext(nuevo)
    return nuevo


def quitar(el) -> None:
    el.getparent().remove(el)


def texto_de(el) -> str:
    return "".join(t.text or "" for t in el.iter(W_T))
