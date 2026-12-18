"""SONDA TEMPORAL (se borra antes de unir): cómo vienen los datos OCDS del SERCOP."""
import collections, json, os, urllib.request, warnings, zlib
import pytest


@pytest.mark.skipif(os.name != "nt", reason="solo en la PC de prueba")
def test_sonda():
    req = urllib.request.Request("https://data.open-contracting.org/en/publication/110/download?name=2022.jsonl.gz",
                                 headers={"Range": "bytes=0-6000000", "User-Agent": "Mozilla/5.0"})
    crudo = urllib.request.urlopen(req, timeout=120).read()
    d = zlib.decompressobj(16 + zlib.MAX_WBITS).decompress(crudo)
    lineas = [json.loads(x) for x in d.split(b"\n")[:-1] if x.strip()]
    out = [f"{len(lineas)} lineas; claves arriba: {sorted(lineas[0])[:20]}"]
    c = collections.Counter()
    rutas = collections.Counter()
    docs = collections.Counter()

    def rec(o, p=""):
        if isinstance(o, dict):
            for k, v in o.items():
                rutas[p + "." + k] += 1
                rec(v, p + "." + k)
        elif isinstance(o, list):
            for x in o[:3]:
                rec(x, p + "[]")
    ejemplo = None
    for r in lineas:
        rec(r)
        t = r.get("tender") or {}
        c["tender.status=" + str(t.get("status")) + " | " + str(t.get("statusDetails"))] += 1
        for a in r.get("awards") or []:
            c["award.status=" + str(a.get("status"))] += 1
        for k in r.get("contracts") or []:
            c["contract.status=" + str(k.get("status")) + " | " + str(k.get("statusDetails"))] += 1
        for sec in ("tender", ):
            for doc in (r.get(sec) or {}).get("documents") or []:
                docs[str(doc.get("documentType")) + " | " + str(doc.get("title"))[:40]] += 1
        if ejemplo is None and (r.get("contracts") and "COTO" in json.dumps(r)):
            ejemplo = r
    out.append("RUTAS: " + "; ".join(f"{k}" for k, n in rutas.most_common(150)))
    out.append("ESTADOS: " + "; ".join(f"{k}={n}" for k, n in c.most_common(40)))
    out.append("DOCS: " + "; ".join(f"{k}={n}" for k, n in docs.most_common(15)))
    out.append("EJEMPLO: " + json.dumps(ejemplo or lineas[0], ensure_ascii=False)[:5000])
    for t in out:
        warnings.warn(t)
