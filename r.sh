#!/data/data/com.termux/files/usr/bin/bash
# Revisa el navegador interno del Buscador de arbitraje en el celular. Solo abre paginas publicas y muestra el resultado.
cat > "$PREFIX/tmp/arbi_rev.sh" <<'DEBIAN'
export PATH=/opt/arbitraje/bin:$PATH LANG=C.UTF-8 PYTHONUTF8=1 QT_QPA_PLATFORM=offscreen QT_QUICK_BACKEND=software
d="/sdcard/Documents/Buscador de arbitraje"; [ -w "$d" ] && export BUSCADOR_DE_ARBITRAJE_DATOS="$d"
export QTWEBENGINE_CHROMIUM_FLAGS="--no-sandbox --disable-gpu --disable-software-rasterizer --disable-dev-shm-usage"
Q=$(echo /opt/arbitraje/py/lib/python3*/site-packages/PySide6)
echo "== LIBRERIAS QUE FALTAN"
for f in $Q/Qt/lib/libQt6WebEngine*.so.6 $Q/QtWebEngine*.so $Q/Qt/libexec/QtWebEngineProcess; do ldd $f 2>&1 | grep "not found"; done | sort -u
echo "== NAVEGADOR"
cat > /tmp/arbi_rev.py <<'PY'
import sys, time
sys.path[:0] = ["/opt/arbitraje/repo/buscador_arbitraje", "/opt/arbitraje/repo/biblioteca"]
try:
    from PySide6.QtWidgets import QApplication
    a = QApplication([])
    from piezas import rutas
    rutas.NOMBRE = "Buscador de arbitraje"
    from app import navegador, lectores
    n = navegador.Navegador()
    n.page.renderProcessTerminated.connect(lambda e, c: print("  PROCESO CAIDO:", e, c, flush=True))
    n.page.loadingChanged.connect(lambda i: i.errorString() and print("  error:", i.errorString(), i.errorCode(), flush=True))
    t = time.time(); ok = n.cargar("https://github.com/")
    print(f"GitHub (prueba de internet): {'ABRE' if ok else 'NO ABRE'} en {time.time()-t:.0f} s", flush=True)
    for c in lectores.cargar_casas():
        if c.get("tipo") != "navegador" or not c.get("activa"):
            continue
        t = time.time()
        r = n.leer(c)
        evs, _ = lectores.eventos_de_capturas(r["capturas"], c["casa"])
        kb = sum(len(x.get("body", "")) for x in r["capturas"]) // 1024
        print(f"{c['casa']}: {r['estado']} en {time.time()-t:.0f} s | {len(evs)} partidos | {len(r['capturas'])} respuestas, {kb} KB"
              f" | titulo: {str(n.js('document.title', 5))[:40]} | {r.get('detalle', '')[:90]}", flush=True)
except BaseException:
    import traceback; traceback.print_exc(file=sys.stdout)
sys.stdout.flush()
import os; os._exit(0)
PY
timeout 1200 /opt/arbitraje/py/bin/python /tmp/arbi_rev.py 2>/tmp/arbi_rev_err.txt; echo "salida: $?"
echo "== MENSAJES"
grep -vE "OpenGL|QRhi|RHI" /tmp/arbi_rev_err.txt | cut -c1-260 | sort | uniq -c | sort -rn | head -12
echo "== ULTIMO USO DEL PROGRAMA"
grep -vE "OpenGL|QRhi|RHI" /tmp/arbi_error.txt 2>/dev/null | cut -c1-260 | tail -8
echo "Memoria:"; free -m 2>/dev/null | head -3
echo "== FIN"
DEBIAN
pkill -f BuscadorArbitraje.pyw 2>/dev/null; sleep 2
echo "Leyendo casa por casa. Puede tardar unos 10 minutos: deje Termux en pantalla."
proot-distro login debian --shared-tmp -- bash /tmp/arbi_rev.sh
