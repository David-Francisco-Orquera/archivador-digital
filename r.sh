#!/data/data/com.termux/files/usr/bin/bash
# Revisa el navegador interno del Buscador de arbitraje en el celular. Solo abre paginas publicas y muestra el resultado.
cat > "$PREFIX/tmp/arbi_rev.sh" <<'DEBIAN'
export PATH=/opt/arbitraje/bin:$PATH LANG=C.UTF-8 PYTHONUTF8=1 QT_QPA_PLATFORM=offscreen QT_QUICK_BACKEND=software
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
    from app import navegador, lectores
    n = navegador.Navegador()
    n.page.renderProcessTerminated.connect(lambda e, c: print("  PROCESO CAIDO:", e, c, flush=True))
    n.page.loadingChanged.connect(lambda i: i.errorString() and print("  error:", i.errorString(), i.errorCode(), flush=True))
    casas = [(c["casa"], c["pagina"]) for c in lectores.CASAS_INICIALES if c.get("tipo") == "navegador"]
    for nombre, u in [("GitHub", "https://github.com/")] + casas:
        t = time.time()
        ok = n.cargar(u)
        print(f"{nombre}: {'ABRE' if ok else 'NO ABRE'} en {time.time()-t:.1f} s | titulo: {str(n.js('document.title', 5))[:50]}", flush=True)
except BaseException:
    import traceback; traceback.print_exc(file=sys.stdout)
sys.stdout.flush()
import os; os._exit(0)
PY
timeout 400 /opt/arbitraje/py/bin/python /tmp/arbi_rev.py 2>/tmp/arbi_rev_err.txt; echo "salida: $?"
echo "== MENSAJES"
grep -vE "OpenGL|QRhi|RHI" /tmp/arbi_rev_err.txt | cut -c1-260 | sort | uniq -c | sort -rn | head -12
echo "== ULTIMO USO DEL PROGRAMA"
grep -vE "OpenGL|QRhi|RHI" /tmp/arbi_error.txt 2>/dev/null | cut -c1-260 | tail -8
echo "== FIN"
DEBIAN
proot-distro login debian --shared-tmp -- bash /tmp/arbi_rev.sh
