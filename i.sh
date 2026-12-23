#!/data/data/com.termux/files/usr/bin/bash
# Instala el Buscador de arbitraje en un celular Android con Termux. Se puede volver a correr si algo se corta.
# Uso:  bash ~/storage/downloads/instalar_buscador.sh       Después, para abrirlo:  arbitraje
set -e
paso() { printf '\n\033[1;32m== %s\033[0m\n' "$1"; }
falla() { printf '\n\033[1;31mNO SE PUDO: %s\033[0m\n' "$1"; exit 1; }
trap 'printf "\n\033[1;31mSe detuvo en: %s\nMande una captura de las ultimas lineas.\033[0m\n" "$BASH_COMMAND"' ERR

[ -n "$PREFIX" ] && command -v pkg >/dev/null || falla "esto se corre dentro de Termux."
[ "$(uname -m)" = aarch64 ] || falla "este celular no es de 64 bits (aarch64) y el navegador del programa no existe para el."
libre=$(df -k "$HOME" | awk 'NR==2{print int($4/1024)}')
[ "$libre" -ge 4000 ] || falla "hacen falta unos 4 GB libres y hay $libre MB."
command -v termux-wake-lock >/dev/null && termux-wake-lock || true

paso "1 de 4: herramientas de Termux"
export DEBIAN_FRONTEND=noninteractive
pkg update -y
apt-get -y -o Dpkg::Options::=--force-confold upgrade
pkg install -y x11-repo
pkg install -y proot-distro termux-x11-nightly procps

paso "2 de 4: Debian (el Linux donde corre el programa)"
proot-distro login debian -- true >/dev/null 2>&1 || proot-distro install debian

cat > "$PREFIX/tmp/arbi_debian.sh" <<'DEBIAN'
set -e
export DEBIAN_FRONTEND=noninteractive
PAQ="ca-certificates git python3 python3-venv openbox x11-utils fonts-dejavu-core libegl1 libgl1 libx11-xcb1
  libxcomposite1 libxdamage1 libxext6 libxfixes3 libxrandr2 libxtst6 libasound2t64 libdbus-1-3 libexpat1
  libfontconfig1 libfreetype6 libgbm1 libglib2.0-0t64 libgssapi-krb5-2 libnspr4 libnss3 libudev1 libxkbfile1
  libxkbcommon-x11-0 libxkbcommon0 libxcb-cursor0 libxcb-dri3-0 libxcb-icccm4 libxcb-image0 libxcb-keysyms1
  libxcb-randr0 libxcb-render-util0 libxcb-render0 libxcb-shape0 libxcb-shm0 libxcb-sync1 libxcb-util1
  libxcb-xfixes0 libxcb-xkb1 libzstd1 libbrotli1
  liblcms2-2 libminizip1t64 libopus0 libsnappy1v5 libwebp7 libwebpmux3 libwebpdemux2"
faltan=""
for p in $PAQ; do
  [ "$(dpkg-query -W -f='${Status}' $p 2>/dev/null)" = "install ok installed" ] || faltan="$faltan $p"
done
if [ -n "$faltan" ]; then
  rm -rf /var/lib/apt/lists/*
  # Con https la red del celular no puede cambiar la respuesta de Debian (paso con http). Se sigue revisando la firma.
  [ -s /etc/ssl/certs/ca-certificates.crt ] && sed -i 's|http://deb.debian.org|https://deb.debian.org|g' /etc/apt/sources.list /etc/apt/sources.list.d/* 2>/dev/null || true
  apt-get update || { echo "La red de internet cambio la respuesta de Debian: pruebe con otra red wifi o con datos."; exit 1; }
  apt-cache show libminizip1t64 >/dev/null 2>&1 || faltan=$(echo "$faltan" | sed 's/libminizip1t64/libminizip1/')
  apt-get install -y --no-install-recommends $faltan
else
  echo "Las librerias de Debian ya estan instaladas: se salta este paso."
fi
[ -x /opt/arbitraje/py/bin/python ] || python3 -m venv /opt/arbitraje/py
# Con internet inestable: retoma la descarga cortada y lo ya bajado queda guardado para el siguiente intento.
listo=no
for i in 1 2 3 4 5 6; do
  /opt/arbitraje/py/bin/pip install --timeout 60 --retries 15 --resume-retries 40 PySide6==6.12.0 openpyxl==3.1.5 && { listo=si; break; }
  echo "Se corto la descarga (intento $i de 6). Reintento en 10 segundos..."; sleep 10
done
[ $listo = si ]
/opt/arbitraje/py/bin/pip cache purge >/dev/null 2>&1 || true
[ -d /opt/arbitraje/repo/.git ] || git clone --depth 1 https://github.com/David-Francisco-Orquera/archivador-digital /opt/arbitraje/repo

mkdir -p /opt/arbitraje/bin
# Lo que el programa quiera abrir (paginas de las casas, Excel) lo abre Android: se deja en un buzon que lee Termux.
cat > /opt/arbitraje/bin/xdg-open <<'X'
#!/bin/sh
printf '%s\n' "$1" >> /tmp/arbi_abrir
X
chmod +x /opt/arbitraje/bin/xdg-open
cat > /opt/arbitraje/openbox.xml <<'X'
<?xml version="1.0" encoding="UTF-8"?>
<openbox_config xmlns="http://openbox.org/3.4/rc">
  <theme><name>Clearlooks</name><titleLayout>LC</titleLayout><font place="ActiveWindow"><name>DejaVu Sans</name><size>24</size></font><font place="InactiveWindow"><name>DejaVu Sans</name><size>24</size></font></theme>
  <placement><policy>Smart</policy><center>yes</center></placement>
  <mouse><context name="Titlebar"><mousebind button="Left" action="Drag"><action name="Move"/></mousebind></context>
    <context name="Close"><mousebind button="Left" action="Click"><action name="Close"/></mousebind></context>
    <context name="Client"><mousebind button="Left" action="Press"><action name="Focus"/><action name="Raise"/></mousebind></context></mouse>
  <applications><application type="normal"><maximized>yes</maximized></application></applications>
</openbox_config>
X
# Modo celular: el mismo programa sin tocarlo, pero solo la pagina principal de cada casa (con «todo»: todos los deportes).
cat > /opt/arbitraje/celular.py <<'X'
import os, runpy, sys
prog = sys.argv[1]
carpeta = os.path.dirname(prog)
sys.path[:0] = [carpeta, os.path.join(os.path.dirname(carpeta), "biblioteca")]
if os.environ.get("ARBI_MODO") != "todo":
    from app import lectores
    lectores.MAX_DEPORTES = 0
sys.argv = sys.argv[1:]
runpy.run_path(prog, run_name="__main__")
X
cat > /opt/arbitraje/bin/correr <<'X'
#!/bin/bash
export PATH=/opt/arbitraje/bin:$PATH LANG=C.UTF-8 PYTHONUTF8=1 TZ=America/Guayaquil
export QT_QUICK_BACKEND=software QT_XCB_GL_INTEGRATION=none
export QTWEBENGINE_CHROMIUM_FLAGS="--no-sandbox --disable-gpu --disable-software-rasterizer --disable-dev-shm-usage"
prog=/opt/arbitraje/repo/buscador_arbitraje/BuscadorArbitraje.pyw
py=/opt/arbitraje/py/bin/python
if [ "$1" = diagnostico ]; then
  QT_QPA_PLATFORM=offscreen $py $prog --diagnostico --silencioso; r=$?
  grep -E '^RESULTADO|FALL|ERROR' /opt/arbitraje/repo/buscador_arbitraje/logs/diagnostico.txt
  [ $r = 0 ] || exit $r
  QT_QPA_PLATFORM=offscreen timeout 120 $py - 2>/tmp/arbi_nav.txt <<'P'
import os, sys
sys.path[:0] = ["/opt/arbitraje/repo/buscador_arbitraje", "/opt/arbitraje/repo/biblioteca"]
from PySide6.QtWidgets import QApplication
a = QApplication([])
from app import navegador
n = navegador.Navegador()
n.cargar("data:text/html,<title>hola</title>x")
bien = n.js("document.title + (6*7)", 20) == "hola42"
print("NAVEGADOR INTERNO:", "OK" if bien else "NO RESPONDE", flush=True)
os._exit(0 if bien else 1)
P
  r=$?; [ $r = 0 ] || tail -n 12 /tmp/arbi_nav.txt; exit $r
fi
timeout 30 git -C /opt/arbitraje/repo pull -q --ff-only || echo "(sin version nueva o sin internet: sigo con la que hay)"
d="/sdcard/Documents/Buscador de arbitraje"        # visible desde el celular
if mkdir -p "$d" 2>/dev/null && [ -w "$d" ]; then export BUSCADOR_DE_ARBITRAJE_DATOS="$d"; fi
for i in $(seq 40); do xdpyinfo >/dev/null 2>&1 && break; sleep 0.5; done
xdpyinfo >/dev/null 2>&1 || { echo "No responde la pantalla de Termux:X11. Revise que esa app este instalada."; exit 1; }
sleep 2                                            # que la pantalla tome su tamano
export QT_SCALE_FACTOR=$(xdpyinfo | awk '/dimensions:/{split($2,a,"x"); m=(a[1]>a[2])?a[1]:a[2]; s=m/1200; if(s<0.6)s=0.6; if(s>3)s=3; printf "%.2f",s}')
openbox --config-file /opt/arbitraje/openbox.xml >/dev/null 2>&1 & ob=$!
$py /opt/arbitraje/celular.py $prog 2>/tmp/arbi_error.txt & pp=$!
trap 'kill $pp 2>/dev/null' INT TERM HUP            # CTRL + C en Termux tambien lo cierra
wait $pp; r=$?
kill $ob 2>/dev/null
exit $r
X
chmod +x /opt/arbitraje/bin/correr
DEBIAN

paso "3 de 4: el programa y su navegador (lo mas largo: unos 300 MB)"
proot-distro login debian --shared-tmp -- bash /tmp/arbi_debian.sh

cat > "$PREFIX/bin/arbitraje" <<'X'
#!/data/data/com.termux/files/usr/bin/bash
# Abre el Buscador de arbitraje en la app Termux:X11.
T="$PREFIX/tmp"
buzon="$T/arbi_abrir"
: > "$buzon"
termux-wake-lock 2>/dev/null
pkill -f termux-x11 2>/dev/null; sleep 1
termux-x11 :0 >/dev/null 2>&1 & x=$!
am start --user 0 -n com.termux.x11/com.termux.x11.MainActivity >/dev/null 2>&1
sleep 2; timeout 6 termux-x11-preference "forceOrientation":"landscape" >/dev/null 2>&1   # siempre acostado
( tail -n 0 -f "$buzon" | while read -r u; do
    case "$u" in
      https://*) termux-open-url "$u" ;;
      file:///sdcard/*) r="${u#file://}"; termux-open "$(printf '%b' "${r//%/\\x}")" ;;
    esac
  done ) & b=$!
fin() { pkill -P $b 2>/dev/null; kill $b $x 2>/dev/null; pkill -f termux-x11 2>/dev/null; termux-wake-unlock 2>/dev/null; }
trap fin EXIT
echo "Abriendo... mire la app Termux:X11, con el celular acostado. Para cerrar: la X del programa."
modo=principal; [ "$1" = todo ] && modo=todo
[ $modo = todo ] && echo "Modo TODO: todos los deportes (puede tardar mas de 20 minutos)." || echo "Modo celular: solo la pagina principal de cada casa. Para todos los deportes: arbitraje todo"
proot-distro login debian --shared-tmp --env DISPLAY=:0 --env ARBI_MODO=$modo -- /opt/arbitraje/bin/correr || {
  echo "Se cerro con error. Ultimas lineas:"; tail -n 15 "$T/arbi_error.txt" 2>/dev/null; }
X
chmod +x "$PREFIX/bin/arbitraje"

paso "4 de 4: prueba"
proot-distro login debian --shared-tmp -- /opt/arbitraje/bin/correr diagnostico || falla "el programa quedo instalado, pero la prueba fallo."
rm -f "$PREFIX/tmp/arbi_debian.sh"
printf '\n\033[1;32mLISTO. Para abrirlo escriba:  arbitraje\033[0m\n'
