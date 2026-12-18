#!/usr/bin/env bash
# Instala o ACTUALIZA el Monitor de arbitraje como servicio 24/7 en un servidor Ubuntu (DigitalOcean).
# Uso, conectado al servidor como root:
#   curl -fsSL https://raw.githubusercontent.com/David-Francisco-Orquera/archivador-digital/main/monitor_arbitraje/deploy/instalar_servidor.sh | bash
# Se puede repetir cuando quiera: baja la última versión y reinicia el servicio. No toca .env, config.json
# ni la base de cuotas. No toca el bot de inversiones (servicio y carpeta distintos).
set -euo pipefail

REPO=https://github.com/David-Francisco-Orquera/archivador-digital.git
RAMA=${RAMA:-main}
RAIZ=/opt/monitor_arbitraje
CODIGO=$RAIZ/codigo
APP=$CODIGO/monitor_arbitraje
USUARIO=monitorarb
SERVICIO=monitor-arbitraje

[ "$(id -u)" -eq 0 ] || { echo "Ejecuta este script como root." >&2; exit 1; }

echo "==> Paquetes del sistema"
export DEBIAN_FRONTEND=noninteractive
apt-get update -qq
apt-get install -y -qq git python3 python3-venv python3-pip openssl >/dev/null

if ! swapon --show | grep -q .; then
  echo "==> Creando 1 GB de memoria de intercambio"
  fallocate -l 1G /swapfile && chmod 600 /swapfile && mkswap /swapfile >/dev/null && swapon /swapfile
  grep -q '^/swapfile' /etc/fstab || echo '/swapfile none swap sw 0 0' >> /etc/fstab
fi

id -u "$USUARIO" >/dev/null 2>&1 || useradd --system --home "$RAIZ" --shell /usr/sbin/nologin "$USUARIO"
mkdir -p "$RAIZ/datos"

git config --global --add safe.directory "$CODIGO" 2>/dev/null || true
echo "==> Código (solo las carpetas que usa: monitor, buscador de arbitraje y piezas)"
if [ -d "$CODIGO/.git" ]; then
  git -C "$CODIGO" fetch -q --depth 1 origin "$RAMA"
  git -C "$CODIGO" checkout -q -B "$RAMA" FETCH_HEAD
else
  rm -rf "$CODIGO"
  git clone -q --depth 1 --filter=blob:none --sparse --branch "$RAMA" "$REPO" "$CODIGO"
fi
git -C "$CODIGO" sparse-checkout set monitor_arbitraje buscador_arbitraje/app biblioteca/piezas

echo "==> Python y librerías"
[ -d "$RAIZ/.venv" ] || python3 -m venv "$RAIZ/.venv"
"$RAIZ/.venv/bin/pip" install -q --upgrade pip
"$RAIZ/.venv/bin/pip" install -q -r "$APP/requirements.txt"

# Ajustes y claves viven FUERA del código (no se pierden al actualizar). El programa los lee por enlace.
[ -f "$RAIZ/config.json" ] || cp "$APP/config.ejemplo.json" "$RAIZ/config.json"
[ -f "$RAIZ/.env" ] || cp "$APP/.env.ejemplo" "$RAIZ/.env"
# 1.1: si config.json no tiene casas elegidas, se ponen las que aceptan Ecuador (David 2026-12-18)
"$RAIZ/.venv/bin/python" - "$RAIZ/config.json" "$APP/config.ejemplo.json" <<'EOPY'
import json, sys
ruta, ejemplo = sys.argv[1], sys.argv[2]
c = json.load(open(ruta, encoding="utf-8"))
if not c.get("casas_permitidas"):
    c["casas_permitidas"] = json.load(open(ejemplo, encoding="utf-8"))["casas_permitidas"]
    json.dump(c, open(ruta, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    print("Casas: solo las que aceptan Ecuador (" + ", ".join(c["casas_permitidas"]) + ")")
EOPY
ln -sfn "$RAIZ/config.json" "$APP/config.json"
ln -sfn "$RAIZ/.env" "$APP/.env"
ln -sfn "$RAIZ/datos" "$APP/datos"
chown -R "$USUARIO:$USUARIO" "$RAIZ"
chmod 600 "$RAIZ/.env"

cat > /usr/local/bin/monitor-arbitraje <<EOS
#!/usr/bin/env bash
# Atajo: monitor-arbitraje revisar | ligas | leer-ahora | informe [AAAA-MM-DD] | grabador | estado | registro
case "\${1:-}" in
  estado)   systemctl status $SERVICIO --no-pager ;;
  registro) journalctl -u $SERVICIO -n 60 --no-pager ;;
  *)        cd $APP && sudo -u $USUARIO $RAIZ/.venv/bin/python -m monitor "\$@" ;;
esac
EOS
chmod +x /usr/local/bin/monitor-arbitraje

if ! grep -q '^ODDS_API_KEY=.\+' "$RAIZ/.env"; then
  echo
  echo "FALTA LA CLAVE. Abre el archivo de claves con:  nano $RAIZ/.env"
  echo "pon ODDS_API_KEY=... (y TELEGRAM_TOKEN / TELEGRAM_CHAT si quieres avisos), guarda con Ctrl+O, Enter, Ctrl+X"
  echo "y vuelve a correr este mismo comando."
  exit 0
fi

# Clave del grabador (la PC de Ecuador que manda las cuotas de Bet593, Ecuabet y Sportbet)
if ! grep -q '^GRABADOR_TOKEN=.\+' "$RAIZ/.env"; then
  sed -i '/^GRABADOR_TOKEN=/d' "$RAIZ/.env"
  echo "GRABADOR_TOKEN=$(openssl rand -hex 24)" >> "$RAIZ/.env"
fi

echo "==> Puerta segura (HTTPS) para el grabador"
IP=$(hostname -I | awk '{print $1}')
DOMINIO="$(echo "$IP" | tr . -).sslip.io"
apt-get install -y -qq caddy >/dev/null
cat > /etc/caddy/monitor-arbitraje.caddy <<EOS
# Solo deja pasar al receptor del Monitor de arbitraje (todo lo demás: 404)
$DOMINIO {
    @grabador path /cuotas /salud
    handle @grabador {
        reverse_proxy 127.0.0.1:8091
    }
    handle {
        respond 404
    }
}
EOS
if grep -q 'root \* /usr/share/caddy' /etc/caddy/Caddyfile 2>/dev/null; then
  echo "import monitor-arbitraje.caddy" > /etc/caddy/Caddyfile        # el de fábrica no sirve para nada
elif ! grep -q 'import monitor-arbitraje.caddy' /etc/caddy/Caddyfile 2>/dev/null; then
  echo "import monitor-arbitraje.caddy" >> /etc/caddy/Caddyfile
fi
if ufw status 2>/dev/null | grep -q "Status: active"; then
  ufw allow 80/tcp >/dev/null      # solo para que Let's Encrypt entregue el certificado
  ufw allow 443/tcp >/dev/null
fi
systemctl enable -q caddy
systemctl reload caddy 2>/dev/null || systemctl restart caddy
echo "https://$DOMINIO" > "$RAIZ/datos/direccion_grabador.txt"
chown "$USUARIO:$USUARIO" "$RAIZ/datos/direccion_grabador.txt"

echo "==> Verificación"
monitor-arbitraje revisar || { echo "La verificación falló: revisa $RAIZ/.env" >&2; exit 1; }

echo "==> Servicio que arranca solo y se reinicia si falla"
cat > /etc/systemd/system/$SERVICIO.service <<EOS
[Unit]
Description=Monitor de arbitraje (graba cuotas y arma informes)
After=network-online.target
Wants=network-online.target

[Service]
User=$USUARIO
WorkingDirectory=$APP
ExecStart=$RAIZ/.venv/bin/python -m monitor correr
Restart=always
RestartSec=30
MemoryMax=300M

[Install]
WantedBy=multi-user.target
EOS
systemctl daemon-reload
systemctl enable -q $SERVICIO
systemctl restart $SERVICIO
sleep 3
systemctl is-active --quiet $SERVICIO && echo "LISTO: el Monitor de arbitraje está corriendo." \
  || { echo "El servicio no arrancó. Mira: monitor-arbitraje registro" >&2; exit 1; }
echo "Para el grabador de la PC (casas de Ecuador) escribe:  monitor-arbitraje grabador"
