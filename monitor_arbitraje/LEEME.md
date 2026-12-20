# Monitor de arbitraje (servidor 24/7)

Programa SIN ventana que vive en el servidor de DigitalOcean (igual que el bot de inversiones, pero
aparte). Graba las cuotas de las casas **antes** de cada partido y en el **medio tiempo**, con fecha y
hora, y cada mañana manda un informe que dice si hubo o no una surebet que se pudo hacer.
Solo lee y anota: nunca inicia sesión ni apuesta.

## Qué reutiliza
- `buscador_arbitraje/app/nucleo.py`: juntar el mismo partido entre casas y calcular la surebet y el reparto.
- `biblioteca/piezas/excel.py` (Excel con el formato de la casa) y `textos.py`.

## De dónde salen las cuotas
The Odds API (the-odds-api.com). Plan gratis: 500 créditos al mes; cada lectura de una liga cuesta
mercados × regiones (con 1X2 y región "eu" = 1 crédito). Una lectura trae todos los partidos de la liga.
Las casas de Ecuador (Bet593, Ecuabet, Sportbet) bloquean a los servidores de internet; se respeta y
siguen en el programa de la PC. `monitor-arbitraje probar-casas` lo revisa desde el servidor.

## Cuándo toma fotos (minutos desde el inicio, en config.json)
24 h antes, 1 h antes, al inicio (-3), y en el medio tiempo a los 50 y 57 minutos de reloj.

## Instalar o actualizar (en el servidor, como root)
    curl -fsSL https://raw.githubusercontent.com/David-Francisco-Orquera/archivador-digital/main/monitor_arbitraje/deploy/instalar_servidor.sh | bash
La primera vez pide poner la clave en `/opt/monitor_arbitraje/.env` (con `nano`) y volver a correrlo.

## Atajos en el servidor
- `monitor-arbitraje revisar`: clave, créditos y próximos partidos
- `monitor-arbitraje ligas`: ligas disponibles para `config.json`
- `monitor-arbitraje informe 2026-12-20`: informe de ese día (Excel en `/opt/monitor_arbitraje/datos/informes`)
- `monitor-arbitraje registro`: registro acumulado de todas las surebets ya jugadas y cuánto se habría ganado (también va en el informe diario, hoja "Registro acumulado", y con `/registro` en Telegram)
- `monitor-arbitraje estado` / `registro`: si está corriendo y sus últimos mensajes

## Probar
    python -m pytest monitor_arbitraje/pruebas -q
