#!/bin/bash
# setup-oos.sh — настройка серверной части: включает WOPI в OnlyOffice
# Online Office Server 2019 (Document Server) и выдаёт рекомендации для клиента.
#
# Запускать НА СЕРВЕРЕ с OOS (обычно docker-контейнер onlyoffice/documentserver).
set -euo pipefail

DS_CONTAINER="${DS_CONTAINER:-onlyoffice-documentserver}"
LOCAL_HOST="${LOCAL_HOST:-host.docker.internal}"   # как DS видит машину пользователя

echo "== 1. Включение поддержки WOPI в Document Server =="
if command -v docker >/dev/null 2>&1 && docker ps --format '{{.Names}}' | grep -qx "$DS_CONTAINER"; then
    docker exec "$DS_CONTAINER" sudo supervisorctl stop ds-docs-v6.4 2>/dev/null || \
    docker exec "$DS_CONTAINER" sudo supervisorctl stop all || true

    # включение WOPI в default.json (запасной вариант; production.json приоритетнее)
    cat > /tmp/wopi-enable.js <<'JS'
const fs = require("fs");
const f = "/etc/onlyoffice/documentserver/default.json";
let raw = fs.readFileSync(f, "utf8").replace(/^\s*\/\/.*$/gm, "");
const j = JSON.parse(raw);
j.services.CoAuthoring.Wopi = j.services.CoAuthoring.Wopi || {};
j.services.CoAuthoring.Wopi.enabled = true;
fs.writeFileSync(f, JSON.stringify(j, null, 2));
console.log("WOPI enabled in default.json");
JS
    docker cp /tmp/wopi-enable.js "$DS_CONTAINER:/tmp/wopi-enable.js"
    docker exec "$DS_CONTAINER" node /tmp/wopi-enable.js
    rm -f /tmp/wopi-enable.js
    cat > /tmp/wopi-production.json <<'JSON'
{
  "services": {
    "CoAuthoring": {
      "Wopi": { "enabled": true },
      "request-filtering-agent": {
        "allowPrivateIPAddress": true,
        "allowMetaIPAddress": false
      }
    }
  }
}
JSON
    docker cp /tmp/wopi-production.json "$DS_CONTAINER:/etc/onlyoffice/documentserver/production.json"
    rm -f /tmp/wopi-production.json
    docker exec "$DS_CONTAINER" sudo supervisorctl start all

    echo
    echo "== 2. Доступ Document Server к localhost клиента =="
    echo "Так как wopi-сервер слушает 127.0.0.1 машины пользователя, а DS работает"
    echo "в Docker, у клиента должен быть адрес, доступный из контейнера."
    echo "Варианты:"
    echo "  a) запустить клиент с портом на сетевом интерфейсе LAN (небезопасно);"
    echo "  b) пробросить порт через ssh -R на сервер (см. README, раздел SSH tunnel);"
    echo "  c) использовать host.docker.internal (добавьте --add-host=host.docker.internal:host-gateway при запуске контейнера)."
    echo
    echo "Проверка: docker exec $DS_CONTAINER curl -sk https://$LOCAL_HOST:<port>/ | head -3"
else
    cat <<'TEXT'
Контейнер Document Server не найден. Если OOS установлен как systemd-служба:

  1. Отредактируйте /etc/onlyoffice/documentserver/production.json:
     {
       "services": {
         "CoAuthoring": {
           "Wopi": { "enabled": true },
           "request-filtering-agent": { "allowPrivateIPAddress": true }
         }
       }
     }
  2. systemctl restart ds-all
TEXT
fi

echo
echo "== 3. Клиентская машина =="
cat <<TEXT
Установите пакет и привяжите клиент к серверу:
  sudo apt install ./wopi-client_1.0.0-1_all.deb
  wopi-client link https://<адрес-OOS> --secret <JWT-секрет из local.json>
TEXT
