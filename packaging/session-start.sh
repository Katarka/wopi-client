#!/bin/sh
# session-start.sh — вызывается из autostart при входе пользователя в сессию.
# 1) Если wopi-client ещё не привязан к серверу документов — показываем подсказку.
# 2) Обновляем пользовательские MIME-ассоциации (на случай, если пользователь
#    ранее выбрал другой редактор по умолчанию, а админ хочет вернуть wopi-client).

set -u

CONF="$HOME/.config/wopi-client/config.json"

if [ ! -f "$CONF" ]; then
    if command -v notify-send >/dev/null 2>&1; then
        notify-send "wopi-client" \
            "Для работы свяжите клиент с сервером документов: wopi-client link https://oos.example.com --secret <ключ>" \
            || true
    fi
fi

exit 0
