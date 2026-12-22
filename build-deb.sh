#!/bin/bash
# build-deb.sh — сборка .deb пакета wopi-client для Debian 12 (bookworm) / 13 (trixie).
#
# Требования (на машине сборки):
#   sudo apt install -y build-essential debhelper dh-python python3-all \
#        python3-setuptools devscripts
#
# Использование:
#   ./build-deb.sh            # собрать для текущего дистрибутива
#   DISTRO=bookworm ./build-deb.sh   # через pbuilder/sbuild, если настроен
set -euo pipefail

cd "$(dirname "$0")"

VERSION="${VERSION:-1.0.0}"
DISTRO="${DISTRO:-}"

# Иконка генерируется на лету, если отсутствует
if [ ! -f packaging/icons/wopi-client.png ]; then
    python3 scripts/make_icon.py
fi

# Синхронизируем версию в debian/changelog
dch --newversion "${VERSION}-1" -M --distribution "${DISTRO:-unstable}" \
    "wopi-client ${VERSION}: локальный WOPI-сервер для Microsoft OOS 2019" 2>/dev/null || {
    mkdir -p debian
    DATE=$(date -R)
    cat > debian/changelog <<EOF
wopi-client (${VERSION}-1) ${DISTRO:-unstable}; urgency=medium

  * Локальный WOPI-сервер (CheckFileInfo/GetFile/PutFile/Lock/Unlock).
  * Интеграция с Microsoft Office Online Server 2019 через браузер (WOPI).
  * Ассоциации с форматами MS Office по умолчанию (.desktop + defaults.list).

 -- wopi-client maintainers <maintainers@example.com>  ${DATE}
EOF
}

dpkg-buildpackage -us -uc -b

echo
echo "Готово. Пакеты:"
ls -l ../wopi-client_*.deb 2>/dev/null || echo "(смотрите в родительском каталоге)"
