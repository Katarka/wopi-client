# wopi-client

Клиент-приложение для **Debian 12 (bookworm)** и **Debian 13 (trixie)**, которое
открывает документы **docx / xlsx / pptx** в браузере через **ONLYOFFICE Online
Office Server 2019**, выступая при этом **стороной WOPI (WOPI host)**.

## Как это работает

```
 Пользователь дважды кликает report.docx
        │  (MIME-ассоциация → Exec=wopi-client %u)
        ▼
 ┌────────────────────────────┐          ┌───────────────────────────────┐
 │ wopi-client (на рабочей    │          │ ONLYOFFICE OOS 2019         │
 │ станции, Debian 12/13)     │          │ (Document Server)             │
 │                            │          │                               │
 │ 1. поднимает WOPI-сервер на│◄─GET/PUT─│ 2. скачивает файл GetFile,   │
 │    https://localhost:PORT  │          │    сохраняет PutFile,         │
 │    (CheckFileInfo/GetFile/ │          │    блокирует Lock/Unlock      │
 │    PutFile/Lock…)          │          │                               │
 │ 2. открывает в браузере    │─HTTPS────► 3. показывает веб-редактор    │
 │    страницу Launch с       │          │    OnlyOffice в iframe        │
 │    DocsAPI.DocEditor       │          │                               │
 └────────────────────────────┘          └───────────────────────────────┘
```

* Приложение реализует WOPI-протокол локально (только стандартная библиотека
  Python 3, зависимостей в runtime нет): `CheckFileInfo`, `GetFile`, `PutFile`,
  `Lock`/`Unlock`/`RefreshLock`/`Relock`/`GetLock`, `Finalize`, `PutRelative`,
  `Copy`, `Rename`, а также **WOPI discovery** (`GET /wopi/discovery`) —
  манифест хоста в формате спецификации WOPI, который использует серверная
  часть ONLYOFFICE для сопоставления форматов и действий view/edit.
* Для запуска редактора открывается страница, подключающая
  `<OOS>/web-apps/apps/api/documents/api.js` и создающая объект
  `DocsAPI.DocEditor`, где `document.url` и `callbackUrl` указывают на локальный
  WOPI-эндпоинт. Document Server сам обращается к WOPI host за содержимым и
  сохраняет изменения.
* Локальный сервер слушает **только loopback**; доступ извне (например, из
  Docker-контейнера Document Server) возможен только при явном включении
  `bind_all` + обязательном JWT-секрете (каждый запрос проверяется по HS256).
* HTTPS — по умолчанию (self-signed сертификат для `localhost` генерируется
  автоматически через `openssl`). Это необходимо, чтобы браузер не блокировал
  смешанное содержимое при работе OOS по https.

## Сборка .deb пакета

На машине сборки (или в чистом контейнере debian:12 / debian:13):

```bash
sudo apt install -y build-essential debhelper dh-python python3-all \
     python3-setuptools devscripts dpkg-dev
./build-deb.sh
# результат: ../wopi-client_1.0.0-1_all.deb
```

## Установка на рабочую станцию

```bash
sudo apt install ./wopi-client_1.0.0-1_all.deb
```

Пакет:

* ставит исполняемый `/usr/bin/wopi-client`;
* регистрирует системный `wopi-client.desktop` со списком MIME офисных
  форматов;
* в `postinst` делает **wopi-client редактором по умолчанию** для
  `application/msword`, `…wordprocessingml.document`, `application/vnd.ms-excel`,
  `…spreadsheetml.sheet`, `application/vnd.ms-powerpoint`,
  `…presentationml.presentation`, `text/csv`, `application/rtf`
  (обновляет `/usr/share/applications/defaults.list`);
* в `prerm` снимает ассоциации.

Проверить/переключить ассоциацию вручную:

```bash
xdg-mime query default application/vnd.openxmlformats-officedocument.wordprocessingml.document
xdg-mime default wopi-client.desktop application/vnd.openxmlformats-officedocument.wordprocessingml.document
```

## Первичная настройка клиента

```bash
# привязать сервер документов и общий секрет JWT (SecretJwt из local.json OOS)
wopi-client link https://oos.corp.example.com --secret 'SuperSecretJWT'

# показать конфигурацию (~/.config/wopi-client/config.json)
wopi-client config --show
wopi-client config --set port=9944 default_mode=view
wopi-client config --add-root ~/Проекты
```

## Настройка Online Office Server 2019

Скрипт `scripts/setup-oos.sh` включает поддержку WOPI в Document Server
(`services.CoAuthoring.Wopi.enabled = true`) и разрешает обращения к частным
адресам (`request-filtering-agent.allowPrivateIPAddress = true` — иначе DS
заблокирует `https://localhost:…`). После изменений перезапустите `ds-all`
или контейнер.

Важно про сетевую топологию: WOPI-сервер клиента слушает `127.0.0.1`, а
Document Server должен уметь к нему подключиться. Возможные схемы:

1. **DS в Docker на том же хосте** — запустите контейнер с
   `--add-host=host.docker.internal:host-gateway` и на клиенте выполните  
   `wopi-client link https://oos… --secret … --public-host host.docker.internal --bind-all`
   (прослушивание 0.0.0.0 допускается только с JWT-секретом; дополнительно
   ограничьте порт файрволом: `ufw allow from 172.17.0.0/16 to any port <port>`).
2. **SSH-туннель** — `ssh -R 9944:localhost:9944 oos-host`, в конфиге клиента
   `public_host` = адрес, видимый DS, `port=9944`.
3. **Доверенный TLS** — добавьте CA вашего OOS в доверие системы
   (`/usr/local/share/ca-certificates/… && update-ca-certificates`), иначе
   один раз примите self-signed сертификат OOS в браузере.

## Использование

```bash
wopi-client ~/Documents/report.docx        # открыть документ
wopi-client open ~/Tables/book.xlsx --mode view
wopi-client status                         # состояние и конфиг
python3 test/test_wopi.py                  # интеграционные тесты протокола
```

Двойной клик по docx/xlsx/pptx в файловом менеджере (Nautilus, Dolphin,
Nemo, Thunar) после установки пакета открывает документ в браузере через
редактор OOS; сохранение (Ctrl+S / закрытие вкладки) пишет изменения обратно
в файл на диске через `PutFile`.

## Безопасность

* Доступ к локальному WOPI-серверу — только с loopback (или с JWT-проверкой
  каждого запроса при `bind_all`).
* Открытие файлов ограничено списком `allowed_roots` (по умолчанию — `$HOME`).
* Атомарная запись файла (временный файл + `rename`), конфликтные локи
  возвращают `409` согласно спецификации WOPI.
* Секретный ключ хранится в `~/.config/wopi-client/config.json` (права 0600).

## Структура репозитория

```
src/wopi_client/app.py        — всё приложение (stdlib-only)
pyproject.toml                — сборка Python-пакета, entry point wopi-client
debian/                       — control, rules, postinst/prerm (ассоциации MIME)
packaging/                    — .desktop, autostart, иконка, session-start.sh
scripts/make_icon.py          — генератор PNG-иконки (без зависимостей)
scripts/setup-oos.sh          — помощь по включению WOPI на стороне OOS
test/test_wopi.py             — интеграционные тесты WOPI-протокола
build-deb.sh                  — сборка .deb
```
