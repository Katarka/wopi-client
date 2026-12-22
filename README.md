# wopi-client

Клиент-приложение для **Debian 12 (bookworm)** и **Debian 13 (trixie)**, которое
открывает документы **docx / xlsx / pptx** в браузере через **Microsoft Office
Online Server 2019** (Word/Excel/PowerPoint Web Apps), выступая при этом
**стороной WOPI (WOPI host)** по спецификации MS-WOPI.

## Как это работает

```
 Пользователь дважды кликает report.docx
        │  (MIME-ассоциация → Exec=wopi-client %u)
        ▼
 ┌────────────────────────────┐          ┌───────────────────────────────┐
 │ wopi-client (на рабочей    │          │ Microsoft OOS 2019 (ферма    │
 │ станции, Debian 12/13)     │          │ WAC/WopiWeb)                  │
 │                            │          │                               │
 │ 1. поднимает WOPI-сервер на│◄─GET/PUT─│ 2. CheckFileInfo, GetFile,   │
 │    https://host:PORT       │          │    PutFile, Lock/Unlock/…     │
 │    (MS-WOPI host API)      │          │    (подпись ProofKey)         │
 │ 2. открывает в браузере    │─HTTPS────► 3. wopiw.aspx -> редактор     │
 │    WOPI-URL:               │          │    Word/Excel/PPT Web App     │
 │    /wopiw.aspx?WOPISrc=…   │          │    (Binding Redirect)         │
 └────────────────────────────┘          └───────────────────────────────┘
```

* Приложение реализует WOPI-протокол локально (только стандартная библиотека
  Python 3, зависимостей в runtime нет): `CheckFileInfo`, `GetFile`, `PutFile`,
  `Lock`/`Unlock`/`RefreshLock`/`Relock`/`GetLock`, `Finalize`, `PutRelative`,
  `Copy`, `Rename`, а также **WOPI discovery** в формате MS-OFD
  (`GET /hosting/discovery` — XML с `<app>/<action urlsrc=…>` для
  Word/Excel/PowerPoint и действий view/edit; JSON-алиас `/wopi/discovery`
  сохранён). Действия Lock API принимаются и в каноническом стиле MS-WOPI
  (`POST …?lock` + `X-WOPI-Override`), и как REST-пути (`/lock`).
* Для запуска редактора браузер открывает стандартный WOPI-URL Microsoft:
  `https://<oos>/wopiw.aspx?WOPISrc=<urlencoded>&AccessTokens=<token>|<proofkeyid>`
  (страница-обёртка `/launch/<token>` встраивает его в iframe; `wopi-client
  open --wopi-url` открывает напрямую). Ферма выполняет CheckFileInfo и
  перенаправляет в редактор Word/Excel/PowerPoint Web App; все обращения WAC
  к файлу идут напрямую на локальный WOPI-эндпоинт по WOPISrc.
* Локальный сервер слушает **только loopback**; доступ ферме OOS с другого
  хоста возможен только при явном включении `bind_all` (+ `public_host`) или
  через туннель, и обязателен секрет ProofKey (запросы проверяются по подписи
  X-MicrosoftOfficeSpacesFileHandleProof / Bearer JWT / токену сессии).
* HTTPS — по умолчанию (self-signed сертификат для `localhost` генерируется
  автоматически через `openssl`): Microsoft OOS 2019 требует TLS для
  WOPI-эндпоинтов хоста; для продакшена используйте сертификат внутренней PKI.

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
# привязать ферму OOS и секрет ProofKey (Get-OfficeWebAppsProofKey -Current)
wopi-client link https://oos.corp.example.com --secret 'ProofKeySecret'

# показать конфигурацию (~/.config/wopi-client/config.json)
wopi-client config --show
wopi-client config --set port=9944 default_mode=view
wopi-client config --add-root ~/Проекты
```

## Настройка Microsoft Office Online Server 2019

Ферма OOS настраивается PowerShell-модулем OfficeWebApps — см.
`scripts/setup-msoos.ps1` (и шпаргалку `scripts/setup-msoos.sh`). Ключевые
шаги на сервере OOS (PowerShell от администратора):

```powershell
Set-OfficeWebAppsFarm -OpenFromUrlEnabled:$true -EditingEnabled:$true `
                      -AllowOutboundJavaScript:$true -AllowAnonymous:$true
New-OfficeWebAppsHost -Domain "corp.example.com"   # Binding Redirecting
Set-OfficeWebAppsFarm -InternalURL "https://oos.corp.example.com" `
                      -ExternalURL "https://oos.corp.example.com" `
                      -CertificateName "<thumbprint>"
Get-OfficeWebAppsProofKey -Current                 # секрет для --secret
Restart-Service WACSM -Force
```

Важно про сетевую топологию: ферма OOS должна иметь доступ к WOPI-серверу
клиента. Возможные схемы:

1. **Одна LAN / DNS-домен фермы** — `wopi-client link https://oos… --secret …
   --public-host client1.corp.example.com --bind-all` (прослушивание 0.0.0.0
   допускается только с секретом; дополнительно ограничьте порт файрволом:
   `ufw allow from <oos-subnet> to any port <port>`); имя клиента должно
   резолвиться фермой, а сертификат клиента — приниматься ею (внутренняя PKI).
2. **Binding Redirecting** — если WOPI-хост доступен только браузеру
   (`https://localhost:PORT`), включённый на ферме Binding Redirect позволяет
   WAC проксировать запросы через браузер пользователя; wopi-client отдаёт
   корректный discovery XML (`/hosting/discovery`) и поддерживает
   заголовок `X-WOPI-RedirectedRequest`.
3. **Туннель на сам OOS-сервер** — `ssh -R 9944:localhost:9944 oos-host`
   (или эквивалент вроде Plink/rport для Windows-фермы), в конфиге клиента
   `public_host=localhost`, `port=9944`.
4. **Доверенный TLS** — добавьте CA вашего OOS в доверие системы
   (`/usr/local/share/ca-certificates/… && update-ca-certificates`), иначе
   один раз примите self-signed сертификат OOS в браузере. Проверка
   связности: `wopi-client check` (загружает `/hosting/discovery`).

## Использование

```bash
wopi-client ~/Documents/report.docx        # открыть документ
wopi-client open ~/Tables/book.xlsx --mode view
wopi-client status                         # состояние и конфиг
python3 test/test_wopi.py                  # интеграционные тесты протокола
```

Двойной клик по docx/xlsx/pptx в файловом менеджере (Nautilus, Dolphin,
Nemo, Thunar) после установки пакета открывает документ в браузере через
веб-редакторы Microsoft Office Online Server 2019; сохранение (Ctrl+S /
закрытие вкладки) пишет изменения обратно в файл на диске через `PutFile`.

## Безопасность

* Доступ к локальному WOPI-серверу — только с loopback (или с проверкой
  подписи ProofKey/токена каждого запроса при `bind_all`).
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
scripts/setup-msoos.ps1       — настройка фермы MS OOS 2019 (PowerShell)
scripts/setup-msoos.sh        — шпаргалка по настройке OOS + клиента
test/test_wopi.py             — интеграционные тесты WOPI-протокола
build-deb.sh                  — сборка .deb
```
