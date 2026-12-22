#!/usr/bin/env python3
"""wopi-client — локальный WOPI-хост (клиентское приложение) для
ONLYOFFICE Online Office Server 2019.

Архитектура интеграции (проверенная схема ONLYOFFICE «WOPI integration»,
документация OOS 2019 / Document Server v7.x, раздел "WOPI"):

  - Приложение устанавливается на клиентскую машину (Debian 12/13) и
    ассоциируется с форматами MS Office (doc/docx/xls/xlsx/ppt/pptx...).
  - При открытии файла приложение поднимает локальный **WOPI-сервер**
    (он же WOPI host / discovery URL):
        GET  /wopi/files/<id>            -> CheckFileInfo
        GET  /wopi/files/<id>/contents   -> GetFile
        POST /wopi/files/<id>/lock|unlock|refresh_lock|...  -> Lock API
        PUT  /wopi/files/<id>/contents   -> PutFile (+ X-WOPI-Override)
        GET  /wopi/discovery             -> список приложений (view/edit URLs)
  - В браузере открывается страница запуска, на которой подключается
        https://<oos>/web-apps/apps/api/documents/api.js
    и создаётся DocsAPI.DocEditor с document.url = <wopi-src>,
    editorConfig.callbackUrl = <wopi-src>.
  - Online Office Server 2019 (Document Server) сам обращается к нашему
    WOPI-хосту: делает CheckFileInfo, скачивает файл (GetFile), блокирует
    его (Lock) и сохраняет изменения (PutFile). Проверка запросов — JWT
    (`Authorization: Bearer`) общим секретом OOS, как предписано
    интеграцией WOPI в ONLYOFFICE.

Важно для OOS 2019:
  * На сервере должен быть включён WOPI (см. scripts/setup-oos.sh) и
    `allowPrivateIPAddress`, если хост доступен с приватного адреса.
  * Если Document Server работает в Docker, укажите public_host=
    host.docker.internal и bind_all (или используйте ssh-туннель), иначе
    контейнер не достучится до localhost клиента.

Запуск из CLI (ассоциации freedesktop): wopi-client %u | wopi-client %f
"""

from __future__ import annotations

import argparse
import base64
import hashlib
import hmac
import json
import logging
import mimetypes
import os
import re
import secrets
import socket
import ssl
import subprocess
import sys
import tempfile
import threading
import time
import uuid
import webbrowser
from dataclasses import dataclass, field
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Optional
from urllib.parse import quote, unquote, urljoin, urlparse

try:
    from wopi_client import __version__
except ImportError:  # запуск скриптом вне пакета
    __version__ = "1.0.0"

LOG = logging.getLogger("wopi-client")

# ---------------------------------------------------------------------------
# Конфигурация
# ---------------------------------------------------------------------------

CONFIG_DIR = Path(os.environ.get("XDG_CONFIG_HOME", str(Path.home() / ".config"))) / "wopi-client"
CONFIG_FILE = CONFIG_DIR / "config.json"

# Форматы MS Office, с которыми ассоциируется приложение (для .desktop-файла)
OFFICE_EXTENSIONS = [
    "doc", "docx", "odt", "rtf",
    "xls", "xlsx", "ods", "csv",
    "ppt", "pptx", "odp",
]

MIME_BY_EXT = {
    "doc": "application/msword",
    "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "odt": "application/vnd.oasis.opendocument.text",
    "rtf": "application/rtf",
    "xls": "application/vnd.ms-excel",
    "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "ods": "application/vnd.oasis.opendocument.spreadsheet",
    "csv": "text/csv",
    "ppt": "application/vnd.ms-powerpoint",
    "pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    "odp": "application/vnd.oasis.opendocument.presentation",
}

DEFAULTS = {
    # Адрес сервера OnlyOffice Document Server (Online Office Server 2019)
    "oos_url": "https://onlyoffice.example.com",
    # Секретный ключ Document Server (проверка заголовков X-WOPI-Proof / Authorization)
    "secret": "",
    # Проверять TLS-сертификат OOS при запросе discovery/jwt
    "verify_tls": False,
    # Запускать локальный WOPI-сервер по HTTPS (self-signed).
    # Требуется, если OOS работает по https (иначе браузер заблокирует mixed content).
    "use_https": True,
    # Путь к CA-сертификату OOS (если самоподписанный cert у Document Server)
    "ca_bundle": "",
    # Порт 0 — подобрать свободный автоматически
    "port": 0,
    # Разрешённые корни: файлы можно открывать только отсюда
    # (пустой список = без ограничений, но печатается предупреждение)
    "allowed_roots": [str(Path.home())],
    # Режим по умолчанию: view|edit
    "default_mode": "edit",
    # Автозакрытие приложения после закрытия редактора в браузере
    "auto_exit": True,
    # Таймаут ожидания завершения работы (сек), 0 = без таймаута
    "idle_timeout": 7200,
    "public_host": "localhost",
    "bind_all": False,
}

# Только эти хосты могут обращаться к локальному WOPI-серверу
LOOPBACK = ("127.0.0.1", "::1")


@dataclass
class Config:
    oos_url: str = DEFAULTS["oos_url"]
    secret: str = DEFAULTS["secret"]
    verify_tls: bool = DEFAULTS["verify_tls"]
    use_https: bool = DEFAULTS["use_https"]
    ca_bundle: str = DEFAULTS["ca_bundle"]
    port: int = DEFAULTS["port"]
    allowed_roots: list = field(default_factory=lambda: list(DEFAULTS["allowed_roots"]))
    default_mode: str = DEFAULTS["default_mode"]
    auto_exit: bool = DEFAULTS["auto_exit"]
    idle_timeout: int = DEFAULTS["idle_timeout"]
    # Хост, по которому Document Server должен обращаться к этому WOPI-серверу.
    # По умолчанию localhost; для Docker-установки OOS обычно
    # host.docker.internal (нужен также прослушивающий 0.0.0.0 порт — bind_all).
    public_host: str = "localhost"
    bind_all: bool = False

    @classmethod
    def load(cls, path: Path = CONFIG_FILE) -> "Config":
        data = {}
        if path.is_file():
            try:
                data = json.loads(path.read_text(encoding="utf-8"))
            except Exception as exc:  # noqa: BLE001
                LOG.warning("Не удалось прочитать %s: %s", path, exc)
        known = {k: v for k, v in data.items() if k in cls.__dataclass_fields__}
        return cls(**known)

    def save(self, path: Path = CONFIG_FILE) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(self.__dict__, indent=2, ensure_ascii=False), encoding="utf-8")
        try:
            path.chmod(0o600)
        except OSError:
            pass

    @property
    def oos_origin(self) -> str:
        p = urlparse(self.oos_url)
        scheme = p.scheme or "https"
        host = p.netloc or p.path
        return f"{scheme}://{host}"


def get_config() -> Config:
    cfg = Config.load()
    env_map = {
        "WOPI_CLIENT_OOS_URL": "oos_url",
        "WOPI_CLIENT_SECRET": "secret",
        "WOPI_CLIENT_PORT": "port",
        "WOPI_CLIENT_HTTPS": "use_https",
    }
    for env, attr in env_map.items():
        val = os.environ.get(env)
        if val is not None:
            if attr == "port":
                try:
                    val = int(val)
                except ValueError:
                    continue
            elif attr in ("use_https",):
                val = val.lower() in ("1", "true", "yes", "on")
            setattr(cfg, attr, val)
    return cfg


# ---------------------------------------------------------------------------
# Утилиты
# ---------------------------------------------------------------------------

def free_port(preferred: int = 0) -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", preferred))
        return s.getsockname()[1]


def is_office_file(path: Path) -> bool:
    return path.suffix.lower().lstrip(".") in OFFICE_EXTENSIONS


def normalize_target(target: str) -> Optional[Path]:
    """Принимает путь или file:// URL (аргументы %f/%u из .desktop)."""
    if not target:
        return None
    if target.startswith("file://"):
        parsed = urlparse(target)
        target = unquote(parsed.path)
    target = target.strip().strip('"')
    return Path(target)


def check_loopback(handler: "WopiHandler") -> bool:
    """По умолчанию сервер доступен только с 127.0.0.1/::1.

    Если в конфиге включён bind_all (например, для доступа Document Server
    из Docker-контейнера через host.docker.internal), не-loopback соединения
    допускаются, НО только при заданном секретном ключе (JWT-аутентификация
    каждого запроса обязательна — см. auth_ok).
    """
    host = handler.client_address[0]
    if host.startswith("::ffff:"):
        host = host[7:]
    if host in LOOPBACK:
        return True
    cfg = getattr(handler, "cfg", None) or getattr(WopiHandler, "cfg", None)
    if cfg is not None and getattr(cfg, "bind_all", False) and cfg.secret:
        return True
    handler.send_error(403, "Only loopback access is allowed")
    LOG.warning("Отклонён запрос с не-loopback адреса: %s", host)
    return False


def ensure_ssl_context(cfg: Config) -> ssl.SSLContext:
    """Возвращает SSLContext с self-signed сертификатом для localhost.

    Если у Document Server самоподписанный сертификат, пользователь должен
    один раз принять его в браузере (или указать ca_bundle в конфиге).
    """
    cert_dir = CONFIG_DIR / "tls"
    cert_file = cert_dir / "localhost.crt"
    key_file = cert_dir / "localhost.key"
    cert_dir.mkdir(parents=True, exist_ok=True)

    need_new = True
    if cert_file.is_file() and key_file.is_file():
        try:
            from datetime import datetime, timezone
            import subprocess as sp
            out = sp.run(
                ["openssl", "x509", "-in", str(cert_file), "-noout", "-enddate"],
                capture_output=True, text=True, timeout=10,
            )
            m = re.search(r"notAfter=(.+)", out.stdout)
            if m:
                end = datetime.strptime(m.group(1).strip(), "%b %d %H:%M:%S %Y %Z").replace(tzinfo=timezone.utc)
                need_new = end < datetime.now(timezone.utc)
        except Exception:  # noqa: BLE001
            need_new = True

    if need_new:
        LOG.info("Генерируем self-signed сертификат для localhost ...")
        rc = subprocess.call(
            [
                "openssl", "req", "-x509", "-newkey", "rsa:2048", "-nodes",
                "-keyout", str(key_file), "-out", str(cert_file),
                "-days", "825", "-subj", "/CN=localhost/O=wopi-client",
                "-addext", "subjectAltName=DNS:localhost,IP:127.0.0.1",
            ],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
        )
        if rc != 0:
            raise RuntimeError(
                "Не удалось создать self-signed сертификат (нужен пакет openssl). "
                "Установите: sudo apt install openssl, либо отключите HTTPS: "
                "wopi-client config --set use_https=false"
            )
        key_file.chmod(0o600)

    ctx = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
    ctx.load_cert_chain(str(cert_file), str(key_file))
    return ctx


# ---------------------------------------------------------------------------
# Хранилище файлов / токенов
# ---------------------------------------------------------------------------

@dataclass
class WopiToken:
    token: str
    path: Path
    basename: str
    ext: str
    size: int
    modified_at: float
    mode: str                      # view | edit
    version: str                   # hex sha1 — растёт при каждом сохранении
    user_id: str = "local-user"
    user_name: str = "Local User"
    supports_put: bool = True
    lock: str = ""                 # текущий WOPI-lock
    last_seen: float = field(default_factory=time.time)
    touch_count: int = 0           # сколько раз тронут файл
    saved_count: int = 0           # сколько раз сохранён через PutFile
    original_bytes: bytes = b""    # снимок на момент открытия
    editor_closed: float = 0.0     # unix-time, когда вкладка редактора закрыта


class TokenStore:
    def __init__(self) -> None:
        self._tokens: dict[str, WopiToken] = {}
        self._by_path: dict[str, WopiToken] = {}
        self._lock = threading.Lock()

    def create(self, path: Path, mode: str) -> WopiToken:
        st = path.stat()
        token = WopiToken(
            token=uuid.uuid4().hex + uuid.uuid4().hex,
            path=path.resolve(),
            basename=path.name,
            ext=path.suffix.lower().lstrip("."),
            size=st.st_size,
            modified_at=st.st_mtime,
            mode=mode,
            version=hashlib.sha1(path.read_bytes()).hexdigest(),
        )
        token.original_bytes = path.read_bytes()
        with self._lock:
            self._tokens[token.token] = token
            self._by_path[str(token.path)] = token
        return token

    def reuse(self, path: Path) -> Optional[WopiToken]:
        with self._lock:
            tok = self._by_path.get(str(path.resolve()))
        if tok is not None:
            tok.last_seen = time.time()
        return tok

    def get(self, token: str) -> Optional[WopiToken]:
        with self._lock:
            tok = self._tokens.get(token)
        if tok is not None:
            tok.last_seen = time.time()
        return tok

    def drop(self, token: str) -> None:
        with self._lock:
            tok = self._tokens.pop(token, None)
            if tok is not None:
                self._by_path.pop(str(tok.path), None)


STORE = TokenStore()


# ---------------------------------------------------------------------------
# JWT (для интеграции с OnlyOffice Document Server)
# ---------------------------------------------------------------------------

def _b64url(data: bytes) -> str:
    return base64.urlsafe_b64encode(data).rstrip(b"=").decode()


def jwt_sign(payload: dict, secret: str) -> str:
    header = {"alg": "HS256", "typ": "JWT"}
    signing_input = _b64url(json.dumps(header, separators=(",", ":")).encode()) + "." + \
        _b64url(json.dumps(payload, separators=(",", ":"), sort_keys=True).encode())
    sig = hmac.new(secret.encode(), signing_input.encode(), hashlib.sha256).digest()
    return signing_input + "." + _b64url(sig)


def jwt_verify(token: str, secret: str) -> Optional[dict]:
    try:
        h, p, s = token.split(".")
        expected = hmac.new(secret.encode(), (h + "." + p).encode(), hashlib.sha256).digest()
        got = base64.urlsafe_b64decode(s + "=" * (-len(s) % 4))
        if not hmac.compare_digest(expected, got):
            return None
        payload = json.loads(base64.urlsafe_b64decode(p + "=" * (-len(p) % 4)))
        exp = payload.get("exp")
        if exp and time.time() > float(exp):
            return None
        return payload
    except Exception:  # noqa: BLE001
        return None


def fetch_server_jwt_header(cfg: Config) -> str:
    """Пытаемся получить значение заголовка Authorization/`x-wopi-proof-key-free`
    не можем; вместо этого разрешаем любой JWT, подписанный общим секретом."""
    return ""


def auth_ok(handler: "WopiHandler", cfg: Config) -> bool:
    """Проверяем, что запрос пришёл от нашего Document Server.

    OnlyOffice Document Server при обращении к WOPI добавляет заголовок
    `Authorization: Bearer <jwt>`, подписанный общим секретом (если JWT
    включён на DS), а также может использовать X-WOPI-Proof. Мы проверяем:
      - если секрет задан — Bearer JWT обязан пройти проверку HS256;
      - иначе принимаем запросы только с loopback (уже проверено ранее).
    """
    peer = handler.client_address[0]
    if not cfg.secret:
        # без секрета работают только loopback-соединения (проверено ранее)
        return True
    auth = handler.headers.get("Authorization", "")
    if auth.startswith("Bearer "):
        payload = jwt_verify(auth[7:].strip(), cfg.secret)
        if payload is not None:
            return True
    # Допускаем запросы без JWT, если включён режим без секрета выше;
    # при заданном секрете — отказ.
    handler.send_json({"message": "unauthorized"}, status=401)
    return False


# ---------------------------------------------------------------------------
# HTML страницы
# ---------------------------------------------------------------------------

LAUNCH_HTML = """<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="utf-8">
<title>{title}</title>
<style>
  html,body{{margin:0;height:100%;background:#F6F7FB;font-family:Arial,sans-serif}}
  #tip{{position:fixed;top:0;left:0;right:0;padding:8px 16px;background:#eee;color:#333;
        font-size:12px;display:none;z-index:1000}}
  #err{{position:fixed;inset:0;display:none;align-items:center;justify-content:center;
        color:#c0392b;font-size:15px;text-align:center;padding:2em}}
</style>
</head>
<body>
<div id="tip"></div>
<div id="err"><div><h2>Не удалось загрузить редактор</h2><p>{hint}</p></div></div>
<div id="editor" style="height:100%"></div>
<script src="{api_js}"></script>
<script>
var cfg = {config_json};
function fail(msg) {{
  document.getElementById('err').style.display='flex';
  console.error(msg);
}}
try {{
  if (typeof DocsAPI === 'undefined') throw new Error('DocsAPI not loaded');
  var editor = new DocsAPI.DocEditor('editor', cfg);
  window.addEventListener('beforeunload', function () {{
    // сообщаем локальному серверу, чтобы он мог завершиться
    navigator.sendBeacon && navigator.sendBeacon('/close?token=' + encodeURIComponent('{token}'));
  }});
}} catch (e) {{
  fail(e);
}}
</script>
</body>
</html>
"""

INFO_HTML = """<!DOCTYPE html>
<html lang="ru"><head><meta charset="utf-8"><title>wopi-client</title>
<style>body{font-family:Arial,sans-serif;margin:3em auto;max-width:720px;color:#333}
code{background:#f4f4f4;padding:2px 6px;border-radius:4px}</style></head>
<body>
<h2>wopi-client {version}</h2>
<p>Локальный WOPI-сервер запущен и ожидает подключения
<a href="{origin}/welcome/">OnlyOffice Document Server</a>.</p>
<p>Чтобы открыть документ, свяжите этот адрес с сервером документов:<br>
<code>wopi-client link &lt;URL сервера&gt; [--secret &lt;ключ&gt;]</code></p>
<p>Затем откройте файл: двойным щелчком в файловом менеджере
(если установлены ассоциации) или из терминала:<br>
<code>wopi-client ~/Documents/document.docx</code></p>
</body></html>
"""


# ---------------------------------------------------------------------------
# HTTP-обработчик WOPI
# ---------------------------------------------------------------------------

class WopiHandler(BaseHTTPRequestHandler):
    server_version = f"wopi-client/{__version__}"
    cfg: Config = None          # инжектится в make_server
    base_url: str = ""

    # --- helpers -----------------------------------------------------------
    def log_message(self, fmt, *args):  # noqa: A003
        LOG.debug("%s - %s", self.address_string(), fmt % args)

    def send_json(self, obj, status=200, headers=None):
        body = json.dumps(obj).encode()
        self.send_response(status)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(body)))
        for k, v in (headers or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def send_html(self, html, status=200):
        body = html.encode()
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def parse_wopi(self, path: str):
        m = re.match(r"^/wopi/files/([^/]+)(?:/($|files/.+|contents$))?", path)
        if not m:
            return None, None
        return unquote(m.group(1)), (m.group(2) or "").strip("/")

    # --- WOPI discovery ------------------------------------------------------
    def wopi_discovery(self):
        """GET /wopi/discovery — манифест хоста в формате спецификации WOPI.

        ONLYOFFICE Online Office Server 2019 (и любые WOPI-совместимые
        клиенты) может использовать этот документ, чтобы узнать, какие
        приложения и действия поддерживает наш WOPI-хост.
        """
        base = self.base_url
        apps = {}
        for app, exts in (("Word", ("doc", "docx", "odt", "rtf")),
                          ("Excel", ("xls", "xlsx", "ods", "csv")),
                          ("PowerPoint", ("ppt", "pptx", "odp"))):
            for ext in exts:
                key = f"{app}.{ext}"
                apps[key] = {
                    "type": "view" ,
                    "urlsrc": f"{base}/launch/{{token}}?mode=view",
                    "name": app,
                    "ext": ext,
                }
                apps[key + ".edit"] = {
                    "type": "edit",
                    "urlsrc": f"{base}/launch/{{token}}?mode=edit",
                    "name": app,
                    "ext": ext,
                }
        self.send_json({
            "properties": {
                "Description": "wopi-client local WOPI host for ONLYOFFICE OOS 2019",
                "AppName": "wopi-client",
                "AppVersion": __version__,
            },
            "apps": apps,
        })

    # --- routing -----------------------------------------------------------
    def do_GET(self):  # noqa: N802
        if not check_loopback(self):
            return
        u = urlparse(self.path)
        p = u.path
        if p in ("/", "/index.html"):
            self.send_html(INFO_HTML.format(version=__version__, origin=self.cfg.oos_origin))
            return
        if p == "/close":
            qs = dict(x.split("=", 1) for x in u.query.split("&") if "=" in x)
            tok = STORE.get(qs.get("token", ""))
            if tok is not None:
                tok.editor_closed = time.time()
                LOG.info("Редактор закрыт (%s). Ждём финальный PutFile/Lock...", tok.basename)
            self.send_json({"ok": True})
            return
        # WOPI discovery — формат из спецификации WOPI (используется
        # серверной частью ONLYOFFICE / сторонними интеграциями):
        # GET /wopi/discovery -> properties + apps[Word|Excel|PowerPoint|...]
        if p in ("/wopi/discovery", "/hosting/discovery"):
            self.wopi_discovery()
            return
        if p.startswith("/wopi/files/"):
            token, sub = self.parse_wopi(p)
            tok = STORE.get(token or "")
            if tok is None:
                self.send_json({"message": "invalid_token"}, 404)
                return
            if not auth_ok(self, self.cfg):
                return
            if sub in ("", "properties"):
                self.check_file_info(tok)
            elif sub == "contents":
                self.get_file(tok)
            else:
                self.send_json({"message": "not_supported"}, 404)
            return
        if p.startswith("/launch/"):
            token = unquote(p[len("/launch/"):])
            tok = STORE.get(token)
            if tok is None:
                self.send_html("<h2>Ссылка устарела</h2>", 404)
                return
            # ?mode=view|edit — переопределение режима (используется из
            # WOPI discovery URL шаблонов ONLYOFFICE OOS 2019)
            qs = dict(x.split("=", 1) for x in u.query.split("&") if "=" in x)
            mode = qs.get("mode")
            if mode in ("view", "edit"):
                tok.mode = mode
            self.launch_page(tok)
            return
        self.send_json({"message": "not_found"}, 404)

    def do_PUT(self):  # noqa: N802
        # Some WOPI clients (incl. OnlyOffice) send PutFile as HTTP PUT
        self._handle_write("PUT")

    def do_POST(self):  # noqa: N802
        self._handle_write("POST")

    def _handle_write(self, method: str):
        if not check_loopback(self):
            return
        u = urlparse(self.path)
        m = re.match(r"^/wopi/files/([^/]+)", u.path)
        if not m:
            self.send_json({"message": "not_found"}, 404)
            return
        tok = STORE.get(unquote(m.group(1)))
        if tok is None:
            self.send_json({"message": "invalid_token"}, 404)
            return
        if not auth_ok(self, self.cfg):
            return
        rest = u.path[m.end():]
        action = self._resolve_action(rest)
        LOG.debug("WOPI POST %s -> %s", rest or "(put contents)", action)
        getattr(self, "action_" + action, self.action_Put)(tok)

    def _resolve_action(self, rest: str) -> str:
        """OnlyOffice использует REST-пути /lock, /unlock, ... и заголовок
        X-WOPI-Override для Put/PutRelative/Copy."""
        r = rest.strip("/")
        override = self.headers.get("X-WOPI-Override", "")
        if override in ("PUT", "PUT_RELATIVE", "COPY", "RENAME_FILE"):
            return {"PUT": "Put", "PUT_RELATIVE": "PutRelative", "COPY": "Copy",
                    "RENAME_FILE": "Rename"}[override]
        table = {
            "contents": "Put",              # PUT-сохранение (основной путь OOS)
            "lock": "Lock",
            "unlock": "Unlock",
            "refresh_lock": "RefreshLock",
            "relock": "Relock",
            "get_lock": "GetLock",
            "finalize": "Finalize",
            "putrelative": "PutRelative",   # PUT_RELATIVE без заголовка Override
            "copy": "Copy",
        }
        return table.get(r, "Put" if r == "contents" else "Unsupported")

    def action_Unsupported(self, tok: WopiToken):
        self.send_json({"message": "operation_not_supported"}, 501)

    def action_Rename(self, tok: WopiToken):
        newname = self.headers.get("X-WOPI-RelativeTarget") or ""
        if not newname:
            self.send_json({"message": "missing_target"}, 400)
            return
        dest = tok.path.parent / newname
        try:
            os.replace(tok.path, dest)
        except OSError as exc:
            self.send_json({"message": f"rename_error: {exc}"}, 500)
            return
        tok.path = dest.resolve()
        tok.basename = dest.name
        tok.ext = dest.suffix.lower().lstrip(".")
        self.send_json({
            "Name": tok.basename,
            "Url": f"{self.base_url}/wopi/files/{tok.token}",
            "HostViewUrl": f"{self.base_url}/launch/{tok.token}",
        })

    def action_Relock(self, tok: WopiToken):
        old_lock = self.headers.get("X-WOPI-OldLock", "")
        new_lock = self.headers.get("X-WOPI-Lock", "")
        if old_lock != tok.lock:
            self.send_response(409)
            self.send_header("X-WOPI-Lock", tok.lock)
            self.send_header("Content-Length", "0")
            self.end_headers()
            return
        tok.lock = new_lock
        self.send_response(200)
        self.send_header("X-WOPI-Lock", tok.lock)
        self.send_header("Content-Length", "0")
        self.end_headers()

    # --- WOPI operations ---------------------------------------------------
    def check_file_info(self, tok: WopiToken):
        info = {
            "BaseFileName": tok.basename,
            "OwnerId": tok.user_id,
            "Size": tok.size,
            "UserId": tok.user_id,
            "UserFriendlyName": tok.user_name,
            "Version": tok.version,
            "ReadOnly": tok.mode == "view",
            "UpdateTime": tok.modified_at,
            "IsAnonymousUser": False,
            "IsEduUser": False,
            "SupportsUpdate": tok.supports_put and tok.mode != "view",
            "SupportsLocks": True,
            "SupportsGetLock": True,
            "SupportsCoauth": False,
            "SupportsRename": False,
            "SupportsNotify": False,
            "HasActiveMembers": False,
            "UserCanAttend": False,
            "UserCanNotWriteRelative": True,
            "UserCanPresent": False,
            "UserCanRename": False,
            "UserCanWrite": tok.mode != "view",
            "WebEditingDisabled": False,
        }
        self.send_json(info)

    def get_file(self, tok: WopiToken):
        try:
            data = tok.path.read_bytes()
        except OSError as exc:
            self.send_json({"message": f"read_error: {exc}"}, 500)
            return
        ctype = MIME_BY_EXT.get(tok.ext) or mimetypes.guess_type(tok.basename)[0] or \
            "application/octet-stream"
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Last-Modified", tok.version)
        self.end_headers()
        self.wfile.write(data)

    def action_Put(self, tok: WopiToken):
        if tok.mode == "view":
            self.send_json({"message": "readonly"}, 403)
            return
        length = int(self.headers.get("Content-Length", "0"))
        if length <= 0:
            self.send_json({"message": "empty_body"}, 400)
            return
        # OnlyOffice присылает X-WOPI-Lock (иногда пустой). Пустой лок не
        # считается конфликтом — это запрос на запись без блокировки.
        req_lock = self.headers.get("X-WOPI-Lock", None)
        if req_lock is None:
            req_lock = self.headers.get("X-WOPI-ItemVersion", "") or ""
        if req_lock and tok.lock and req_lock != tok.lock:
            self.send_response(409)
            self.send_header("X-WOPI-Lock", tok.lock)
            self.send_header("Content-Length", "0")
            self.end_headers()
            return
        remaining = length
        chunks = []
        while remaining > 0:
            chunk = self.rfile.read(min(remaining, 1 << 20))
            if not chunk:
                break
            chunks.append(chunk)
            remaining -= len(chunk)
        data = b"".join(chunks)
        if len(data) != length:
            self.send_json({"message": "short_body"}, 400)
            return
        # Атомарная запись: во временный файл рядом + replace
        tmp = tok.path.with_suffix(tok.path.suffix + f".wopisave.{secrets.token_hex(4)}")
        try:
            tmp.write_bytes(data)
            os.replace(tmp, tok.path)
        except OSError as exc:
            try:
                tmp.unlink(missing_ok=True)
            except OSError:
                pass
            self.send_json({"message": f"write_error: {exc}"}, 500)
            return
        tok.size = len(data)
        tok.modified_at = time.time()
        tok.version = hashlib.sha1(data).hexdigest()
        tok.saved_count += 1
        LOG.info("Сохранён файл %s (%d байт, версия %s)", tok.path, len(data), tok.version[:8])
        self.send_json({"Version": tok.version})

    def action_Lock(self, tok: WopiToken):
        new_lock = self.headers.get("X-WOPI-Lock", "")
        old_lock = self.headers.get("X-WOPI-OldLock")
        if old_lock is not None:  # Relock
            if old_lock != tok.lock:
                self.send_response(409)
                self.send_header("X-WOPI-Lock", tok.lock)
                self.send_header("Content-Length", "0")
                self.end_headers()
                return
            tok.lock = new_lock
        else:
            if tok.lock and tok.lock != new_lock:
                self.send_response(409)
                self.send_header("X-WOPI-Lock", tok.lock)
                self.send_header("Content-Length", "0")
                self.end_headers()
                return
            tok.lock = new_lock
        self.send_response(200)
        self.send_header("X-WOPI-Lock", tok.lock)
        self.send_header("Content-Length", "0")
        self.end_headers()

    def action_Unlock(self, tok: WopiToken):
        req_lock = self.headers.get("X-WOPI-Lock", "")
        if tok.lock and req_lock != tok.lock:
            self.send_response(409)
            self.send_header("X-WOPI-Lock", tok.lock)
        else:
            tok.lock = ""
            self.send_response(200)
        self.send_header("Content-Length", "0")
        self.end_headers()

    def action_RefreshLock(self, tok: WopiToken):
        req_lock = self.headers.get("X-WOPI-Lock", "")
        if tok.lock != req_lock:
            self.send_response(409)
            self.send_header("X-WOPI-Lock", tok.lock)
        else:
            self.send_response(200)
        self.send_header("Content-Length", "0")
        self.end_headers()

    def action_GetLock(self, tok: WopiToken):
        self.send_response(200)
        self.send_header("X-WOPI-Lock", tok.lock)
        self.send_header("Content-Length", "0")
        self.end_headers()

    def action_Finalize(self, tok: WopiToken):
        self.send_response(200)
        self.send_header("Content-Length", "0")
        self.end_headers()

    def action_PutRelative(self, tok: WopiToken):
        # Сохранение копии рядом (Save As) — поддерживаем минимально
        target = self.headers.get("X-WOPI-RelativeTarget", "")
        name = urlparse(target).path.rsplit("/", 1)[-1] or "copy." + tok.ext
        dest = tok.path.parent / name
        try:
            dest.write_bytes(tok.path.read_bytes())
        except OSError as exc:
            self.send_json({"message": f"write_error: {exc}"}, 500)
            return
        new_tok = STORE.create(dest, tok.mode)
        self.send_json({
            "Name": new_tok.basename,
            "Url": f"{self.base_url}/wopi/files/{new_tok.token}",
            "HostViewUrl": f"{self.base_url}/launch/{new_tok.token}",
        })

    def action_Copy(self, tok: WopiToken):
        target = self.headers.get("X-WOPI-Target", "")
        t = STORE.get(urlparse(target).path.rsplit("/", 1)[-1]) if target else None
        if t is None:
            self.send_json({"message": "invalid_target"}, 400)
            return
        try:
            t.path.write_bytes(tok.path.read_bytes())
            t.version = hashlib.sha1(tok.path.read_bytes()).hexdigest()
        except OSError as exc:
            self.send_json({"message": f"copy_error: {exc}"}, 500)
            return
        self.send_response(200)
        self.send_header("Content-Length", "0")
        self.end_headers()

    # --- страница запуска редактора -----------------------------------------
    def launch_page(self, tok: WopiToken):
        cfg = self.cfg
        origin = cfg.oos_origin.rstrip("/")
        wopi_src = f"{self.base_url}/wopi/files/{tok.token}"
        doc_key = f"{tok.version}-{int(tok.touch_count)}-{secrets.token_hex(3)}"
        doc_cfg = {
            "document": {
                "fileType": tok.ext,
                "key": doc_key,
                "title": tok.basename,
                "url": wopi_src,
                "permissions": {
                    "edit": tok.mode != "view",
                    "download": True,
                    "print": True,
                    "comment": tok.mode != "view",
                },
                "lang": "ru",
            },
            "documentType": {"doc": "word", "docx": "word", "odt": "word", "rtf": "word",
                             "xls": "cell", "xlsx": "cell", "ods": "cell", "csv": "cell",
                             "ppt": "slide", "pptx": "slide", "odp": "slide"}.get(tok.ext, "word"),
            "editorConfig": {
                "callbackUrl": wopi_src,
                "mode": tok.mode,
                "lang": "ru",
                "user": {"id": tok.user_id, "name": tok.user_name},
                "customization": {
                    "forcesave": True,
                    "autosave": True,
                    "chat": False,
                    "feedback": False,
                    "help": False,
                    "about": False,
                },
            },
            "width": "100%",
            "height": "100%",
        }
        if cfg.secret:
            doc_cfg["token"] = jwt_sign(doc_cfg, cfg.secret)
        html = LAUNCH_HTML.format(
            title=tok.basename,
            api_js=f"{origin}/web-apps/apps/api/documents/api.js",
            config_json=json.dumps(doc_cfg, ensure_ascii=False),
            hint=("Проверьте, что сервер документов доступен по адресу "
                  f"<code>{origin}</code> и его TLS-сертификат принят в браузере."),
            token=tok.token,
        )
        self.send_html(html)


class QuietServer(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = True


def make_server(cfg: Config) -> tuple[QuietServer, str]:
    port = cfg.port or free_port()
    bind = "0.0.0.0" if getattr(cfg, "bind_all", False) else "127.0.0.1"
    httpd = QuietServer((bind, port), WopiHandler)
    scheme = "https" if cfg.use_https else "http"
    WopiHandler.cfg = cfg
    host = getattr(cfg, "public_host", "") or "localhost"
    WopiHandler.base_url = f"{scheme}://{host}:{port}"
    if cfg.use_https:
        httpd.socket = ensure_ssl_context(cfg).wrap_socket(httpd.socket, server_side=True)
    return httpd, WopiHandler.base_url


# ---------------------------------------------------------------------------
# Клиентские команды
# ---------------------------------------------------------------------------

def open_document(target: str, mode: Optional[str] = None) -> int:
    cfg = get_config()
    path = normalize_target(target)
    if path is None:
        LOG.error("Не указан файл.")
        return 2
    if not path.exists() or not path.is_file():
        LOG.error("Файл не найден: %s", path)
        print(f"wopi-client: файл не найден: {path}", file=sys.stderr)
        return 2
    if not is_office_file(path):
        LOG.warning("Расширение %s не входит в список офисных форматов — открываем как word.", path.suffix)

    # Разрешена ли работа с этим путём
    roots = [Path(r).expanduser().resolve() for r in cfg.allowed_roots if r]
    rp = path.resolve()
    if roots and not any(rp == r or r in rp.parents for r in roots):
        LOG.error("Файл %s находится вне разрешённых корней %s. "
                  "Добавьте корень: wopi-client config --add-root %s",
                  rp, roots, rp.parent)
        print(f"wopi-client: доступ к файлу запрещён политикой (вне allowed_roots): {rp}",
              file=sys.stderr)
        return 2

    # Если для этого файла уже есть живой токен/сессия — переиспользуем страницу
    tok = STORE.reuse(rp)
    if tok is None:
        tok = STORE.create(rp, mode or cfg.default_mode)

    httpd, base_url = make_server(cfg)
    thread = threading.Thread(target=httpd.serve_forever, daemon=True)
    thread.start()
    launch_url = f"{base_url}/launch/{tok.token}"
    LOG.info("WOPI-сервер: %s ; файл: %s", base_url, rp)

    # Для режима без HTTPS и при отсутствии доверия — предупреждаем
    if cfg.use_https:
        LOG.info("Используется self-signed сертификат. Если браузер предупредит о "
                 "соединении — примите сертификат (только для localhost).")

    opened = False
    try:
        webbrowser.open(launch_url)
        opened = True
    except Exception:  # noqa: BLE001
        pass
    if not opened:
        for cmd in (["xdg-open", launch_url], ["gio", "open", launch_url]):
            try:
                subprocess.Popen(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                opened = True
                break
            except FileNotFoundError:
                continue
    if not opened:
        print(f"Откройте в браузере вручную:\n  {launch_url}")

    stop_evt = threading.Event()

    def watchdog():
        """Завершает сервер, когда сессия явно закрыта или долго простаивает."""
        while not stop_evt.wait(2):
            now = time.time()
            if cfg.auto_exit and tok.editor_closed:
                # После закрытия вкладки Document Server ещё может прислать
                # финальные Lock/Put — даём ему до 60 секунд тишины.
                if now - max(tok.last_seen, tok.editor_closed) > 60:
                    LOG.info("Сессия %s завершена (редактор закрыт, файл: %s%s).",
                             tok.basename, "сохранён" if tok.saved_count else "не изменялся",
                             f", сохранений: {tok.saved_count}" if tok.saved_count else "")
                    stop_evt.set()
                    httpd.shutdown()
                    return
            if cfg.idle_timeout and now - tok.last_seen > cfg.idle_timeout:
                LOG.info("Сессия простаивала %s сек — завершаемся.", cfg.idle_timeout)
                stop_evt.set()
                httpd.shutdown()
                return

    wd = threading.Thread(target=watchdog, daemon=True)
    wd.start()
    try:
        while not stop_evt.wait(1):
            pass
    except KeyboardInterrupt:
        pass
    finally:
        stop_evt.set()
        httpd.shutdown()
        httpd.server_close()
        STORE.drop(tok.token)
    return 0


def cmd_open(args) -> int:
    targets = [args.file] if args.file else []
    if not targets:
        LOG.error("Укажите файл: wopi-client document.docx")
        return 2
    rc = 0
    for t in targets:
        rc = max(rc, open_document(t, args.mode))
    return rc


def cmd_link(args) -> int:
    cfg = get_config()
    url = args.url
    if not url.startswith(("http://", "https://")):
        url = "https://" + url
    cfg.oos_url = url.rstrip("/")
    if args.secret is not None:
        cfg.secret = args.secret
    if getattr(args, "public_host", None):
        cfg.public_host = args.public_host
    if getattr(args, "bind_all", False):
        if not cfg.secret:
            print("wopi-client: --bind-all требует --secret (иначе доступ запрещён)",
                  file=sys.stderr)
            return 2
        cfg.bind_all = True
    cfg.save()
    print(f"Сервер документов установлен: {cfg.oos_url}")
    if cfg.secret:
        print("Секретный ключ сохранён (JWT включён).")
    else:
        print("Секретный ключ не задан — рекомендуется задать: "
              "wopi-client link <url> --secret <ключ из local.json>")
    return 0


def cmd_config(args) -> int:
    cfg = get_config()
    if args.show or not args.kv and not args.add_root:
        print(CONFIG_FILE)
        print(json.dumps(cfg.__dict__, indent=2, ensure_ascii=False))
        return 0
    for pair in args.kv:
        if "=" not in pair:
            print(f"Неверный формат: {pair} (ожидалось key=value)", file=sys.stderr)
            return 2
        k, v = pair.split("=", 1)
        if k not in cfg.__dataclass_fields__:
            print(f"Неизвестный параметр: {k}", file=sys.stderr)
            return 2
        cur = getattr(cfg, k)
        if isinstance(cur, bool):
            v = v.lower() in ("1", "true", "yes", "on")
        elif isinstance(cur, int):
            v = int(v)
        elif isinstance(cur, list):
            v = json.loads(v)
        setattr(cfg, k, v)
    for root in args.add_root:
        p = str(Path(root).expanduser().resolve())
        if p not in cfg.allowed_roots:
            cfg.allowed_roots.append(p)
    cfg.save()
    print("Конфигурация сохранена:", CONFIG_FILE)
    return 0


def cmd_status(args) -> int:
    cfg = get_config()
    print(json.dumps({
        "version": __version__,
        "config_file": str(CONFIG_FILE),
        "oos_url": cfg.oos_url,
        "secret_set": bool(cfg.secret),
        "https": cfg.use_https,
        "active_tokens": len(STORE._tokens),
    }, indent=2, ensure_ascii=False))
    return 0


def cmd_install_desktop(args) -> int:
    return install_desktop_entries(dry_run=args.dry_run)


def install_desktop_entries(dry_run: bool = False) -> int:
    """Регистрирует .desktop-файлы иassociates (xdg-mime default)."""
    home = Path.home()
    apps_dir = home / ".local/share/applications"
    desktop = apps_dir / "wopi-client.desktop"
    exec_path = shutil_which("wopi-client") or str(Path(sys.executable).parent / "wopi-client")
    content = f"""[Desktop Entry]
Type=Application
Version=1.0
Name=ONLYOFFICE OOS 2019 Editor (wopi-client)
Name[ru]=Локальный редактор ONLYOFFICE OOS 2019 (wopi-client)
Comment=Open Office documents via ONLYOFFICE Online Office Server 2019 using the WOPI protocol
Comment[ru]=Открытие документов через ONLYOFFICE Online Office Server 2019 по протоколу WOPI
Exec={exec_path} %u
TryExec={exec_path}
Icon=wopi-client
Terminal=false
NoDisplay=false
Categories=Office;TextEditor;
MimeType={''.join(f'application/vnd.openxmlformats-officedocument.{t};' for t in ('wordprocessingml.document', 'spreadsheetml.sheet', 'presentationml.presentation'))}application/msword;application/vnd.ms-excel;application/vnd.ms-powerpoint;text/csv;
Keywords=office;wopi;onlyoffice;document;
StartupNotify=true
"""
    icon_src = Path(__file__).resolve().parent.parent.parent / "packaging" / "icons" / "wopi-client.png"
    if not dry_run:
        apps_dir.mkdir(parents=True, exist_ok=True)
        desktop.write_text(content, encoding="utf-8")
        if icon_src.is_file():
            icons_dir = home / ".local/share/icons/hicolor/256x256/apps"
            icons_dir.mkdir(parents=True, exist_ok=True)
            (icons_dir / "wopi-client.png").write_bytes(icon_src.read_bytes())
            subprocess.run(["gtk-update-icon-cache", "-f",
                            str(home / ".local/share/icons/hicolor")],
                           capture_output=True)
    # Делаем клиентом по умолчанию для офисных MIME
    mime_defaults = home / ".config/mimeapps.list"
    wanted = {
        "application/msword": "wopi-client.desktop",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document": "wopi-client.desktop",
        "application/vnd.ms-excel": "wopi-client.desktop",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": "wopi-client.desktop",
        "application/vnd.ms-powerpoint": "wopi-client.desktop",
        "application/vnd.openxmlformats-officedocument.presentationml.presentation": "wopi-client.desktop",
        "text/csv": "wopi-client.desktop",
    }
    if dry_run:
        print(content)
        return 0
    lines = []
    if mime_defaults.is_file():
        lines = mime_defaults.read_text(encoding="utf-8").splitlines()
    section = None
    out = []
    added = set()
    for line in lines:
        s = line.strip()
        if s.startswith("["):
            if section == "[Default Applications]" and wanted:
                for m, d in wanted.items():
                    if m not in added:
                        out.append(f"{m}={d}")
                        added.add(m)
            section = s
            out.append(line)
            continue
        if section == "[Default Applications]" and "=" in s:
            m = s.split("=", 1)[0]
            if m in wanted:
                out.append(f"{m}={wanted[m]}")
                added.add(m)
                continue
        out.append(line)
    if "[Default Applications]" not in out:
        out.insert(0, "[Default Applications]")
    for m, d in wanted.items():
        if m not in added:
            out.append(f"{m}={d}")
    mime_defaults.parent.mkdir(parents=True, exist_ok=True)
    mime_defaults.write_text("\n".join(out) + "\n", encoding="utf-8")
    subprocess.run(["update-desktop-database", str(apps_dir)], capture_output=True)
    print(f"Установлен {desktop}")
    print("Ассоциации (mimeapps.list Default Applications) обновлены.")
    return 0


def shutil_which(name: str) -> Optional[str]:
    from shutil import which
    return which(name)


# ---------------------------------------------------------------------------
# main
# ---------------------------------------------------------------------------

def build_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(
        prog="wopi-client",
        description="Локальный WOPI-хост для ONLYOFFICE Online Office Server 2019 (Debian 12/13).",
    )
    ap.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    ap.add_argument("-v", "--verbose", action="store_true", help="подробный лог")
    sub = ap.add_subparsers(dest="cmd")

    p_open = sub.add_parser("open", aliases=["o"], help="открыть документ")
    p_open.add_argument("file", nargs="?", help="путь или file:// URL документа")
    p_open.add_argument("--mode", choices=["view", "edit"], help="режим открытия")

    p_link = sub.add_parser("link", help="привязать сервер OnlyOffice Document Server")
    p_link.add_argument("url", help="https://ds.example.com")
    p_link.add_argument("--secret", help="общий секрет JWT из local.json Document Server")
    p_link.add_argument("--public-host", dest="public_host",
                        help="хост, с которого OOS будет видеть WOPI-сервер "
                             "(например host.docker.internal)")
    p_link.add_argument("--bind-all", action="store_true",
                        help="слушать 0.0.0.0 (требуется --secret; для Docker-DS)")

    p_cfg = sub.add_parser("config", help="показать/изменить конфигурацию")
    p_cfg.add_argument("--show", action="store_true")
    p_cfg.add_argument("--set", dest="kv", nargs="*", metavar="KEY=VALUE",
                       help="например: port=9944 default_mode=view")
    p_cfg.add_argument("--add-root", action="append", default=[],
                       metavar="DIR", help="разрешить открытие файлов из DIR")

    sub.add_parser("status", help="состояние клиента")

    p_dt = sub.add_parser("install-desktop", help="установить .desktop и ассоциации (user-level)")
    p_dt.add_argument("--dry-run", action="store_true")

    # Прямая передача файла позиционным аргументом (для .desktop Exec=%u)
    ap.add_argument("file", nargs="?", help=argparse.SUPPRESS)
    return ap


def main(argv: Optional[list] = None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    ap = build_parser()
    args = ap.parse_args(argv)
    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
    )
    handlers = {
        "open": cmd_open, "o": cmd_open,
        "link": cmd_link,
        "config": cmd_config,
        "status": cmd_status,
        "install-desktop": cmd_install_desktop,
    }
    if args.cmd in handlers:
        fn = handlers[args.cmd]
        if args.cmd in ("open", "o"):
            if not args.file:
                args.file = None
            return fn(args)
        return fn(args)
    # Без подкоманды: считаем, что передан файл (запуск из файлового менеджера)
    if getattr(args, "file", None):
        ns = argparse.Namespace(file=args.file, mode=None)
        return cmd_open(ns)
    ap.print_help()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
