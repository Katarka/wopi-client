#!/usr/bin/env python3
"""Интеграционный тест: эмулирует WOPI-клиент (ферма Microsoft Office
Online Server 2019 / WAC), который работает с локальным wopi-сервером.

Запуск:  python3 test/test_wopi.py   (или pytest test/)
"""
import json
import shutil
import socket
import ssl
import sys
import tempfile
import threading
import unittest
import urllib.request
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

import wopi_client.app as app  # noqa: E402


class NoVerifyHandler(urllib.request.HTTPSHandler):
    def __init__(self):
        ctx = ssl.create_default_context()
        ctx.check_hostname = False
        ctx.verify_mode = ssl.CERT_NONE
        super().__init__(context=ctx)


class WopiProtocolTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmpdir = Path(tempfile.mkdtemp(prefix="wopitest-"))
        cls.doc = cls.tmpdir / "document.docx"
        cls.doc.write_bytes(b"PK\x03\x04 original docx bytes")

        cfg = app.Config(
            oos_url="https://oos.test.local",
            secret="",
            use_https=True,
            port=0,
            allowed_roots=[str(cls.tmpdir)],
            default_mode="edit",
        )
        httpd, base_url = app.make_server(cfg)
        cls.httpd = httpd
        cls.base = base_url
        threading.Thread(target=httpd.serve_forever, daemon=True).start()

        app._DISCOVERY_CACHE.clear()  # не ходить на вымышленный oos.test.local
        tok = app.STORE.create(cls.doc, "edit")
        cls.token = tok.token
        cls.opener = urllib.request.build_opener(NoVerifyHandler())

    @classmethod
    def tearDownClass(cls):
        cls.httpd.shutdown()
        cls.httpd.server_close()
        shutil.rmtree(cls.tmpdir, ignore_errors=True)

    # -- helpers ----------------------------------------------------------
    def req(self, path, method="GET", data=None, headers=None):
        r = urllib.request.Request(self.base + path, data=data, method=method,
                                   headers=headers or {})
        try:
            with self.opener.open(r, timeout=10) as resp:
                return resp.status, dict(resp.headers), resp.read()
        except urllib.error.HTTPError as e:
            return e.code, dict(e.headers), e.read()

    def wopi(self, sub="", **kw):
        return self.req(f"/wopi/files/{self.token}{sub}", **kw)

    # -- tests --------------------------------------------------------------
    def test_01_check_file_info(self):
        status, _, body = self.wopi()
        self.assertEqual(status, 200)
        info = json.loads(body)
        self.assertEqual(info["BaseFileName"], "document.docx")
        self.assertFalse(info["ReadOnly"])
        self.assertTrue(info["SupportsUpdate"])
        self.assertTrue(info["UserCanWrite"])
        self.assertTrue(info["SupportsLocks"])
        self.assertEqual(info["Size"], len(b"PK\x03\x04 original docx bytes"))

    def test_02_get_file(self):
        status, hdrs, body = self.wopi("/contents")
        self.assertEqual(status, 200)
        self.assertEqual(body, b"PK\x03\x04 original docx bytes")
        self.assertEqual(
            hdrs["Content-Type"],
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )

    def test_03_lock_lifecycle(self):
        # Lock
        status, hdrs, _ = self.wopi("/lock", method="POST",
                                    headers={"X-WOPI-Lock": "lock-1"})
        self.assertEqual(status, 200)
        self.assertEqual(hdrs.get("X-WOPI-Lock"), "lock-1")
        # Конфликтный lock -> 409 с текущим локом
        status, hdrs, _ = self.wopi("/lock", method="POST",
                                    headers={"X-WOPI-Lock": "lock-2"})
        self.assertEqual(status, 409)
        self.assertEqual(hdrs.get("X-WOPI-Lock"), "lock-1")
        # Refresh
        status, _, _ = self.wopi("/refresh_lock", method="POST",
                                 headers={"X-WOPI-Lock": "lock-1"})
        self.assertEqual(status, 200)
        # Relock lock-1 -> lock-3
        status, hdrs, _ = self.wopi("/relock", method="POST",
                                    headers={"X-WOPI-OldLock": "lock-1",
                                             "X-WOPI-Lock": "lock-3"})
        self.assertEqual(status, 200)
        self.assertEqual(hdrs.get("X-WOPI-Lock"), "lock-3")
        # GetLock
        status, hdrs, _ = self.wopi("/get_lock", method="POST")
        self.assertEqual(status, 200)
        self.assertEqual(hdrs.get("X-WOPI-Lock"), "lock-3")
        # Unlock неверным — 409, верным — 200
        status, _, _ = self.wopi("/unlock", method="POST",
                                 headers={"X-WOPI-Lock": "bad"})
        self.assertEqual(status, 409)
        status, _, _ = self.wopi("/unlock", method="POST",
                                 headers={"X-WOPI-Lock": "lock-3"})
        self.assertEqual(status, 200)

    def test_04_put_file_updates_disk_and_version(self):
        _, _, before = self.wopi()
        version_before = json.loads(before)["Version"]

        new_bytes = b"PK\x03\x04 EDITED docx content!!"
        status, _, body = self.wopi("/contents", method="PUT", data=new_bytes,
                                    headers={"X-WOPI-Lock": "lk"})
        self.assertEqual(status, 200)
        self.assertEqual(json.loads(body)["Version"],
                         __import__("hashlib").sha1(new_bytes).hexdigest())
        self.assertEqual(self.doc.read_bytes(), new_bytes)

        _, _, after = self.wopi()
        self.assertNotEqual(json.loads(after)["Version"], version_before)

        # Put с чужим локом после установки нового -> 409
        self.wopi("/lock", method="POST", headers={"X-WOPI-Lock": "mine"})
        status, hdrs, _ = self.wopi("/contents", method="PUT", data=b"x",
                                    headers={"X-WOPI-Lock": "other"})
        self.assertEqual(status, 409)
        self.assertEqual(hdrs.get("X-WOPI-Lock"), "mine")
        self.wopi("/unlock", method="POST", headers={"X-WOPI-Lock": "mine"})

    def test_05_launch_page_ms_wopi_url(self):
        """Страница запуска содержит стандартный WOPI-URL Microsoft OOS."""
        status, _, body = self.req(f"/launch/{self.token}")
        self.assertEqual(status, 200)
        html = body.decode()
        # wopiw.aspx + WOPISrc + AccessTokens=<token>|<proofkeyid>
        self.assertIn("/wopiw.aspx", html)
        self.assertIn("WOPISrc=", html)
        self.assertIn("AccessTokens=", html)
        self.assertIn(f"%2Fwopi%2Ffiles%2F{self.token}", html)
        self.assertIn(self.token, html)

    def test_06_invalid_token(self):
        status, _, _ = self.req("/wopi/files/deadbeef")
        self.assertEqual(status, 404)

    def test_07_loopback_only(self):
        # Проверяем сам механизм фильтрации (не-loopback адрес отклоняется)
        class Fake:
            client_address = ("10.0.0.5", 1234)
            def send_error(self, code, msg):
                raise AssertionError(f"send_error({code}, {msg})") if False else None
        # Простая проверка функции без реального соединения
        from wopi_client.app import check_loopback
        class H:
            client_address = ("10.0.0.5", 1)
            def send_error(self, *a): self.rejected = a
        h = H()
        self.assertFalse(check_loopback(h))
        self.assertEqual(h.rejected[0], 403)

    def test_08_jwt_sign_verify(self):
        payload = {"document": {"key": "abc"}, "exp": __import__("time").time() + 60}
        t = app.jwt_sign(payload, "secret-key")
        self.assertEqual(app.jwt_verify(t, "secret-key")["document"]["key"], "abc")
        self.assertIsNone(app.jwt_verify(t, "wrong-key"))

    def test_09_secret_enforced(self):
        cfg = app.Config(secret="topsecret")
        app.WopiHandler.cfg = cfg
        try:
            status, _, body = self.wopi()
            self.assertEqual(status, 401)
        finally:
            app.WopiHandler.cfg = self.httpd.__dict__.get("_orig_cfg", cfg)

    def test_10_path_policy(self):
        outside = Path("/etc/hostname")
        rc = app.open_document(str(outside))
        self.assertEqual(rc, 2)

    def test_11_discovery_manifest(self):
        """WOPI discovery (JSON-алиас): манифест приложений хоста."""
        status, _, body = self.req("/wopi/discovery")
        self.assertEqual(status, 200)
        doc = json.loads(body)
        apps = doc["apps"]
        self.assertIn("Word.docx", apps)
        self.assertIn("Excel.xlsx", apps)
        self.assertIn("PowerPoint.pptx", apps)
        self.assertEqual(apps["Word.docx"]["type"], "view")
        self.assertEqual(apps["Word.docx.edit"]["type"], "edit")
        self.assertIn("/launch/{token}", apps["Word.docx"]["urlsrc"])
        self.assertEqual(doc["properties"]["AppName"], "wopi-client")

    def test_13_discovery_xml_ms_ofd(self):
        """GET /hosting/discovery — discovery XML в формате MS-OFD (OOS 2019)."""
        status, hdrs, body = self.req("/hosting/discovery")
        self.assertEqual(status, 200)
        xml = body.decode()
        self.assertIn("application/xml", hdrs.get("Content-Type", ""))
        self.assertIn("<wopi-discovery>", xml)
        self.assertIn('<app name="Word">', xml)
        self.assertIn('<app name="Excel">', xml)
        self.assertIn('<app name="PowerPoint">', xml)
        self.assertIn('name="edit" ext="docx"', xml)
        self.assertIn("urlsrc=", xml)

    def test_14_lock_query_style_action(self):
        """Канонический MS-WOPI стиль: POST /wopi/files/<id>?lock."""
        base = f"/wopi/files/{self.token}"
        st, _, _ = self.req(base + "?access_token=" + self.token + "&lock",
                            method="POST",
                            headers={"X-WOPI-Override": "LOCK",
                                     "X-WOPI-Lock": "qlock1"})
        self.assertEqual(st, 200)
        st, _, _ = self.req(base + "/contents?access_token=" + self.token)
        self.assertEqual(st, 200)
        st, _, _ = self.req(base + "?access_token=" + self.token + "&unlock",
                            method="POST",
                            headers={"X-WOPI-Override": "UNLOCK",
                                     "X-WOPI-Lock": "qlock1"})
        self.assertEqual(st, 200)

    def test_12_launch_mode_override(self):
        """/launch/<token>?mode=view переключает режим (из URL шаблонов discovery)."""
        tok = app.STORE.get(self.token)
        old = tok.mode
        try:
            status, _, body = self.req(f"/launch/{self.token}?mode=view")
            self.assertEqual(status, 200)
            self.assertEqual(tok.mode, "view")
        finally:
            tok.mode = old


if __name__ == "__main__":
    unittest.main(verbosity=2)
