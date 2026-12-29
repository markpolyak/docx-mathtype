"""Проверка запущенного сервиса: вход, загрузка, ожидание, скачивание.

  python3 smoke.py АДРЕС документ.docx [результат.docx]     (пароль — в APP_PASSWORD)
  АДРЕС: https://сайт, http://адрес:порт или путь к сокету
"""
import http.client
import json
import os
import socket
import sys
import time
import uuid
import zipfile
from pathlib import Path


class Conn(http.client.HTTPConnection):
    def __init__(self, path):
        super().__init__("localhost", timeout=60)
        self.path = path

    def connect(self):
        self.sock = socket.socket(socket.AF_UNIX)
        self.sock.settimeout(self.timeout)
        self.sock.connect(self.path)


def connect(where):
    kind, _, host = where.rstrip("/").rpartition("://")
    return {"https": http.client.HTTPSConnection, "http": http.client.HTTPConnection, "": Conn}[kind](
        host, **({"timeout": 60} if kind else {}))


def main(where, src, out="smoke_mt.docx"):
    def call(method, url, body=None, **headers):
        c = connect(where)
        c.request(method, url, body, headers)
        r = c.getresponse()
        return r, r.read()

    form = "application/x-www-form-urlencoded"
    assert call("POST", "/jobs")[0].status == 401, "загрузка без пароля не запрещена"
    assert call("POST", "/login", "password=wrong", **{"Content-Type": form})[0].status == 403
    from urllib.parse import urlencode
    r, _ = call("POST", "/login", urlencode({"password": os.environ["APP_PASSWORD"]}), **{"Content-Type": form})
    assert r.status == 302, f"вход: {r.status}"
    cookie = {"Cookie": r.getheader("Set-Cookie").split(";")[0]}

    b = uuid.uuid4().hex
    body = (f'--{b}\r\nContent-Disposition: form-data; name="file"; filename="test.docx"\r\n\r\n').encode() \
        + Path(src).read_bytes() + f"\r\n--{b}--\r\n".encode()
    start = time.monotonic()
    r, data = call("POST", "/jobs", body, **{"Content-Type": f"multipart/form-data; boundary={b}"}, **cookie)
    assert r.status == 202, data.decode()
    jid = json.loads(data)["id"]
    while (s := json.loads(call("GET", f"/jobs/{jid}", **cookie)[1])).get("state") in ("queued", "running"):
        time.sleep(0.5)
    print(f"{time.monotonic() - start:.1f} с:", json.dumps(s, ensure_ascii=False))
    assert s["state"] == "done", s
    rep = s["report"]
    assert rep["total"] and rep["converted"] == rep["total"] and not rep["left"] and not rep["warnings"], rep
    r, data = call("POST", f"/jobs/{jid}/file", **cookie)
    assert r.status == 200
    Path(out).write_bytes(data)
    n = sum("oleObject" in x for x in zipfile.ZipFile(out).namelist())
    assert n >= rep["total"], f"объектов {n}"
    assert call("GET", f"/jobs/{jid}", **cookie)[0].status == 404, "файл не удалён после скачивания"
    print("всё в порядке:", out)


if __name__ == "__main__":
    main(*sys.argv[1:])
