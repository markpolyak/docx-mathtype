"""Тесты веб-сервиса: python -m pytest web  (LibreOffice и xelatex не нужны, кроме последнего)."""
import io
import json
import shutil
import sys
import time
import zipfile
from pathlib import Path

import pytest

sys.path[:0] = [str(Path(__file__).parent), str(Path(__file__).parents[1] / "src")]
import app as web  # noqa: E402
import job  # noqa: E402

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def docx(body="<w:p/>", head="", **extra):
    b = io.BytesIO()
    with zipfile.ZipFile(b, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument'
                   '.wordprocessingml.document.main+xml"/></Types>')
        z.writestr("_rels/.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
                   'officeDocument" Target="word/document.xml"/></Relationships>')
        z.writestr("word/document.xml", f'{head}<w:document xmlns:w="{W}" xmlns:m="{M}"><w:body>{body}</w:body></w:document>')
        for n, data in extra.items():
            z.writestr(n, data)
    return b.getvalue()


def make(tmp_path, **kw):
    return web.create_app("секрет", tmp_path, max_mb=1, **kw)


def enter(app):
    c = app.test_client()
    assert c.post("/login", data={"password": "секрет"}, base_url="https://localhost").status_code == 302
    return c


def call(c, method, url, **kw):
    return c.open(url, method=method, base_url="https://localhost", **kw)


def send(c, data, name="статья.docx"):
    return call(c, "POST", "/jobs", data={"file": (io.BytesIO(data), name)})


def wait(c, jid):
    for _ in range(600):
        s = call(c, "GET", f"/jobs/{jid}").json
        if s["state"] not in ("queued", "running"):
            return s
        time.sleep(0.1)
    raise AssertionError("не дождались")


def fake(tmp_path, monkeypatch, code):
    p = tmp_path / "fake_job.py"
    p.write_text("import sys, os, json, time, subprocess\nsrc, out, rep = sys.argv[1:]\n" + code, encoding="utf-8")
    monkeypatch.setattr(web, "JOB", p)


def test_needs_password(tmp_path):
    c = make(tmp_path, start=False).test_client()
    assert call(c, "GET", "/").status_code == 302
    assert send(c, docx()).status_code == 401
    assert call(c, "GET", "/jobs/x").status_code == 401
    assert call(c, "POST", "/jobs/x/file").status_code == 401
    with pytest.raises(SystemExit):
        web.create_app("", tmp_path)


def test_login_attempts_limited_per_address(tmp_path):
    c = make(tmp_path, start=False).test_client()

    def login(pw, ip):
        return c.post("/login", data={"password": pw}, headers={"X-Real-IP": ip}).status_code
    assert [login("нет", "1.1.1.1") for _ in range(web.LOGIN_TRIES)] == [403] * web.LOGIN_TRIES
    assert login("секрет", "1.1.1.1") == 429
    assert login("секрет", "2.2.2.2") == 302


def test_download_once_then_deleted(tmp_path, monkeypatch):
    fake(tmp_path, monkeypatch, "assert 'APP_PASSWORD' not in os.environ\nopen(out,'wb').write(open(src,'rb').read())\n"
         "json.dump({'total': 1}, open(rep, 'w'))")
    monkeypatch.setenv("APP_PASSWORD", "секрет")
    app = make(tmp_path)
    c = enter(app)
    jid = send(c, docx()).json["id"]
    s = wait(c, jid)
    assert s["state"] == "done" and s["name"] == "статья_mt.docx"
    r = call(c, "POST", f"/jobs/{jid}/file")
    assert r.data == docx() or zipfile.ZipFile(io.BytesIO(r.data)).testzip() is None
    assert "%D1%81%D1%82" in r.headers["Content-Disposition"]
    assert call(c, "POST", f"/jobs/{jid}/file").status_code == 404
    assert list(app.converter.root.iterdir()) == []


def test_timeout_kills_children(tmp_path, monkeypatch):
    mark = tmp_path / "alive"
    child = f"import time; time.sleep(3); open({str(mark)!r}, 'w')"
    fake(tmp_path, monkeypatch, f"subprocess.Popen([sys.executable, '-c', {child!r}])\ntime.sleep(60)")
    c = enter(make(tmp_path, timeout=1))
    s = wait(c, send(c, docx()).json["id"])
    assert s["state"] == "error" and "остановлена" in s["error"]
    time.sleep(3)
    assert not mark.exists()


def test_crash_is_reported_and_worker_survives(tmp_path, monkeypatch):
    fake(tmp_path, monkeypatch, "sys.exit(3)")
    c = enter(make(tmp_path))
    for _ in range(2):
        s = wait(c, send(c, docx()).json["id"])
        assert s["state"] == "error" and "Не удалось" in s["error"]


def test_queue_limit_and_position(tmp_path):
    c = enter(make(tmp_path, start=False, max_queue=2))
    ids = [send(c, docx()).json["id"] for _ in range(2)]
    assert [call(c, "GET", f"/jobs/{i}").json["ahead"] for i in ids] == [0, 1]
    assert send(c, docx()).status_code == 503


def test_expired_results_are_removed(tmp_path, monkeypatch):
    fake(tmp_path, monkeypatch, "open(out,'wb').close()\njson.dump({'total': 1}, open(rep, 'w'))")
    app = make(tmp_path, keep=0.3)
    c = enter(app)
    jid = send(c, docx()).json["id"]
    wait(c, jid)
    time.sleep(0.5)
    app.converter.expire()
    assert call(c, "GET", f"/jobs/{jid}").status_code == 404 and not list(app.converter.root.iterdir())


def test_rejects_wrong_files(tmp_path):
    c = enter(make(tmp_path, start=False))
    assert send(c, b"x", "a.doc").status_code == 400
    r = send(c, b"x" * (2 * 2**20))
    assert r.status_code == 413 and "МБ" in r.json["error"]


@pytest.mark.parametrize("data, text", [
    (b"not a zip", "повреждён"),
    (docx(head='<!DOCTYPE a [<!ENTITY x SYSTEM "file:///etc/passwd">]>'), "DTD"),
    (docx(**{"word/styles.xml": '<!DOCTYPE a []><a/>'.encode("utf-16")}), "DTD"),
    (docx(**{"word/media/big.bin": bytes(job.MAX_UNPACKED)}), "большой"),
])
def test_job_rejects(tmp_path, data, text):
    (tmp_path / "in.docx").write_bytes(data)
    job.main(str(tmp_path / "in.docx"), str(tmp_path / "out.docx"), str(tmp_path / "r.json"))
    assert text in json.loads((tmp_path / "r.json").read_text(encoding="utf-8"))["error"]


def test_document_without_formulas(tmp_path):
    (tmp_path / "in.docx").write_bytes(docx())
    job.main(str(tmp_path / "in.docx"), str(tmp_path / "out.docx"), str(tmp_path / "r.json"))
    assert json.loads((tmp_path / "r.json").read_text(encoding="utf-8"))["total"] == 0


@pytest.mark.skipif(not all(shutil.which(t) for t in ("pandoc", "xelatex", "pdftoppm")), reason="нет программ")
def test_real_conversion(tmp_path, monkeypatch):
    monkeypatch.setenv("PYTHONPATH", str(Path(__file__).parents[1] / "src"))
    f = "<w:p><m:oMath><m:r><m:t>x+1</m:t></m:r></m:oMath></w:p>"
    c = enter(make(tmp_path))
    s = wait(c, send(c, docx(f)).json["id"])
    assert s["state"] == "done" and s["report"]["converted"] == 1, s
