"""Веб-сервис docx-mathtype: загрузить .docx → скачать <имя>_mt.docx.

Конвертации идут по одной, остальные ждут в очереди. Файлы удаляются сразу после скачивания,
нескачанные — через KEEP_MINUTES. Состояние — в памяти: после перезапуска очередь пуста.

Настройки (переменные среды):
  APP_PASSWORD   общий пароль (обязателен)
  LISTEN         unix:/путь/к/сокету или адрес:порт (127.0.0.1:8080)
  WORK_DIR       папка для файлов; при запуске её подпапка jobs очищается
  FONT           шрифт текста на картинках формул (Times New Roman)
  MAX_MB, TIMEOUT, MAX_QUEUE, KEEP_MINUTES — ограничения
  INSECURE_COOKIE=1  — вход без HTTPS (только для проверки на своём компьютере)
"""
import hmac
import io
import json
import logging
import os
import queue
import secrets
import shutil
import signal
import subprocess
import sys
import tempfile
import threading
import time
from collections import defaultdict, deque
from dataclasses import dataclass, field
from pathlib import Path

from flask import Flask, jsonify, redirect, render_template, request, send_file, session, url_for
from werkzeug.exceptions import RequestEntityTooLarge

HERE = Path(__file__).resolve().parent
JOB = HERE / "job.py"
DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
LOGIN_TRIES, LOGIN_WINDOW = 10, 600  # неудачных попыток входа с одного адреса за 10 минут
log = logging.getLogger("web")


@dataclass
class Job:
    id: str
    name: str
    dir: Path
    state: str = "queued"  # queued → running → done | error
    error: str = ""
    report: dict = field(default_factory=dict)
    finished: float = 0.0


class Converter:
    """Очередь и один рабочий поток."""

    def __init__(self, root, timeout=120, max_queue=10, keep=1800):
        self.root, self.timeout, self.max_queue, self.keep = Path(root), timeout, max_queue, keep
        shutil.rmtree(self.root, ignore_errors=True)
        self.root.mkdir(parents=True)
        self.jobs, self.lock, self.queue = {}, threading.Lock(), queue.Queue()

    def start(self):
        threading.Thread(target=self._loop, daemon=True, name="converter").start()
        return self

    def add(self, upload, name):
        """Поставить файл в очередь; None — очередь полна."""
        with self.lock:
            if sum(j.state in ("queued", "running") for j in self.jobs.values()) >= self.max_queue:
                return None
            job = Job(secrets.token_urlsafe(16), name, Path(tempfile.mkdtemp(dir=self.root)))
            self.jobs[job.id] = job
        try:
            upload.save(job.dir / "in.docx")
        except Exception:
            self.drop(job.id)
            raise
        self.queue.put(job)
        return job

    def ahead(self, job):
        """Сколько файлов будет обработано раньше этого."""
        with self.lock:
            n = 0
            for j in self.jobs.values():
                if j is job:
                    return n
                n += j.state in ("queued", "running")
            return n

    def drop(self, jid):
        with self.lock:
            job = self.jobs.pop(jid, None)
        if job:
            shutil.rmtree(job.dir, ignore_errors=True)
        return job

    def take(self, jid):
        """Забрать результат: (задание, содержимое); файлы сразу удаляются."""
        with self.lock:
            job = self.jobs.get(jid)
            if job is None or job.state != "done":
                return None, None
            del self.jobs[jid]
        try:
            return job, (job.dir / "out.docx").read_bytes()
        finally:
            shutil.rmtree(job.dir, ignore_errors=True)

    def expire(self):
        old = time.monotonic() - self.keep
        with self.lock:
            ids = [j.id for j in self.jobs.values() if j.state in ("done", "error") and j.finished < old]
        for jid in ids:
            self.drop(jid)

    def _loop(self):
        while True:
            try:
                job = self.queue.get(timeout=30)
            except queue.Empty:
                job = None
            try:
                if job:
                    self.run(job)
                self.expire()
            except Exception:  # noqa: BLE001 — рабочий поток не должен останавливаться
                log.exception("ошибка рабочего потока")

    def run(self, job):
        job.state = "running"
        started, state = time.monotonic(), "error"
        try:
            job.report = self._convert(job)
            job.error = job.report.pop("error", "")
            state = "error" if job.error else "done"
        except subprocess.TimeoutExpired:
            job.error = f"Обработка заняла больше {self.timeout} секунд и остановлена."
        except Exception:  # noqa: BLE001
            log.exception("сбой конвертации")
            job.error = "Не удалось обработать документ: внутренняя ошибка."
        finally:
            (job.dir / "in.docx").unlink(missing_ok=True)
            shutil.rmtree(job.dir / "tmp", ignore_errors=True)
            job.finished = time.monotonic()
            job.state = state  # последним: страница сразу запросит результат
            log.info("%s за %.1f с, формул %s", state, job.finished - started, job.report.get("total", "?"))

    def _convert(self, job):
        tmp = job.dir / "tmp"
        tmp.mkdir()
        # пароль сервиса в конвертацию не передаётся; TeX: без запуска программ, чтение и запись
        # только в своей папке
        env = {k: v for k, v in os.environ.items() if k != "APP_PASSWORD"}
        env.update(TMPDIR=str(tmp), shell_escape="f", openin_any="p", openout_any="p")
        report = job.dir / "report.json"
        with open(tmp / "log.txt", "w+b") as out:
            p = subprocess.Popen([sys.executable, str(JOB), str(job.dir / "in.docx"),
                                  str(job.dir / "out.docx"), str(report)],
                                 cwd=tmp, env=env, stdin=subprocess.DEVNULL, stdout=out, stderr=out,
                                 start_new_session=True)
            try:
                code = p.wait(self.timeout)
            finally:
                try:  # вместе с LibreOffice, pandoc и xelatex
                    os.killpg(p.pid, signal.SIGKILL)
                except (ProcessLookupError, PermissionError):
                    pass
                p.wait()
            if code != 0 or not report.is_file():
                size = out.seek(0, io.SEEK_END)
                out.seek(max(0, size - 3000))
                log.error("job.py: код %s\n%s", code, out.read().decode("utf-8", "replace"))
                return {"error": "Не хватило памяти: документ слишком сложный." if code == -signal.SIGKILL
                        else "Не удалось обработать документ. Откройте его в Word, сохраните заново "
                             "как .docx и попробуйте ещё раз."}
        return json.loads(report.read_text(encoding="utf-8"))


def create_app(password, work_dir, max_mb=20, start=True, secure=True, **limits):
    if not password:
        raise SystemExit("не задан пароль: APP_PASSWORD")
    app = Flask(__name__)
    app.config.update(SECRET_KEY=secrets.token_bytes(32), MAX_CONTENT_LENGTH=max_mb * 2**20 + 2**16,
                      SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE="Strict",
                      SESSION_COOKIE_SECURE=secure)
    conv = app.converter = Converter(Path(work_dir) / "jobs", **limits)
    if start:
        conv.start()
    failures, flock = defaultdict(deque), threading.Lock()

    def client():
        # адрес сообщает прокси; напрямую к сервису никто не подключается
        return request.headers.get("X-Real-IP") or request.remote_addr or "?"

    def too_many(ip):
        with flock:
            now = time.monotonic()
            for k in [k for k, d in failures.items() if now - d[-1] > LOGIN_WINDOW]:
                del failures[k]
            return sum(now - t < LOGIN_WINDOW for t in failures.get(ip, ())) >= LOGIN_TRIES

    @app.before_request
    def auth():
        if request.endpoint in ("login", "static", "health") or session.get("ok"):
            return None
        if request.endpoint == "index":
            return redirect(url_for("login"))
        return jsonify(error="Нужно войти заново: обновите страницу."), 401

    @app.after_request
    def headers(r):
        r.headers["Content-Security-Policy"] = "default-src 'self'; frame-ancestors 'none'; form-action 'self'"
        r.headers["X-Content-Type-Options"] = "nosniff"
        r.headers["Referrer-Policy"] = "same-origin"
        r.headers["X-Robots-Tag"] = "noindex"
        if request.endpoint != "static":
            r.headers["Cache-Control"] = "no-store"
        return r

    @app.errorhandler(RequestEntityTooLarge)
    def too_large(_):
        return jsonify(error=f"Файл больше {max_mb} МБ."), 413

    @app.get("/health")
    def health():
        return "ok"

    @app.route("/login", methods=["GET", "POST"])
    def login():
        if request.method == "GET":
            return render_template("login.html", error="")
        ip = client()
        if too_many(ip):
            return render_template("login.html", error="Слишком много попыток. Подождите 10 минут."), 429
        if hmac.compare_digest(request.form.get("password", "").encode(), password.encode()):
            session["ok"] = True
            return redirect(url_for("index"))
        with flock:
            failures[ip].append(time.monotonic())
        return render_template("login.html", error="Неверный пароль."), 403

    @app.get("/")
    def index():
        return render_template("index.html", max_mb=max_mb, keep=round(conv.keep / 60))

    @app.post("/jobs")
    def upload():
        f = request.files.get("file")
        name = (f.filename or "").replace("\\", "/").rsplit("/", 1)[-1] if f else ""
        if not name.lower().endswith(".docx"):
            return jsonify(error="Нужен файл .docx. Файл .doc сначала сохраните в Word как .docx."), 400
        job = conv.add(f, name)
        if job is None:
            return jsonify(error="Очередь заполнена. Попробуйте через несколько минут."), 503
        return jsonify(id=job.id), 202

    @app.get("/jobs/<jid>")
    def status(jid):
        job = conv.jobs.get(jid)
        if job is None:
            return jsonify(error="Файл уже скачан или удалён."), 404
        state = job.state
        res = {"state": state}
        if state == "queued":
            res["ahead"] = conv.ahead(job)
        elif state == "done":
            res.update(report=job.report, name=job.name[:-5] + "_mt.docx")
        elif state == "error":
            res["error"] = job.error
        return jsonify(res)

    @app.post("/jobs/<jid>/file")
    def download(jid):
        job, data = conv.take(jid)
        if job is None:
            return jsonify(error="Файл уже скачан или удалён."), 404
        return send_file(io.BytesIO(data), mimetype=DOCX, as_attachment=True,
                         download_name=job.name[:-5] + "_mt.docx")

    return app


def main():
    from waitress import serve
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
    env = os.environ.get
    max_mb = int(env("MAX_MB", 20))
    app = create_app(env("APP_PASSWORD"), env("WORK_DIR") or Path(tempfile.gettempdir()) / "docx-mathtype-web",
                     max_mb=max_mb, secure=env("INSECURE_COOKIE") != "1", timeout=int(env("TIMEOUT", 120)),
                     max_queue=int(env("MAX_QUEUE", 10)), keep=60 * int(env("KEEP_MINUTES", 30)))
    listen = env("LISTEN", "127.0.0.1:8080")
    where = ({"unix_socket": listen[5:], "unix_socket_perms": "666"} if listen.startswith("unix:")
             else {"listen": listen})
    log.info("слушаю %s", listen)
    serve(app, threads=4, ident=None, max_request_body_size=(max_mb + 1) * 2**20, **where)


if __name__ == "__main__":
    main()
