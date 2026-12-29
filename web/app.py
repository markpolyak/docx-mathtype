"""Веб-сервис docx-mathtype: загрузить .docx → скачать <имя>_mt.docx.

Конвертации идут по одной, остальные ждут в очереди. Файлы удаляются сразу после скачивания,
нескачанные — через KEEP_MINUTES. Состояние — в памяти: после перезапуска очередь пуста.

Настройки (переменные среды):
  LISTEN         unix:/путь/к/сокету или адрес:порт (127.0.0.1:8080)
  WORK_DIR       папка для файлов; при запуске её подпапка jobs очищается
  FONT           шрифт текста на картинках формул (Times New Roman)
  MAX_MB, TIMEOUT, MAX_QUEUE, KEEP_MINUTES — ограничения
  IP_HOUR, IP_QUEUE  файлов с одного адреса: за час и одновременно в очереди
  MAX_STORED_MB  общий объём нескачанных результатов
"""
import io
import ipaddress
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

from flask import Flask, jsonify, render_template, request, send_file
from werkzeug.exceptions import RequestEntityTooLarge

HERE = Path(__file__).resolve().parent
JOB = HERE / "job.py"
DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
log = logging.getLogger("web")


class Refused(Exception):
    """Файл не принят: (текст для пользователя, код HTTP)."""


@dataclass
class Job:
    id: str
    name: str
    dir: Path
    ip: str = ""
    size: int = 0  # байт в готовом результате
    state: str = "queued"  # queued → running → done | error
    error: str = ""
    report: dict = field(default_factory=dict)
    finished: float = 0.0


class Converter:
    """Очередь и один рабочий поток."""

    def __init__(self, root, timeout=120, max_queue=10, keep=1800, ip_hour=20, ip_queue=3,
                 max_stored=2**30):
        self.root, self.timeout, self.max_queue, self.keep = Path(root), timeout, max_queue, keep
        self.ip_hour, self.ip_queue, self.max_stored = ip_hour, ip_queue, max_stored
        self.recent = defaultdict(deque)  # адрес → время принятых файлов за последний час
        shutil.rmtree(self.root, ignore_errors=True)
        self.root.mkdir(parents=True)
        self.jobs, self.lock, self.queue = {}, threading.Lock(), queue.Queue()

    def start(self):
        threading.Thread(target=self._loop, daemon=True, name="converter").start()
        return self

    def add(self, upload, name, ip=""):
        """Поставить файл в очередь или Refused."""
        with self.lock:
            now = time.monotonic()
            for k in list(self.recent):
                while self.recent[k] and now - self.recent[k][0] > 3600:
                    self.recent[k].popleft()
                if not self.recent[k]:
                    del self.recent[k]
            waiting = [j.ip for j in self.jobs.values() if j.state in ("queued", "running")]
            if waiting.count(ip) >= self.ip_queue:
                raise Refused(f"С вашего адреса уже обрабатывается файлов: {self.ip_queue}. Дождитесь их.", 429)
            if len(self.recent.get(ip, ())) >= self.ip_hour:
                minutes = int((3600 - now + self.recent[ip][0]) / 60) + 1
                raise Refused(f"С вашего адреса за час принято файлов: {self.ip_hour}, это предел. "
                              f"Попробуйте через {minutes} мин.", 429)
            if len(waiting) >= self.max_queue or sum(j.size for j in self.jobs.values()) >= self.max_stored:
                raise Refused("Сервис перегружен. Попробуйте через несколько минут.", 503)
            job = Job(secrets.token_urlsafe(16), name, Path(tempfile.mkdtemp(dir=self.root)), ip)
            self.jobs[job.id] = job
            self.recent[ip].append(now)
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
            if state == "done":
                job.size = (job.dir / "out.docx").stat().st_size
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
        # TeX: без запуска программ, чтение и запись только в своей папке
        env = dict(os.environ, TMPDIR=str(tmp), shell_escape="f", openin_any="p", openout_any="p")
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


def create_app(work_dir, max_mb=20, start=True, **limits):
    app = Flask(__name__)
    app.config["MAX_CONTENT_LENGTH"] = max_mb * 2**20 + 2**16
    conv = app.converter = Converter(Path(work_dir) / "jobs", **limits)
    if start:
        conv.start()

    def client():
        """Адрес пользователя (его сообщает прокси); для IPv6 — подсеть /64, она у одного абонента."""
        ip = request.headers.get("X-Real-IP") or request.remote_addr or "?"
        try:
            a = ipaddress.ip_address(ip)
        except ValueError:
            return ip
        return str(ipaddress.ip_network((a, 64), strict=False)) if a.version == 6 else ip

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

    @app.get("/")
    def index():
        return render_template("index.html", max_mb=max_mb, keep=round(conv.keep / 60))

    @app.post("/jobs")
    def upload():
        f = request.files.get("file")
        name = (f.filename or "").replace("\\", "/").rsplit("/", 1)[-1] if f else ""
        if not name.lower().endswith(".docx"):
            return jsonify(error="Нужен файл .docx. Файл .doc сначала сохраните в Word как .docx."), 400
        try:
            job = conv.add(f, name, client())
        except Refused as e:
            return jsonify(error=e.args[0]), e.args[1]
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
    app = create_app(env("WORK_DIR") or Path(tempfile.gettempdir()) / "docx-mathtype-web",
                     max_mb=max_mb, timeout=int(env("TIMEOUT", 120)),
                     max_queue=int(env("MAX_QUEUE", 10)), keep=60 * int(env("KEEP_MINUTES", 30)),
                     ip_hour=int(env("IP_HOUR", 20)), ip_queue=int(env("IP_QUEUE", 3)),
                     max_stored=int(env("MAX_STORED_MB", 1024)) * 2**20)
    listen = env("LISTEN", "127.0.0.1:8080")
    where = ({"unix_socket": listen[5:], "unix_socket_perms": "666"} if listen.startswith("unix:")
             else {"listen": listen})
    log.info("слушаю %s", listen)
    serve(app, threads=4, ident=None, max_request_body_size=(max_mb + 1) * 2**20, **where)


if __name__ == "__main__":
    main()
