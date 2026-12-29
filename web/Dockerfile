# Сборка из корня репозитория: docker build -f web/Dockerfile -t docx-mathtype-web .
FROM debian:trixie-slim

RUN apt-get update \
 && apt-get install -y --no-install-recommends \
      libreoffice-writer-nogui libreoffice-math-nogui pandoc poppler-utils \
      texlive-xetex texlive-latex-recommended lmodern \
      fontconfig fonts-liberation \
      python3 python3-lxml python3-flask python3-waitress ca-certificates \
 && rm -rf /var/lib/apt/lists/*

# STIX Two Math: в Debian только первая версия STIX
ADD --checksum=sha256:3a5f3f26f40d5698b3c62dd085d48d6663696a3f80825aab8b553d5097518e8c --chmod=644 \
    https://raw.githubusercontent.com/stipub/stixfonts/v2.13b171/fonts/static_otf/STIXTwoMath-Regular.otf \
    /usr/share/fonts/opentype/STIXTwoMath-Regular.otf
RUN fc-cache -f \
 && useradd --uid 10001 --home-dir /work --no-create-home app \
 && install -d -o app -g app /work /run/web

COPY src /app/src
COPY web/app.py web/job.py /app/web/
COPY web/static /app/web/static
COPY web/templates /app/web/templates

# TMPDIR — на диске: загрузка до 20 МБ в маленький /tmp не поместится.
# Times New Roman в Debian нет; Liberation Serif совпадает с ним по ширине знаков
ENV PYTHONPATH=/app/src PYTHONDONTWRITEBYTECODE=1 PYTHONUNBUFFERED=1 LANG=C.UTF-8 HOME=/work \
    WORK_DIR=/work TMPDIR=/work FONT="Liberation Serif" LISTEN=unix:/run/web/web.sock
USER app
WORKDIR /work
VOLUME /work
HEALTHCHECK --interval=60s --timeout=5s --start-period=15s CMD ["python3", "-c", \
  "import socket; s = socket.socket(socket.AF_UNIX); s.settimeout(4); s.connect('/run/web/web.sock'); s.sendall(b'GET /health HTTP/1.0\\r\\n\\r\\n'); assert b' 200 ' in s.recv(99)"]
CMD ["python3", "/app/web/app.py"]
