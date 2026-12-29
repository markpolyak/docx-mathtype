# Веб-сервис docx-mathtype

Страница: загрузить `.docx` → скачать `<имя>_mt.docx`. Пользователю не нужно ничего
устанавливать.

- Конвертации идут по одной, остальные ждут в очереди (до 10 файлов).
- Ограничения: файл до 20 МБ, 2 минуты на документ, контейнеру — 600 МБ памяти и одно ядро.
- Исходный файл удаляется сразу после обработки, результат — сразу после скачивания; нескачанный —
  примерно через 30 минут. Имена файлов в журнал не пишутся.
- У контейнера с LibreOffice нет сети. Запросы ему передаёт через сокет второй, маленький контейнер
  `gate` (nginx); он стоит за Caddy.
- Пароля нет. С одного адреса принимается до 20 файлов в час и до 3 одновременно; нескачанные
  результаты всех пользователей занимают не больше примерно 1 ГБ. Адреса хранятся только в памяти, до часа.
- Картинки формул набираются шрифтом Liberation Serif — это свободный аналог Times New Roman с той же
  шириной знаков. Если открыть формулу в MathType, он перерисует её своими шрифтами.

## Установка на сервер

Нужны Docker с Compose, около 3 ГБ на диске, поддомен, который указывает на сервер, и
[caddy-docker-proxy](https://github.com/lucaslorentz/caddy-docker-proxy) в сети `caddy-proxy`: он находит
сервис по меткам и сам получает сертификат. Образ собирает GitHub Actions (`.github/workflows/web.yml`)
при отправке в `main` и кладёт в `ghcr.io/markpolyak/docx-mathtype-web`: `latest` и номер сборки.
Если пакет закрытый, откройте его в настройках пакета на GitHub или выполните `docker login ghcr.io`.

```
mkdir docx-mathtype && cd docx-mathtype
B=https://raw.githubusercontent.com/markpolyak/docx-mathtype/main/web
curl -fO $B/deploy/compose.yaml -fO $B/deploy/gate.conf -fO $B/smoke.py
echo "DOMAIN=mathtype.example.org" > .env
docker compose up -d
docker compose ps          # через минуту web — healthy
```

Проверка на своём документе и пик памяти:

```
python3 smoke.py https://mathtype.example.org статья.docx
docker compose exec web cat /sys/fs/cgroup/memory.peak
```

С другим прокси: уберите у `gate` метки, направьте прокси на его порт 8080 и передавайте `X-Real-IP` —
по нему считаются ограничения.

## Обслуживание

```
docker compose pull && docker compose up -d && docker image prune -f   # обновить, старый образ удалить
docker compose logs --tail 50                                          # журнал
```

Обновляйте, когда никто не конвертирует: очередь хранится в памяти, после перезапуска файлы нужно
загрузить заново. Откат: `IMAGE=ghcr.io/markpolyak/docx-mathtype-web:НОМЕР` в `.env` и
`docker compose up -d`. `docker image prune -f` удаляет все образы сервера без имени, не только этого
сервиса.

## Запуск на своём компьютере

Нужны программы из основного README и пакеты `flask`, `waitress`:

```
PYTHONPATH=src python web/app.py    # http://127.0.0.1:8080
python -m pytest web
```

Остальные настройки — в начале `app.py`.
