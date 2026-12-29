# Веб-сервис docx-mathtype

Страница с общим паролем: загрузить `.docx` → скачать `<имя>_mt.docx`. Пользователю не нужно ничего
устанавливать.

- Конвертации идут по одной, остальные ждут в очереди (до 10 файлов).
- Ограничения: файл до 20 МБ, 2 минуты на документ, контейнеру — 600 МБ памяти и одно ядро.
- Исходный файл удаляется сразу после обработки, результат — сразу после скачивания; нескачанный —
  примерно через 30 минут. Имена файлов в журнал не пишутся.
- У контейнера нет сети: прокси (nginx, Caddy) подключается к нему через сокет `run/web.sock`.
- Картинки формул набираются шрифтом Liberation Serif — это свободный аналог Times New Roman с той же
  шириной знаков. Если открыть формулу в MathType, он перерисует её своими шрифтами.

## Установка на сервер

Нужны Linux, Docker с Compose, около 3 ГБ на диске и поддомен, который указывает на сервер. Образ
собирает GitHub Actions (`.github/workflows/web.yml`) при отправке в `main`; на сервере он не собирается.
После первой сборки пакет `docx-mathtype-web` закрытый: откройте его в настройках пакета на GitHub
или выполните на сервере `docker login ghcr.io`.

1. Папка, пароль и запуск (из-под root):

   ```
   mkdir -p /srv/docx-mathtype && cd /srv/docx-mathtype
   install -d -o 10001 -g 10001 run
   curl -fO https://raw.githubusercontent.com/markpolyak/docx-mathtype/main/web/deploy/compose.yaml
   (umask 077; echo "APP_PASSWORD=$(openssl rand -hex 8)" > .env); cat .env
   docker compose up -d
   docker compose ps          # через минуту — healthy
   ```

2. Прокси с HTTPS. Без HTTPS войти нельзя: браузер не сохранит cookie.

   **nginx**: возьмите за основу `deploy/nginx.conf`, замените имя сайта, затем

   ```
   nginx -t && systemctl reload nginx
   certbot --nginx -d mathtype.example.org
   ```

   **Caddy** получает сертификат сам:

   ```
   mathtype.example.org {
       request_body {
           max_size 21MB
       }
       reverse_proxy unix//srv/docx-mathtype/run/web.sock {
           header_up X-Real-IP {remote_host}
       }
   }
   ```

   Если прокси сам работает в контейнере, подключите к нему папку `/srv/docx-mathtype/run`.
   Прокси обязан передавать `X-Real-IP`: по нему считаются неудачные попытки входа (10 за 10 минут).

3. Проверка на своём документе и пик памяти контейнера:

   ```
   curl -fO https://raw.githubusercontent.com/markpolyak/docx-mathtype/main/web/smoke.py
   APP_PASSWORD=… python3 smoke.py run/web.sock статья.docx
   docker compose exec web cat /sys/fs/cgroup/memory.peak
   ```

## Обслуживание

```
docker compose pull && docker compose up -d && docker image prune -f   # обновить, старый образ удалить
docker compose logs --tail 50                                          # журнал
```

Обновляйте, когда никто не конвертирует: очередь хранится в памяти, после перезапуска файлы нужно
загрузить заново, а в сервис — войти снова. Чтобы сменить пароль, измените `.env` и выполните
`docker compose up -d`. `docker image prune -f` удаляет все образы сервера без имени, не только этого
сервиса.

## Запуск на своём компьютере

Нужны программы из основного README и пакеты `flask`, `waitress`:

```
PYTHONPATH=src APP_PASSWORD=test INSECURE_COOKIE=1 python web/app.py    # http://127.0.0.1:8080
python -m pytest web
```

Остальные настройки — в начале `app.py`.
