# av

Проект для получения актуальных объявлений Avito через API: идентификаторов и цен.

## Запуск

Нужен Python 3.10 или новее. Внешние зависимости не требуются.

Запустите скрипт:

```bash
python avito_listings.py
```

Если переменные окружения не заданы, скрипт попросит ввести Client ID и Client Secret. Секретный ключ вводится скрыто и не сохраняется в коде. `user_id` определяется автоматически через `/core/v1/accounts/self`.

Можно также задать `user_id` аргументом или переменной `AVITO_USER_ID`:

```bash
python avito_listings.py --user-id 123456 --limit 20
```

Для неинтерактивного запуска поддерживаются `AVITO_ACCESS_TOKEN` либо `AVITO_CLIENT_ID` и `AVITO_CLIENT_SECRET`.

Скрипт выводит JSON с активными объявлениями:

```json
[
  {
    "id": 123456789,
    "price": 15000
  }
]
```

Дополнительные параметры: `--page-size` (размер страницы, по умолчанию 100) и `--limit` (максимальное число объявлений). Базовый URL API можно изменить через `AVITO_BASE_URL`; необязательный OAuth scope — через `AVITO_SCOPE`.

## Проверки

```bash
python -m unittest discover -s tests -v
```
