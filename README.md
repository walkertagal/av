# av

Проект для получения актуальных объявлений Avito через API: идентификаторов и цен.

## Запуск

Нужен Python 3.10 или новее. Внешние зависимости не требуются.

Задайте один из вариантов авторизации:

```bash
export AVITO_ACCESS_TOKEN="your-access-token"
```

или

```bash
export AVITO_CLIENT_ID="your-client-id"
export AVITO_CLIENT_SECRET="your-client-secret"
```

`user_id` можно передать аргументом или переменной `AVITO_USER_ID`. Если он не задан, скрипт получит его через `/core/v1/accounts/self`.

```bash
python avito_listings.py
python avito_listings.py --user-id 123456 --limit 20
```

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
