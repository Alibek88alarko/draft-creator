# Draft Creator — Инструкции для AI

## Контекст проекта

Это подмодуль проекта `Work with email/use com interface/`.
**Папка draft_creator находится внутри родительского проекта**, который читает письма из Outlook и добавляет в БД.

- **Родительский проект**: Outlook → Supabase (чтение писем, сохранение в БД)
- **Этот модуль**: Supabase → Outlook (чтение очереди, создание черновиков)

> **Для справки**: можно читать файлы родительского проекта (`../outlook_connector.py`, `../supabase_connector.py`, `../main.py`, `../config.py` и т.д.), но **только для справки**.
>
> **ЗАПРЕЩЕНО** изменять файлы в родительской папке без явного запроса пользователя. Все изменения — только в папке `draft_creator/`.
>
> **Разрешено** запускать `main.py` и `sync_loop.py` из родительской папки для тестирования (например: `python main.py` или `python sync_loop.py`).

## Ключевые файлы родительского проекта (справка)

- `../config.py` — конфигурация Supabase (host, port, user, password)
- `../.env` — переменные окружения (SUPABASE_URL, SUPABASE_SERVICE_KEY и др.)
- `../outlook_connector.py` — пример работы с Outlook COM (win32com.client)
- `../supabase_connector.py` — пример работы с Supabase REST API
- `../database_schema.sql` — схема таблиц emails, email_recipients, email_attachments

## Что нужно реализовать

Полная спецификация в `SPEC.md`. Кратко:

1. **Читать** записи из таблицы `mail_to_out_draft` (status = 'pending')
2. **Создавать черновики** в Outlook 2016 Classic через COM интерфейс
3. **Обновлять статус** записи в БД (done/error)

Поддерживаемые типы черновиков:
- `new` — новое письмо
- `reply` — ответ на существующее (с историей переписки)
- `reply_all` — ответить всем
- `forward` — переслать

## Технический стек

- Python 3.12
- `pywin32` (win32com.client) — COM интерфейс Outlook
- `requests` — Supabase REST API
- `python-dotenv` — загрузка .env
- `pytz` — часовой пояс Asia/Yekaterinburg (UTC+5)

## Правила

- Конфигурацию читать из `../.env`
- Supabase API через REST (как в `../supabase_connector.py`)
- Outlook через COM (как в `../outlook_connector.py`)
- Логирование в файл и stdout
- Обработка ошибок — не крашить весь процесс из-за одного письма
- Язык комментариев: русский
