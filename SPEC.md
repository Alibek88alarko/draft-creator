# Draft Creator — Создание черновиков в Outlook из БД

## Назначение

Модуль обратного направления к основному проекту `use com interface`.
Основной проект **читает письма из Outlook -> сохраняет в Supabase БД**.
Этот модуль **читает данные из Supabase БД -> создает черновики в Outlook 2016 Classic**.

## Связь с основным проектом

- **Та же Supabase БД** (проект `sxabraduimrrrjvbwuff`)
- **Тот же Outlook 2016 Classic** через COM интерфейс (`win32com.client`)
- **Тот же .env** (используем конфиг из родительской папки `../`)
- В будущем будет интегрирован в основной проект

## Источник данных

Новая таблица в Supabase: **`mail_to_out_draft`**

### Схема таблицы `mail_to_out_draft` (создана в Supabase, актуальная версия)

```
Колонка                    Тип              Описание
-------------------------  ---------------  ---------------------------------------------------
id                         SERIAL PK        Идентификатор задачи
draft_type                 VARCHAR(20)      new / reply / reply_all / forward
--- Ссылка на оригинальное письмо ---
original_email_id          INTEGER → emails Слабая FK (может стать NULL при удалении из emails)
original_message_id        VARCHAR(500)     Кэш Outlook EntryID [Стратегия A — основной поиск]
original_conversation_id   VARCHAR(500)     ConversationID цепочки [Стратегия B — резерв]
original_subject           TEXT             Тема оригинала [Стратегия B — резерв]
original_received_time     TIMESTAMPTZ      Дата/время оригинала [Стратегия B — резерв]
original_sender_email      VARCHAR(255)     Email отправителя оригинала [Стратегия B — резерв]
--- Тело ---
subject                    TEXT             Тема нового письма
body_text                  TEXT             Для new — полное письмо; для reply — ваш ответ (основная часть)
body_html                  TEXT             HTML (приоритет над body_text). Та же семантика
include_body_history       BOOLEAN          TRUE=с цитатой оригинала, FALSE=только новый текст
--- Получатели ---
recipients_to              JSONB []         Кому. Формат: [{"email":"...", "name":"..."}, ...]
recipients_cc              JSONB []         Копия
recipients_bcc             JSONB []         Скрытая копия
--- Параметры Outlook ---
importance                 INTEGER          0=низкая, 1=обычная, 2=высокая
sensitivity                INTEGER          0=обычное, 1=личное, 2=приватное, 3=конфиденциально
categories                 TEXT             Категории через запятую
read_receipt               BOOLEAN          Запрос уведомления о прочтении
delivery_receipt           BOOLEAN          Запрос уведомления о доставке
voting_options             TEXT             Опции голосования через ; ("Да; Нет; Возможно;")
deferred_delivery_time     TIMESTAMPTZ      Отложенная отправка (для Send, не для Save)
sent_on_behalf_of          TEXT             Отправка от имени другого пользователя
attachments                JSONB []         Вложения (локальный путь или Supabase Storage)
--- Статус ---
status                     VARCHAR(20)      pending / processing / done / error
error_message              TEXT             Текст ошибки при status='error'
processed_at               TIMESTAMPTZ      Когда черновик был создан в Outlook
created_at                 TIMESTAMPTZ      Создание записи
updated_at                 TIMESTAMPTZ      Последнее обновление
```

Полный SQL — см. `create_table.sql`.

## Логика работы

### 1. Чтение очереди
- Подключиться к Supabase REST API (креды из `../.env`)
- Запросить записи из `mail_to_out_draft` со статусом `pending`
- Отсортировать по `created_at` (FIFO — кто первый создал, тот первый обрабатывается)
- Сразу переставить статус в `processing` (чтобы не захватить дважды)

### 2. Поиск оригинального письма в Outlook (для reply/reply_all/forward)

Для `draft_type = 'new'` этот шаг пропускается.

Используется трёхуровневая стратегия — каждый следующий уровень срабатывает если предыдущий не дал результата:

```
Уровень 1 — Стратегия A (основной, быстрый):
    GetItemFromID(original_message_id)
    ↓ не сработало (письмо перемещено, EntryID изменился)

Уровень 2 — Стратегия A через emails (запасной):
    emails.message_id по original_email_id → GetItemFromID(emails.message_id)
    ↓ не сработало (запись в emails удалена или EntryID тоже устарел)

Уровень 3 — Стратегия B (резервный, медленный):
    Перебор папок Outlook, фильтрация по:
      ConversationID == original_conversation_id  ← главный фильтр
      ReceivedTime ≈ original_received_time       ← уточнение в цепочке
      SenderEmailAddress == original_sender_email ← уточнение
    ↓ не сработало (письмо удалено из Outlook)

    → status = 'error', error_message = "Письмо не найдено в Outlook"
```

**Почему это работает:**
- В БД `emails` 3 400 записей помечены на удаление — `original_email_id` может стать «битой» ссылкой.
- EntryID меняется при переносе папки, но `ConversationID` — стабильный идентификатор цепочки, не меняется никогда.
- `original_conversation_id` + `original_received_time` однозначно идентифицируют конкретное письмо внутри цепочки.

### 3. Создание черновика

#### `draft_type = 'new'`
```python
mail = outlook.CreateItem(0)   # olMailItem
mail.Subject  = record['subject']
mail.HTMLBody = record['body_html']  # или Body если только body_text
# установить получателей, параметры, вложения
mail.Save()
```

#### `draft_type = 'reply'` / `'reply_all'` / `'forward'`
```python
original = find_original_in_outlook(record, namespace)   # 3-уровневый поиск выше

draft = original.Reply()      # или .ReplyAll() или .Forward()

if record['include_body_history']:
    # Outlook автоматически вставил цитату — вставляем наш текст перед ней
    draft.HTMLBody = record['body_html'] + draft.HTMLBody
else:
    # Убираем цитату, оставляем только наш текст
    draft.HTMLBody = record['body_html']

# Установить получателей (для forward обязательно, для reply опционально)
# Установить параметры (importance, sensitivity, voting_options и т.д.)
# Добавить вложения
draft.Save()
```

### 4. Заполнение параметров Outlook MailItem

```python
draft.Importance              = record['importance']           # 0/1/2
draft.Sensitivity             = record['sensitivity']          # 0/1/2/3
draft.Categories              = record['categories']           # "Кат1, Кат2"
draft.ReadReceiptRequested    = record['read_receipt']         # True/False
draft.OriginatorDeliveryReportRequested = record['delivery_receipt']
draft.VotingOptions           = record['voting_options']       # "Да; Нет;"
draft.DeferredDeliveryTime    = record['deferred_delivery_time']
draft.SentOnBehalfOfName      = record['sent_on_behalf_of']
```

### 5. Вложения

```python
for att in record['attachments']:
    if 'path' in att:
        # Локальный файл на диске
        draft.Attachments.Add(att['path'])
    elif 'storage_bucket' in att:
        # Файл из Supabase Storage — скачать во временный файл, добавить, удалить
        tmp_path = download_from_storage(att['storage_bucket'], att['storage_path'])
        draft.Attachments.Add(tmp_path)
        os.remove(tmp_path)
```

### 6. Обновление статуса в БД
- При успехе: `status = 'done'`, `processed_at = now()`
- При ошибке: `status = 'error'`, `error_message = текст_ошибки`

## Outlook COM API — ключевые методы

```python
import win32com.client

outlook = win32com.client.Dispatch("Outlook.Application")
namespace = outlook.GetNamespace("MAPI")

# Новое письмо
mail = outlook.CreateItem(0)  # olMailItem = 0
mail.Subject = "Тема"
mail.HTMLBody = "<html>..."
mail.To = "user@example.com"
mail.CC = "cc@example.com"
mail.BCC = "bcc@example.com"
mail.Importance = 2           # olImportanceNormal
mail.Sensitivity = 0          # olNormal
mail.ReadReceiptRequested = True
mail.Attachments.Add("C:/path/to/file.pdf")
mail.Save()  # Сохранить в Черновики

# Reply на существующее письмо
original = namespace.GetItemFromID(entry_id)
reply = original.Reply()       # или .ReplyAll() или .Forward()
reply.HTMLBody = "Мой ответ" + reply.HTMLBody  # Добавить текст перед историей
reply.Save()

# Папка черновиков
drafts = namespace.GetDefaultFolder(16)  # olFolderDrafts = 16
```

## Структура файлов

```
draft_creator/
├── SPEC.md              # Эта спецификация
├── CLAUDE.md            # Инструкции для AI-помощника
├── draft_creator.py     # Основной модуль — чтение из БД, создание черновиков
├── run_once.py          # Однократный запуск (обработать все pending)
├── draft_loop.py        # Цикл с интервалом (аналог sync_loop.py)
├── create_table.sql     # SQL для создания таблицы mail_to_out_draft
└── draft_creator.log    # Лог (создаётся при запуске)
```

## Запуск

Из корня родительского проекта (`use com interface/`):

```bash
# Однократная обработка очереди
python draft_creator/run_once.py

# Цикл с интервалом (по умолчанию 5 мин, задаётся DRAFT_LOOP_INTERVAL_MINUTES в .env)
python draft_creator/draft_loop.py
```

Требования: Outlook запущен, в `../.env` заданы `SUPABASE_URL` и `SUPABASE_SERVICE_KEY`.

## Зависимости

Те же что у основного проекта (наследуем `../requirements.txt`):
- `pywin32` — COM интерфейс Outlook
- `python-dotenv` — чтение .env
- `requests` — Supabase REST API
- `pytz` — часовые пояса

## Конфигурация

Используем **тот же `.env`** из родительской папки. В `config.py` можно импортировать `from ..config import *` или просто загрузить `../.env` через `load_dotenv(dotenv_path='../.env')`.

## Важные нюансы

1. **EntryID меняется** при перемещении письма между папками — именно поэтому реализована 3-уровневая стратегия поиска с запасным `original_conversation_id`.

2. **original_* поля заполняются сразу** при создании записи в `mail_to_out_draft`, а не во время обработки — чтобы не зависеть от наличия записи в `emails` на момент запуска.

3. **COM threading** — если draft_creator будет работать параллельно с sync_loop.py, нужен `pythoncom.CoInitialize()` в каждом потоке.

4. **HTML vs Text** — если заполнен `body_html`, использовать `HTMLBody`; если только `body_text` — использовать `Body`. Для reply с историей: вставлять наш текст перед `draft.HTMLBody`.

5. **Outlook должен быть запущен** — COM интерфейс требует работающего Outlook.

6. **include_body_history = FALSE** — после `.Reply()` нужно заменить `draft.HTMLBody` только нашим текстом (Outlook автоматически добавляет цитату, её убираем).

## Дальнейший план (следующие шаги)

- [x] Реализовать `draft_creator.py`:
  - чтение очереди из Supabase
  - 3-уровневый поиск оригинального письма
  - создание черновика (new / reply / reply_all / forward)
  - применение всех параметров MailItem
  - обновление статуса
- [x] Реализовать `run_once.py` — однократный запуск
- [x] Реализовать `draft_loop.py` — цикл с интервалом (аналог sync_loop.py)
- [ ] Тестирование с реальными записями (new, reply, reply_all, forward)
