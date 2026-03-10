# Draft Creator

Создание черновиков в Outlook из очереди Supabase (`mail_to_out_draft`).

Работает в паре с родительским проектом [use-com-interface-with-outlook](https://github.com/Alibek88alarko/use-com-interface-with-outlook.git).

## Запуск

Из корня родительского проекта:

```bash
python draft_creator/run_once.py   # однократно
python draft_creator/draft_loop.py # цикл с интервалом
```

Интегрирован в `main.py` — запускается автоматически после синхронизации Outlook → Supabase.

## Поддерживаемые типы

- `new` — новое письмо
- `reply` — ответ отправителю
- `reply_all` — ответ всем
- `forward` — переслать

## Технологии

Python 3.12, pywin32 (Outlook COM), requests (Supabase REST API)
