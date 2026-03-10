-- ============================================================
-- Таблица: mail_to_out_draft
-- Очередь писем для создания черновиков в Outlook 2016 Classic
-- Поддерживает: new, reply, reply_all, forward
-- ============================================================

CREATE TABLE IF NOT EXISTS mail_to_out_draft (
    id SERIAL PRIMARY KEY,

    -- ----------------------------------------------------------
    -- ТИП ЧЕРНОВИКА
    -- ----------------------------------------------------------
    draft_type VARCHAR(20) NOT NULL DEFAULT 'new',
    -- new       — новое письмо (все original_* = NULL)
    -- reply     — ответ только отправителю оригинала
    -- reply_all — ответ всем получателям оригинала
    -- forward   — переслать оригинал новым адресатам

    -- ----------------------------------------------------------
    -- ССЫЛКА НА ОРИГИНАЛЬНОЕ ПИСЬМО (для reply/reply_all/forward)
    -- ----------------------------------------------------------

    -- Слабая ссылка на emails.id (может стать NULL если запись удалена)
    original_email_id INTEGER REFERENCES emails(id),

    -- СТРАТЕГИЯ A: кэш Outlook EntryID — основной способ найти письмо
    -- Берётся из emails.message_id в момент создания задачи
    original_message_id VARCHAR(500),

    -- СТРАТЕГИЯ B: резервные признаки для поиска письма в папках Outlook
    -- Используются если EntryID не сработал (письмо перенесено, EntryID изменился)
    original_conversation_id VARCHAR(500),  -- ConversationID цепочки
    original_subject TEXT,                  -- тема для уточнения внутри цепочки
    original_received_time TIMESTAMP WITH TIME ZONE, -- дата/время для уточнения
    original_sender_email VARCHAR(255),     -- отправитель для уточнения

    -- ----------------------------------------------------------
    -- ТЕЛО ПИСЬМА
    -- ----------------------------------------------------------
    subject TEXT,       -- тема (для new вручную; для reply/forward Outlook добавит Re:/Fwd:)
    body_text TEXT,     -- текст письма: для new — полное тело; для reply/forward — ваш ответ (основная часть)
    body_html TEXT,     -- HTML-тело (приоритет над body_text). Та же семантика: new=всё письмо, reply=ваш ответ

    -- Для reply/reply_all/forward: включать ли историю переписки в тело
    include_body_history BOOLEAN DEFAULT TRUE,
    -- TRUE  — наш текст + цитата оригинала (стандартное поведение Outlook)
    -- FALSE — только наш текст, без цитаты

    -- ----------------------------------------------------------
    -- ПОЛУЧАТЕЛИ
    -- Формат: [{"email": "user@example.com", "name": "Имя"}, ...]
    -- ----------------------------------------------------------
    recipients_to  JSONB DEFAULT '[]',  -- Кому
    recipients_cc  JSONB DEFAULT '[]',  -- Копия
    recipients_bcc JSONB DEFAULT '[]',  -- Скрытая копия

    -- ----------------------------------------------------------
    -- ПАРАМЕТРЫ ПИСЬМА (Outlook MailItem свойства)
    -- ----------------------------------------------------------

    -- Важность (Outlook olImportance: 0=низкая, 1=обычная, 2=высокая)
    importance INTEGER DEFAULT 1,

    -- Конфиденциальность (Outlook olSensitivity: 0=обычное, 1=личное, 2=приватное, 3=конфиденциально)
    sensitivity INTEGER DEFAULT 0,

    -- Категории (через запятую)
    categories TEXT,

    -- Уведомления
    read_receipt     BOOLEAN DEFAULT FALSE,  -- уведомление о прочтении
    delivery_receipt BOOLEAN DEFAULT FALSE,  -- уведомление о доставке

    -- Голосование (Outlook VotingOptions, варианты через ";")
    -- Пример: "Да; Нет; Возможно;"
    voting_options TEXT,

    -- Отложенная отправка: когда письмо будет отправлено (только при Send, не Save)
    deferred_delivery_time TIMESTAMP WITH TIME ZONE,

    -- Отправка от имени другого пользователя (SentOnBehalfOfName)
    sent_on_behalf_of TEXT,

    -- ----------------------------------------------------------
    -- ВЛОЖЕНИЯ
    -- Формат: [
    --   {"path": "C:/path/to/file.pdf", "name": "file.pdf"},
    --   {"storage_bucket": "attachments", "storage_path": "folder/file.pdf"}
    -- ]
    -- ----------------------------------------------------------
    attachments JSONB DEFAULT '[]',

    -- ----------------------------------------------------------
    -- СТАТУС ОБРАБОТКИ
    -- ----------------------------------------------------------
    status        VARCHAR(20) DEFAULT 'pending', -- pending / processing / done / error
    error_message TEXT,                           -- текст ошибки при status='error'
    processed_at  TIMESTAMP WITH TIME ZONE,       -- когда черновик был создан

    created_at TIMESTAMP WITH TIME ZONE DEFAULT CURRENT_TIMESTAMP,
    updated_at TIMESTAMP WITH TIME ZONE DEFAULT CURRENT_TIMESTAMP
);

-- Индексы
CREATE INDEX IF NOT EXISTS idx_mail_to_out_draft_status   ON mail_to_out_draft(status);
CREATE INDEX IF NOT EXISTS idx_mail_to_out_draft_created  ON mail_to_out_draft(created_at);
CREATE INDEX IF NOT EXISTS idx_mail_to_out_draft_original ON mail_to_out_draft(original_email_id)
    WHERE original_email_id IS NOT NULL;

-- Комментарии
COMMENT ON TABLE mail_to_out_draft IS 'Очередь писем для создания черновиков в Outlook с гибкими параметрами';
COMMENT ON COLUMN mail_to_out_draft.draft_type              IS 'Тип: new, reply, reply_all, forward';
COMMENT ON COLUMN mail_to_out_draft.original_email_id       IS 'Слабая ссылка на emails.id (может быть NULL если запись удалена)';
COMMENT ON COLUMN mail_to_out_draft.original_message_id     IS 'Кэш Outlook EntryID из emails.message_id. Основной способ поиска через GetItemFromID()';
COMMENT ON COLUMN mail_to_out_draft.original_conversation_id IS 'Резервный: ConversationID цепочки для поиска по папкам Outlook';
COMMENT ON COLUMN mail_to_out_draft.original_subject         IS 'Резервный: тема оригинала для уточнения поиска внутри цепочки';
COMMENT ON COLUMN mail_to_out_draft.original_received_time   IS 'Резервный: дата/время оригинала для уточнения поиска';
COMMENT ON COLUMN mail_to_out_draft.original_sender_email    IS 'Резервный: email отправителя оригинала для уточнения поиска';
COMMENT ON COLUMN mail_to_out_draft.include_body_history     IS 'Включить историю переписки в тело: TRUE=с цитатой, FALSE=только новый текст';
COMMENT ON COLUMN mail_to_out_draft.importance               IS '0=низкая, 1=обычная, 2=высокая (Outlook olImportance)';
COMMENT ON COLUMN mail_to_out_draft.sensitivity              IS '0=обычное, 1=личное, 2=приватное, 3=конфиденциально (Outlook olSensitivity)';
COMMENT ON COLUMN mail_to_out_draft.voting_options           IS 'Опции голосования через ; (Outlook VotingOptions). Пример: "Да; Нет; Возможно;"';
COMMENT ON COLUMN mail_to_out_draft.deferred_delivery_time   IS 'Отложенная отправка (применяется при Send, не при Save в черновики)';
COMMENT ON COLUMN mail_to_out_draft.status                   IS 'pending, processing, done, error';
