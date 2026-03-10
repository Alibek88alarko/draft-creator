"""
Модуль создания черновиков в Outlook из очереди mail_to_out_draft.
Читает pending-записи из Supabase, создаёт черновики через Outlook COM.
"""
import sys
import os
import logging
import tempfile
from datetime import datetime
from typing import Optional, Any

# Добавляем родительскую папку в path для импорта outlook_connector
_parent = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _parent not in sys.path:
    sys.path.insert(0, _parent)

import requests
import pytz
from dotenv import load_dotenv

load_dotenv(dotenv_path=os.path.join(_parent, '.env'))

from outlook_connector import OutlookConnector

logger = logging.getLogger(__name__)

# Константы Outlook
OL_MAIL_ITEM = 0
OL_FOLDER_INBOX = 6
OL_FOLDER_SENT = 5
OL_FOLDER_DRAFTS = 16


class DraftCreator:
    """Создание черновиков Outlook из очереди mail_to_out_draft."""

    def __init__(self, supabase_url: str, supabase_key: str):
        self.url = supabase_url.rstrip('/')
        self.headers = {
            'apikey': supabase_key,
            'Authorization': f'Bearer {supabase_key}',
            'Content-Type': 'application/json',
            'Prefer': 'return=representation',
        }
        self.outlook: Optional[OutlookConnector] = None

    def fetch_pending_drafts(self) -> list[dict]:
        """Получить записи со статусом pending, отсортированные по created_at."""
        try:
            resp = requests.get(
                f'{self.url}/rest/v1/mail_to_out_draft',
                headers=self.headers,
                params={
                    'status': 'eq.pending',
                    'order': 'created_at.asc',
                    'select': '*',
                },
                timeout=30,
            )
            if resp.status_code != 200:
                logger.error(f"Ошибка запроса pending: {resp.status_code} - {resp.text}")
                return []
            return resp.json() or []
        except Exception as e:
            logger.error(f"Ошибка fetch_pending_drafts: {e}")
            return []

    def set_status_processing(self, draft_id: int) -> bool:
        """Установить статус processing (захват задачи)."""
        try:
            resp = requests.patch(
                f'{self.url}/rest/v1/mail_to_out_draft',
                headers=self.headers,
                params={'id': f'eq.{draft_id}'},
                json={'status': 'processing'},
                timeout=10,
            )
            return resp.status_code in (200, 204)
        except Exception as e:
            logger.error(f"Ошибка set_status_processing: {e}")
            return False

    def set_status_done(self, draft_id: int) -> bool:
        """Установить статус done и processed_at."""
        try:
            now = datetime.now(pytz.utc).isoformat()
            resp = requests.patch(
                f'{self.url}/rest/v1/mail_to_out_draft',
                headers=self.headers,
                params={'id': f'eq.{draft_id}'},
                json={'status': 'done', 'processed_at': now, 'updated_at': now},
                timeout=10,
            )
            return resp.status_code in (200, 204)
        except Exception as e:
            logger.error(f"Ошибка set_status_done: {e}")
            return False

    def set_status_error(self, draft_id: int, error_message: str) -> bool:
        """Установить статус error и текст ошибки."""
        try:
            now = datetime.now(pytz.utc).isoformat()
            resp = requests.patch(
                f'{self.url}/rest/v1/mail_to_out_draft',
                headers=self.headers,
                params={'id': f'eq.{draft_id}'},
                json={
                    'status': 'error',
                    'error_message': error_message[:1000] if error_message else None,
                    'updated_at': now,
                },
                timeout=10,
            )
            return resp.status_code in (200, 204)
        except Exception as e:
            logger.error(f"Ошибка set_status_error: {e}")
            return False

    def get_email_message_id(self, email_id: int) -> Optional[str]:
        """Получить message_id (EntryID) из emails по id."""
        try:
            resp = requests.get(
                f'{self.url}/rest/v1/emails',
                headers=self.headers,
                params={'id': f'eq.{email_id}', 'select': 'message_id'},
                timeout=10,
            )
            if resp.status_code == 200 and resp.json():
                return resp.json()[0].get('message_id')
        except Exception as e:
            logger.warning(f"Ошибка get_email_message_id: {e}")
        return None

    def _ensure_outlook(self) -> OutlookConnector:
        if self.outlook is None:
            self.outlook = OutlookConnector()
        return self.outlook

    def find_original_mail_in_outlook(self, record: dict) -> Any:
        """
        Найти оригинальное письмо в Outlook (3-уровневая стратегия).
        Возвращает MailItem или None.
        """
        outlook = self._ensure_outlook()
        namespace = outlook.namespace

        # Уровень 1: GetItemFromID(original_message_id)
        msg_id = record.get('original_message_id')
        if msg_id:
            try:
                item = namespace.GetItemFromID(msg_id)
                if item and hasattr(item, 'Reply'):
                    logger.info(f"  [Уровень 1] Найдено по EntryID")
                    return item
            except Exception as e:
                logger.debug(f"  [Уровень 1] GetItemFromID не сработал: {e}")

        # Уровень 2: взять message_id из emails
        email_id = record.get('original_email_id')
        if email_id:
            fresh_msg_id = self.get_email_message_id(email_id)
            if fresh_msg_id and fresh_msg_id != msg_id:
                try:
                    item = namespace.GetItemFromID(fresh_msg_id)
                    if item and hasattr(item, 'Reply'):
                        logger.info(f"  [Уровень 2] Найдено по emails.message_id")
                        return item
                except Exception as e:
                    logger.debug(f"  [Уровень 2] GetItemFromID не сработал: {e}")

        # Уровень 3: поиск по папкам (conversation_id, received_time, sender)
        conv_id = record.get('original_conversation_id')
        recv_time = record.get('original_received_time')
        sender = (record.get('original_sender_email') or '').lower()
        subject = record.get('original_subject') or ''

        if not conv_id:
            return None

        # Парсим received_time если строка
        target_dt = None
        if recv_time:
            if isinstance(recv_time, str):
                try:
                    target_dt = datetime.fromisoformat(recv_time.replace('Z', '+00:00'))
                except Exception:
                    pass
            elif isinstance(recv_time, datetime):
                target_dt = recv_time

        # Папки для поиска: Inbox, Sent, Drafts и их подпапки
        folders_to_search = []
        for folder_type in (OL_FOLDER_INBOX, OL_FOLDER_SENT, OL_FOLDER_DRAFTS):
            try:
                root = namespace.GetDefaultFolder(folder_type)
                folders_to_search.extend(outlook.get_all_folders(root))
            except Exception as e:
                logger.debug(f"  Ошибка получения папки {folder_type}: {e}")

        for folder in folders_to_search:
            try:
                items = folder.Items
                for i in range(1, min(items.Count + 1, 5000)):  # лимит на случай огромной папки
                    try:
                        item = items.Item(i)
                        if not hasattr(item, 'ConversationID'):
                            continue
                        if item.ConversationID != conv_id:
                            continue
                        # Уточнение по времени (допуск ±1 мин)
                        if target_dt and hasattr(item, 'ReceivedTime'):
                            rt = item.ReceivedTime
                            if rt:
                                if rt.tzinfo is None:
                                    rt = pytz.utc.localize(rt)
                                diff = abs((rt - target_dt).total_seconds())
                                if diff > 120:  # 2 минуты
                                    continue
                        # Уточнение по отправителю
                        if sender:
                            se = (getattr(item, 'SenderEmailAddress', None) or '').lower()
                            if se and sender not in se and se not in sender:
                                continue
                        logger.info(f"  [Уровень 3] Найдено в папке {folder.Name}")
                        return item
                    except Exception:
                        continue
            except Exception as e:
                logger.debug(f"  [Уровень 3] Ошибка папки {folder.Name}: {e}")
                continue

        return None

    def _format_recipients(self, recipients: list) -> str:
        """Преобразовать JSONB получателей в строку для To/CC/BCC."""
        if not recipients:
            return ''
        parts = []
        for r in recipients:
            email = r.get('email', '').strip()
            name = (r.get('name') or '').strip()
            if email:
                if name:
                    parts.append(f'"{name}" <{email}>')
                else:
                    parts.append(email)
        return '; '.join(parts)

    def _add_attachments(self, mail_item, attachments: list) -> None:
        """Добавить вложения к письму."""
        if not attachments:
            return
        for att in attachments:
            try:
                if att.get('path'):
                    path = att['path']
                    if os.path.isfile(path):
                        mail_item.Attachments.Add(path)
                        logger.debug(f"  Вложение добавлено: {path}")
                    else:
                        logger.warning(f"  Файл не найден: {path}")
                elif att.get('storage_bucket') and att.get('storage_path'):
                    tmp_path = self._download_from_storage(
                        att['storage_bucket'],
                        att['storage_path'],
                        att.get('name', 'attachment'),
                    )
                    if tmp_path:
                        mail_item.Attachments.Add(tmp_path)
                        try:
                            os.remove(tmp_path)
                        except Exception:
                            pass
            except Exception as e:
                logger.warning(f"  Ошибка добавления вложения: {e}")

    def _download_from_storage(self, bucket: str, path: str, filename: str) -> Optional[str]:
        """Скачать файл из Supabase Storage во временный файл."""
        try:
            url = f'{self.url}/storage/v1/object/public/{bucket}/{path}'
            resp = requests.get(url, timeout=60)
            if resp.status_code != 200:
                # Попробуем с авторизацией
                url = f'{self.url}/storage/v1/object/{bucket}/{path}'
                resp = requests.get(url, headers=self.headers, timeout=60)
            if resp.status_code != 200:
                logger.warning(f"  Не удалось скачать из Storage: {resp.status_code}")
                return None
            suffix = os.path.splitext(filename)[1] or '.bin'
            fd, tmp = tempfile.mkstemp(suffix=suffix)
            os.write(fd, resp.content)
            os.close(fd)
            return tmp
        except Exception as e:
            logger.warning(f"  Ошибка загрузки из Storage: {e}")
            return None

    def _apply_mail_options(self, mail_item, record: dict) -> None:
        """Применить параметры Outlook к письму."""
        if record.get('importance') is not None:
            mail_item.Importance = int(record['importance'])
        if record.get('sensitivity') is not None:
            mail_item.Sensitivity = int(record['sensitivity'])
        if record.get('categories'):
            mail_item.Categories = str(record['categories'])
        if record.get('read_receipt') is True:
            mail_item.ReadReceiptRequested = True
        if record.get('delivery_receipt') is True:
            mail_item.OriginatorDeliveryReportRequested = True
        if record.get('voting_options'):
            mail_item.VotingOptions = str(record['voting_options'])
        if record.get('deferred_delivery_time'):
            try:
                dt = record['deferred_delivery_time']
                if isinstance(dt, str):
                    dt = datetime.fromisoformat(dt.replace('Z', '+00:00'))
                mail_item.DeferredDeliveryTime = dt
            except Exception:
                pass
        if record.get('sent_on_behalf_of'):
            mail_item.SentOnBehalfOfName = str(record['sent_on_behalf_of'])

    def create_draft_new(self, record: dict) -> bool:
        """Создать черновик нового письма."""
        outlook = self._ensure_outlook()
        mail = outlook.outlook.CreateItem(OL_MAIL_ITEM)

        mail.Subject = record.get('subject') or ''
        if record.get('body_html'):
            mail.HTMLBody = record['body_html']
        elif record.get('body_text'):
            mail.Body = record['body_text']

        to_str = self._format_recipients(record.get('recipients_to') or [])
        cc_str = self._format_recipients(record.get('recipients_cc') or [])
        bcc_str = self._format_recipients(record.get('recipients_bcc') or [])
        if to_str:
            mail.To = to_str
        if cc_str:
            mail.CC = cc_str
        if bcc_str:
            mail.BCC = bcc_str

        self._apply_mail_options(mail, record)
        self._add_attachments(mail, record.get('attachments') or [])

        mail.Save()
        return True

    def create_draft_reply(self, record: dict) -> bool:
        """Создать черновик ответа (reply / reply_all / forward)."""
        original = self.find_original_mail_in_outlook(record)
        if not original:
            raise RuntimeError("Письмо не найдено в Outlook (все 3 уровня поиска не сработали)")

        draft_type = (record.get('draft_type') or 'reply').lower()
        if draft_type == 'reply':
            draft = original.Reply()
        elif draft_type == 'reply_all':
            draft = original.ReplyAll()
        elif draft_type == 'forward':
            draft = original.Forward()
        else:
            draft = original.Reply()

        # Тема письма: Outlook автоматически сохраняет исходную тему с префиксом Re:/Fwd:
        # Не перезаписываем draft.Subject — оставляем как задал Outlook

        body_new = record.get('body_html') or record.get('body_text') or ''
        include_history = record.get('include_body_history', True)

        if include_history:
            draft.HTMLBody = body_new + (draft.HTMLBody or '')
        else:
            draft.HTMLBody = body_new

        # Для forward нужно указать получателей
        to_str = self._format_recipients(record.get('recipients_to') or [])
        cc_str = self._format_recipients(record.get('recipients_cc') or [])
        bcc_str = self._format_recipients(record.get('recipients_bcc') or [])
        if to_str:
            draft.To = to_str
        if cc_str:
            draft.CC = cc_str
        if bcc_str:
            draft.BCC = bcc_str

        self._apply_mail_options(draft, record)
        self._add_attachments(draft, record.get('attachments') or [])

        draft.Save()
        return True

    def process_one(self, record: dict) -> bool:
        """Обработать одну запись. Возвращает True при успехе."""
        draft_id = record['id']
        draft_type = (record.get('draft_type') or 'new').lower()

        if not self.set_status_processing(draft_id):
            logger.warning(f"Не удалось установить processing для id={draft_id}")
            return False

        try:
            if draft_type == 'new':
                self.create_draft_new(record)
            else:
                self.create_draft_reply(record)

            self.set_status_done(draft_id)
            logger.info(f"  [OK] Черновик создан: id={draft_id}, type={draft_type}")
            return True

        except Exception as e:
            err = str(e)
            logger.error(f"  [ERR] Ошибка id={draft_id}: {err}")
            self.set_status_error(draft_id, err)
            return False

    def run(self) -> int:
        """
        Запустить обработку очереди.
        Возвращает количество успешно обработанных записей.
        """
        pending = self.fetch_pending_drafts()
        if not pending:
            logger.info("Нет pending-записей в mail_to_out_draft")
            return 0

        logger.info(f"Найдено pending-записей: {len(pending)}")
        success = 0

        for record in pending:
            try:
                if self.process_one(record):
                    success += 1
            except Exception as e:
                logger.error(f"Критическая ошибка при обработке id={record.get('id')}: {e}")
                self.set_status_error(record['id'], str(e))

        return success

    def close(self) -> None:
        """Закрыть соединения."""
        if self.outlook:
            self.outlook.close()
            self.outlook = None
