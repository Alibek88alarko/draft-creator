"""
Цикл обработки очереди mail_to_out_draft с заданным интервалом.
Аналог sync_loop.py родительского проекта.
"""
import sys
import os
import time
import logging

# Родительская папка для импортов и .env
_parent = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _parent not in sys.path:
    sys.path.insert(0, _parent)

from dotenv import load_dotenv
load_dotenv(dotenv_path=os.path.join(_parent, '.env'))

# Логирование
log_dir = os.path.join(_parent, 'draft_creator')
os.makedirs(log_dir, exist_ok=True)
log_file = os.path.join(log_dir, 'draft_loop.log')

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(log_file, encoding='utf-8'),
        logging.StreamHandler(sys.stdout),
    ]
)
logger = logging.getLogger(__name__)

# Интервал в минутах (из .env или по умолчанию 5)
LOOP_INTERVAL_MINUTES = int(os.getenv('DRAFT_LOOP_INTERVAL_MINUTES', '5'))


def run_once():
    """Один проход обработки очереди."""
    from draft_creator.draft_creator import DraftCreator

    supabase_url = os.getenv('SUPABASE_URL')
    supabase_key = os.getenv('SUPABASE_SERVICE_KEY')

    if not supabase_url or not supabase_key:
        logger.error("❌ Не заданы SUPABASE_URL или SUPABASE_SERVICE_KEY в .env")
        return 0

    creator = DraftCreator(supabase_url, supabase_key)
    try:
        return creator.run()
    finally:
        creator.close()


def main_loop():
    """Основной цикл с периодической обработкой."""
    from datetime import datetime

    logger.info("=" * 60)
    logger.info("DRAFT CREATOR — цикл обработки очереди")
    logger.info(f"⏱️  Интервал: каждые {LOOP_INTERVAL_MINUTES} минут")
    logger.info(f"📝 Лог: {log_file}")
    logger.info("-" * 60)

    while True:
        try:
            logger.info(f"🔄 Начало прохода — {datetime.now()}")
            count = run_once()
            logger.info(f"✅ Обработано: {count} черновиков")
            logger.info(f"⏳ Следующий проход через {LOOP_INTERVAL_MINUTES} мин. (Ctrl+C для остановки)")
            logger.info("")

            time.sleep(LOOP_INTERVAL_MINUTES * 60)

        except KeyboardInterrupt:
            logger.info("\n⛔ Остановка по запросу пользователя")
            break
        except Exception as e:
            logger.error(f"❌ Ошибка: {e}", exc_info=True)
            logger.info("⏳ Повтор через 1 минуту...")
            time.sleep(60)


if __name__ == "__main__":
    main_loop()
