"""
Однократный запуск обработки очереди mail_to_out_draft.
Обрабатывает все pending-записи и завершает работу.
"""
import sys
import os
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
log_file = os.path.join(log_dir, 'draft_creator.log')

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(log_file, encoding='utf-8'),
        logging.StreamHandler(sys.stdout),
    ]
)
logger = logging.getLogger(__name__)


def main():
    """Однократная обработка очереди."""
    import os as _os
    supabase_url = _os.getenv('SUPABASE_URL')
    supabase_key = _os.getenv('SUPABASE_SERVICE_KEY')

    if not supabase_url or not supabase_key:
        logger.error("❌ Не заданы SUPABASE_URL или SUPABASE_SERVICE_KEY в .env")
        sys.exit(1)

    logger.info("=" * 60)
    logger.info("DRAFT CREATOR — однократный запуск")
    logger.info("=" * 60)

    from draft_creator.draft_creator import DraftCreator

    creator = DraftCreator(supabase_url, supabase_key)
    try:
        count = creator.run()
        logger.info(f"Обработано успешно: {count} черновиков")
    finally:
        creator.close()

    logger.info("=" * 60)
    logger.info("Завершено")
    logger.info("=" * 60)


if __name__ == "__main__":
    main()
