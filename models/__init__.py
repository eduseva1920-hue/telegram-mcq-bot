from flask_sqlalchemy import SQLAlchemy

db = SQLAlchemy()

# Import models AFTER defining db to avoid circular imports
from .mcq_batch import MCQImportBatch
from .mcq_post_queue import MCQPostQueue
from .mcq_question import MCQQuestion
from .telegram_config import TelegramBotConfig
from .telegram_post_log import TelegramPostLog
from .telegram_target import TelegramTarget
