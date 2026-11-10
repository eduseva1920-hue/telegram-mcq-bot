"""
models.telegram_post_log — Posting Audit Log
==============================================
One log row per actual Telegram API call attempt (success or failure).
Denormalized ``question_id`` and ``target_id`` allow direct querying
without joining through the queue table.
"""

from datetime import datetime, timezone

from models import db


class TelegramPostLog(db.Model):
    """Immutable audit log entry for a single Telegram API call."""

    __tablename__ = "telegram_post_logs"

    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    queue_id = db.Column(
        db.Integer,
        db.ForeignKey("mcq_post_queue.id"),
        nullable=False,
    )
    question_id = db.Column(
        db.Integer,
        db.ForeignKey("mcq_questions.id"),
        nullable=False,
    )  # denormalized
    target_id = db.Column(
        db.Integer,
        db.ForeignKey("telegram_targets.id"),
        nullable=False,
    )  # denormalized
    telegram_message_id = db.Column(db.String(50), nullable=True)
    telegram_poll_id = db.Column(db.String(50), nullable=True)
    status = db.Column(
        db.String(20), nullable=False
    )  # success / failed / timeout
    error_message = db.Column(db.Text, nullable=True)
    http_status_code = db.Column(db.Integer, nullable=True)
    raw_response = db.Column(db.Text, nullable=True)
    posted_at = db.Column(
        db.DateTime, nullable=False, default=lambda: datetime.now(timezone.utc)
    )

    # ── Relationships ──────────────────────────────────────────
    queue_entry = db.relationship(
        "MCQPostQueue", back_populates="logs"
    )

    def to_dict(self):
        """Serialise to a plain dict suitable for JSON responses."""
        return {
            "id": self.id,
            "queue_id": self.queue_id,
            "question_id": self.question_id,
            "target_id": self.target_id,
            "telegram_message_id": self.telegram_message_id,
            "telegram_poll_id": self.telegram_poll_id,
            "status": self.status,
            "error_message": self.error_message,
            "http_status_code": self.http_status_code,
            "raw_response": self.raw_response,
            "posted_at": (
                self.posted_at.isoformat() if self.posted_at else None
            ),
        }

    def __repr__(self):
        return (
            f"<TelegramPostLog id={self.id} queue={self.queue_id} "
            f"status={self.status!r}>"
        )
