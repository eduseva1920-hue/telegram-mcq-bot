"""
models.telegram_config — Telegram Bot Configuration
=====================================================
Stores the primary bot configuration (token env key, name, active flag).
Each row represents one bot instance; future multi-tenant support via
``institute_id``.
"""

from datetime import datetime, timezone

from models import db


class TelegramBotConfig(db.Model):
    """Persistent configuration for a single Telegram bot instance."""

    __tablename__ = "telegram_bot_configs"

    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    bot_name = db.Column(
        db.String(100), nullable=False, default="EduSeva Bot"
    )
    bot_token_env_key = db.Column(
        db.String(50), nullable=False, default="TELEGRAM_BOT_TOKEN"
    )
    institute_id = db.Column(db.String(50), nullable=True)
    is_active = db.Column(db.Boolean, default=True)
    created_at = db.Column(
        db.DateTime, nullable=False, default=lambda: datetime.now(timezone.utc)
    )
    updated_at = db.Column(
        db.DateTime,
        nullable=False,
        default=lambda: datetime.now(timezone.utc),
        onupdate=lambda: datetime.now(timezone.utc),
    )

    # ── Relationships ──────────────────────────────────────────
    targets = db.relationship(
        "TelegramTarget",
        back_populates="bot_config",
        lazy="dynamic",
    )
    scheduler_settings = db.relationship(
        "SchedulerSettings",
        back_populates="bot_config",
        uselist=False,
    )

    def to_dict(self):
        """Serialise to a plain dict suitable for JSON responses."""
        return {
            "id": self.id,
            "bot_name": self.bot_name,
            "bot_token_env_key": self.bot_token_env_key,
            "institute_id": self.institute_id,
            "is_active": self.is_active,
            "created_at": self.created_at.isoformat() if self.created_at else None,
            "updated_at": self.updated_at.isoformat() if self.updated_at else None,
        }

    def __repr__(self):
        return (
            f"<TelegramBotConfig id={self.id} "
            f"name={self.bot_name!r} active={self.is_active}>"
        )
