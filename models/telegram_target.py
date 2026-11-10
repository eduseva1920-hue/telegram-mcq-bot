"""
models.telegram_target — Telegram Chat Targets
================================================
Each row represents a Telegram channel, group, or supergroup where the
bot will post quiz polls.

Verification levels::

    0 — unverified
    1 — bot token OK (getMe passed)
    2 — chat access OK (getChat passed)
    3 — full access OK (test message sent + deleted)
"""

from datetime import datetime, timezone

from models import db


class TelegramTarget(db.Model):
    """A Telegram chat (channel / group / supergroup) target."""

    __tablename__ = "telegram_targets"

    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    bot_config_id = db.Column(
        db.Integer,
        db.ForeignKey("telegram_bot_configs.id"),
        nullable=False,
    )
    chat_id = db.Column(db.String(50), nullable=False)
    chat_title = db.Column(db.String(200), nullable=True)
    chat_type = db.Column(db.String(20), nullable=True)  # channel/group/supergroup
    institute_id = db.Column(db.String(50), nullable=True)

    # 0=unverified  1=token_ok  2=access_ok  3=post_ok
    verification_status = db.Column(db.Integer, nullable=False, default=0)
    verification_message = db.Column(db.String(500), nullable=True)
    last_verified_at = db.Column(db.DateTime, nullable=True)

    is_active = db.Column(db.Boolean, default=True)
    created_at = db.Column(
        db.DateTime, nullable=False, default=lambda: datetime.now(timezone.utc)
    )

    # ── Relationships ──────────────────────────────────────────
    bot_config = db.relationship(
        "TelegramBotConfig", back_populates="targets"
    )

    def to_dict(self):
        """Serialise to a plain dict suitable for JSON responses."""
        return {
            "id": self.id,
            "bot_config_id": self.bot_config_id,
            "chat_id": self.chat_id,
            "chat_title": self.chat_title,
            "chat_type": self.chat_type,
            "institute_id": self.institute_id,
            "verification_status": self.verification_status,
            "verification_message": self.verification_message,
            "last_verified_at": (
                self.last_verified_at.isoformat()
                if self.last_verified_at
                else None
            ),
            "is_active": self.is_active,
            "created_at": (
                self.created_at.isoformat() if self.created_at else None
            ),
        }

    def __repr__(self):
        return (
            f"<TelegramTarget id={self.id} chat_id={self.chat_id!r} "
            f"verified={self.verification_status}>"
        )
