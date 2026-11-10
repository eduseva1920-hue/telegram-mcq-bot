"""
models.mcq_post_queue — Production-Hardened Posting Queue
==========================================================
Each row represents a single "post this question to that target" job.

Lifecycle::

    pending → sending → sent      (happy path)
    pending → sending → failed    (Telegram error)
    failed  → retry_pending → sending → sent  (auto-retry)
    any     → cancelled           (user cancellation)

Lock protocol
-------------
Before a worker processes a row it **acquires a lock** by writing a
UUID ``lock_token`` and ``locked_at`` timestamp.  If the worker
crashes, ``recover_stale_locks()`` in the scheduler service will reset
rows that have been locked for more than 5 minutes.
"""

from datetime import datetime, timedelta, timezone

from models import db


class MCQPostQueue(db.Model):
    """Queue entry: one question × one target = one posting job."""

    __tablename__ = "mcq_post_queue"

    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    question_id = db.Column(
        db.Integer,
        db.ForeignKey("mcq_questions.id"),
        nullable=False,
    )
    target_id = db.Column(
        db.Integer,
        db.ForeignKey("telegram_targets.id"),
        nullable=False,
    )
    batch_id = db.Column(
        db.Integer,
        db.ForeignKey("mcq_import_batches.id"),
        nullable=False,
    )  # denormalized for quick batch-level queries

    # ── Status lifecycle ───────────────────────────────────────
    status = db.Column(
        db.String(20), default="pending"
    )  # pending / scheduled / sending / sent / failed / retry_pending / cancelled

    scheduled_for = db.Column(db.DateTime, nullable=True)
    priority = db.Column(db.Integer, default=0)

    # ── Retry tracking ─────────────────────────────────────────
    retry_count = db.Column(db.Integer, default=0)
    failure_reason = db.Column(db.Text, nullable=True)

    # ── Lock fields (crash recovery) ──────────────────────────
    lock_token = db.Column(db.String(36), nullable=True)  # UUID v4
    locked_at = db.Column(db.DateTime, nullable=True)
    lock_expires_at = db.Column(db.DateTime, nullable=True)

    # ── Timestamps ─────────────────────────────────────────────
    last_attempted_at = db.Column(db.DateTime, nullable=True)
    next_retry_at = db.Column(db.DateTime, nullable=True)
    sent_at = db.Column(db.DateTime, nullable=True)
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
    question = db.relationship("MCQQuestion")
    target = db.relationship("TelegramTarget")
    logs = db.relationship(
        "TelegramPostLog",
        back_populates="queue_entry",
        lazy="dynamic",
    )

    # ── Lock helpers ───────────────────────────────────────────

    def acquire_lock(self, token: str, ttl_minutes: int = 5) -> bool:
        """Attempt to acquire an exclusive processing lock.

        Parameters
        ----------
        token : str
            A UUID string identifying this worker run.
        ttl_minutes : int
            How long the lock is valid before it becomes stale.

        Returns
        -------
        bool
            ``True`` if the lock was successfully acquired (row was
            unlocked), ``False`` if the row is already locked.
        """
        now = datetime.now(timezone.utc)

        # Already locked by someone and not expired → refuse
        if self.lock_token and self.lock_expires_at and self.lock_expires_at > now:
            return False

        self.lock_token = token
        self.locked_at = now
        self.lock_expires_at = now + timedelta(minutes=ttl_minutes)
        self.status = "sending"
        self.last_attempted_at = now
        return True

    def release_lock(self):
        """Release the processing lock (called after success or final failure)."""
        self.lock_token = None
        self.locked_at = None
        self.lock_expires_at = None

    def to_dict(self):
        """Serialise to a plain dict suitable for JSON responses."""
        return {
            "id": self.id,
            "question_id": self.question_id,
            "target_id": self.target_id,
            "batch_id": self.batch_id,
            "status": self.status,
            "scheduled_for": (
                self.scheduled_for.isoformat() if self.scheduled_for else None
            ),
            "priority": self.priority,
            "retry_count": self.retry_count,
            "failure_reason": self.failure_reason,
            "lock_token": self.lock_token,
            "locked_at": (
                self.locked_at.isoformat() if self.locked_at else None
            ),
            "lock_expires_at": (
                self.lock_expires_at.isoformat()
                if self.lock_expires_at
                else None
            ),
            "last_attempted_at": (
                self.last_attempted_at.isoformat()
                if self.last_attempted_at
                else None
            ),
            "next_retry_at": (
                self.next_retry_at.isoformat()
                if self.next_retry_at
                else None
            ),
            "sent_at": (
                self.sent_at.isoformat() if self.sent_at else None
            ),
            "created_at": (
                self.created_at.isoformat() if self.created_at else None
            ),
            "updated_at": (
                self.updated_at.isoformat() if self.updated_at else None
            ),
        }

    def __repr__(self):
        return (
            f"<MCQPostQueue id={self.id} q={self.question_id} "
            f"t={self.target_id} status={self.status!r}>"
        )
