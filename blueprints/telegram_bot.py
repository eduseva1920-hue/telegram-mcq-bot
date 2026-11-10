"""
blueprints.telegram_bot — Telegram MCQ Bot Routes
===================================================
Flask blueprint providing page routes and JSON API endpoints for the
Telegram MCQ Bot module.

URL prefix: ``/telegram`` (set in ``app.py``)
"""

import json
import logging
import time
import uuid
from datetime import datetime, timezone

from flask import Blueprint, jsonify, render_template, request

log = logging.getLogger("eduseva.telegram")

telegram_bot_bp = Blueprint("telegram_bot", __name__)


# ═══════════════════════════════════════════════════════════════════
#  PAGE ROUTES
# ═══════════════════════════════════════════════════════════════════

@telegram_bot_bp.route("/")
@telegram_bot_bp.route("")
def index():
    """Main MCQ import, preview, and posting page."""
    return render_template("telegram_bot.html", active_page="telegram_bot")


@telegram_bot_bp.route("/logs")
def logs_page():
    """Posting history and logs page."""
    return render_template("telegram_logs.html", active_page="telegram_bot")


@telegram_bot_bp.route("/settings")
def settings_page():
    """Bot configuration, targets, and scheduler settings."""
    return render_template("telegram_settings.html", active_page="telegram_bot")


# ═══════════════════════════════════════════════════════════════════
#  PARSE & BATCH API
# ═══════════════════════════════════════════════════════════════════

def _save_parsed_batch(result: dict, source_type: str = "paste", source_filename: "str | None" = None, raw_input: "str | None" = None):
    """Persist a parsed result dict into MCQImportBatch + MCQQuestion rows."""
    from models import db
    from models.mcq_batch import MCQImportBatch
    from models.mcq_question import MCQQuestion

    batch = MCQImportBatch(
        source_type=source_type,
        source_filename=source_filename,
        raw_input=raw_input,
        total_parsed=result["stats"]["total"],
        total_valid=result["stats"]["valid"],
        total_invalid=result["stats"]["invalid"],
        status="parsed",
    )
    db.session.add(batch)
    db.session.flush()  # get batch.id

    for q_data in result["questions"]:
        q = MCQQuestion(
            batch_id=batch.id,
            sequence_no=q_data["sequence_no"],
            question_text=q_data.get("question_text", ""),
            reference=q_data.get("reference"),
            option_a=q_data.get("option_a", ""),
            option_b=q_data.get("option_b", ""),
            option_c=q_data.get("option_c", ""),
            option_d=q_data.get("option_d", ""),
            correct_answer=q_data.get("correct_answer", ""),
            correct_option_id=q_data.get("correct_option_id", -1),
            validation_status=q_data.get("validation_status", "invalid"),
            validation_errors=q_data.get("validation_errors"),
            is_approved=False,
        )
        db.session.add(q)

    db.session.commit()
    questions = [
        q.to_dict()
        for q in MCQQuestion.query.filter_by(batch_id=batch.id)
        .order_by(MCQQuestion.sequence_no)
        .all()
    ]
    return batch, questions


@telegram_bot_bp.route("/api/parse", methods=["POST"])
def api_parse():
    """Parse raw MCQ text, save batch + questions to DB, return JSON."""
    from models import db
    from services.mcq_parser import parse_mcq_text

    data = request.get_json(silent=True) or {}
    raw_text = data.get("raw_text", "").strip()

    if not raw_text:
        return jsonify({"error": "No text provided"}), 400

    try:
        result = parse_mcq_text(raw_text)
        batch, questions = _save_parsed_batch(
            result, source_type="paste", raw_input=raw_text
        )

        return jsonify({
            "batch_id": batch.id,
            "batch": batch.to_dict(),
            "questions": questions,
            "errors": result["errors"],
            "stats": result["stats"],
        })

    except Exception as e:
        db.session.rollback()
        log.error("[API] Parse error: %s", e)
        return jsonify({"error": str(e)}), 500


@telegram_bot_bp.route("/api/parse-file", methods=["POST"])
def api_parse_file():
    """Parse uploaded .docx (table or text), .md/.mdb/.txt/.json files into a batch."""
    import io
    import os
    import tempfile
    from werkzeug.utils import secure_filename
    from models import db
    from services.mcq_parser import parse_mcq_docx, parse_mcq_text, _finalize_parsed_blocks

    uploaded_files = request.files.getlist("files")
    if not uploaded_files or all(not f.filename for f in uploaded_files):
        single = request.files.get("file")
        if single and single.filename:
            uploaded_files = [single]
        else:
            return jsonify({"error": "No file uploaded"}), 400

    combined_blocks: list[dict] = []
    filenames: list[str] = []
    raw_audit_parts: list[str] = []
    primary_source_type = "file_upload"

    try:
        for f in uploaded_files:
            if not f or not f.filename:
                continue
            orig_name = f.filename
            filenames.append(orig_name)
            ext = os.path.splitext(orig_name)[1].lower()

            if ext in (".docx", ".doc"):
                primary_source_type = "docx_upload"
                file_bytes = f.read()
                if ext == ".doc":
                    # Convert legacy .doc via Word COM on Windows if available
                    tmp_dir = tempfile.mkdtemp()
                    tmp_doc = os.path.join(tmp_dir, secure_filename(orig_name))
                    with open(tmp_doc, "wb") as wf:
                        wf.write(file_bytes)
                    try:
                        from blueprints.table_to_mcq import convert_doc_to_docx_if_needed
                        converted_path = convert_doc_to_docx_if_needed(tmp_doc)
                        parsed = parse_mcq_docx(converted_path)
                    finally:
                        import shutil
                        shutil.rmtree(tmp_dir, ignore_errors=True)
                else:
                    parsed = parse_mcq_docx(io.BytesIO(file_bytes))

                for q in parsed.get("questions", []):
                    combined_blocks.append({
                        "question_text": q.get("question_text", ""),
                        "reference": q.get("reference"),
                        "option_a": q.get("option_a", ""),
                        "option_b": q.get("option_b", ""),
                        "option_c": q.get("option_c", ""),
                        "option_d": q.get("option_d", ""),
                        "correct_answer": q.get("correct_answer", ""),
                    })
                raw_audit_parts.append(f"[DOCX File: {orig_name} — {len(parsed.get('questions', []))} MCQs]")

            elif ext in (".md", ".markdown", ".mdb", ".txt", ".json"):
                primary_source_type = "md_upload" if ext in (".md", ".markdown", ".mdb") else "txt_upload"
                raw_bytes = f.read()
                try:
                    content = raw_bytes.decode("utf-8-sig")
                except UnicodeDecodeError:
                    content = raw_bytes.decode("cp1252", errors="ignore")

                parsed = parse_mcq_text(content)
                for q in parsed.get("questions", []):
                    combined_blocks.append({
                        "question_text": q.get("question_text", ""),
                        "reference": q.get("reference"),
                        "option_a": q.get("option_a", ""),
                        "option_b": q.get("option_b", ""),
                        "option_c": q.get("option_c", ""),
                        "option_d": q.get("option_d", ""),
                        "correct_answer": q.get("correct_answer", ""),
                    })
                raw_audit_parts.append(f"--- {orig_name} ---\n{content}")
            else:
                return jsonify({
                    "error": f"Unsupported file format '{ext}'. Upload .docx, .md, .mdb, .txt, or .json"
                }), 400

        if not combined_blocks:
            return jsonify({"error": "No MCQs found in the uploaded file(s). Please check the table or tag format."}), 400

        final_result = _finalize_parsed_blocks(combined_blocks)
        source_filename_str = ", ".join(filenames)[:255]
        raw_input_str = "\n\n".join(raw_audit_parts)

        batch, questions = _save_parsed_batch(
            final_result,
            source_type=primary_source_type,
            source_filename=source_filename_str,
            raw_input=raw_input_str,
        )

        return jsonify({
            "batch_id": batch.id,
            "batch": batch.to_dict(),
            "questions": questions,
            "errors": final_result["errors"],
            "stats": final_result["stats"],
            "filenames": filenames,
        })

    except Exception as e:
        db.session.rollback()
        log.error("[API] File parse error: %s", e)
        return jsonify({"error": f"Failed to parse uploaded file: {e}"}), 500


@telegram_bot_bp.route("/api/batch/<int:batch_id>")
def api_get_batch(batch_id):
    """Fetch a saved batch with all its questions."""
    from models.mcq_batch import MCQImportBatch
    from models.mcq_question import MCQQuestion

    batch = MCQImportBatch.query.get(batch_id)
    if not batch:
        return jsonify({"error": "Batch not found"}), 404

    questions = [q.to_dict() for q in MCQQuestion.query.filter_by(batch_id=batch.id).order_by(MCQQuestion.sequence_no).all()]

    return jsonify({"batch": batch.to_dict(), "questions": questions})


@telegram_bot_bp.route("/api/batches")
def api_list_batches():
    """List recent batches (last 10, non-archived)."""
    from models.mcq_batch import MCQImportBatch

    batches = MCQImportBatch.query.filter(
        MCQImportBatch.status != "archived"
    ).order_by(MCQImportBatch.created_at.desc()).limit(10).all()

    return jsonify({"batches": [b.to_dict() for b in batches]})


@telegram_bot_bp.route("/api/questions/<int:question_id>", methods=["PATCH"])
def api_update_question(question_id):
    """Inline-edit a single question, re-validate after update."""
    from models import db
    from models.mcq_question import MCQQuestion
    from services.mcq_parser import validate_mcq_block, ANSWER_MAP
    import json as _json

    q = MCQQuestion.query.get(question_id)
    if not q:
        return jsonify({"error": "Question not found"}), 404

    data = request.get_json(silent=True) or {}
    editable = ["question_text", "reference", "option_a", "option_b",
                "option_c", "option_d", "correct_answer"]

    try:
        for field in editable:
            if field in data:
                setattr(q, field, data[field])

        # Re-map answer
        if "correct_answer" in data:
            q.correct_option_id = ANSWER_MAP.get(q.correct_answer.upper(), -1)

        # Re-validate
        block = {
            "question_text": q.question_text,
            "option_a": q.option_a, "option_b": q.option_b,
            "option_c": q.option_c, "option_d": q.option_d,
            "correct_answer": q.correct_answer,
        }
        errors = validate_mcq_block(block)
        q.validation_status = "invalid" if errors else "valid"
        q.validation_errors = _json.dumps(errors, ensure_ascii=False) if errors else None

        db.session.commit()
        return jsonify({"question": q.to_dict()})

    except Exception as e:
        db.session.rollback()
        return jsonify({"error": str(e)}), 500


@telegram_bot_bp.route("/api/questions/<int:question_id>", methods=["DELETE"])
def api_delete_question(question_id):
    """Delete a question from its batch and update batch counts."""
    from models import db
    from models.mcq_question import MCQQuestion
    from models.mcq_batch import MCQImportBatch

    q = MCQQuestion.query.get(question_id)
    if not q:
        return jsonify({"error": "Question not found"}), 404

    try:
        batch = MCQImportBatch.query.get(q.batch_id)
        db.session.delete(q)

        if batch:
            remaining = MCQQuestion.query.filter_by(batch_id=batch.id).all()
            # Counts will auto-update after delete commits, recalculate
            batch.total_parsed = len(remaining) - 1  # excluding the one being deleted
            batch.total_valid = sum(1 for r in remaining if r.id != q.id and r.validation_status in ("valid", "warning"))
            batch.total_invalid = sum(1 for r in remaining if r.id != q.id and r.validation_status == "invalid")

        db.session.commit()
        return jsonify({"ok": True})

    except Exception as e:
        db.session.rollback()
        return jsonify({"error": str(e)}), 500


@telegram_bot_bp.route("/api/batch/<int:batch_id>/approve", methods=["POST"])
def api_approve_batch(batch_id):
    """Approve a batch — mark valid questions as approved."""
    from models import db
    from models.mcq_batch import MCQImportBatch
    from models.mcq_question import MCQQuestion

    batch = MCQImportBatch.query.get(batch_id)
    if not batch:
        return jsonify({"error": "Batch not found"}), 404

    if batch.status not in ("parsed",):
        return jsonify({"error": f"Cannot approve batch in '{batch.status}' status"}), 400

    try:
        valid_questions = MCQQuestion.query.filter_by(
            batch_id=batch.id,
            validation_status="valid",
        ).all()
        # Also include warnings
        warning_questions = MCQQuestion.query.filter_by(
            batch_id=batch.id,
            validation_status="warning",
        ).all()

        approved_count = 0
        for q in valid_questions + warning_questions:
            q.is_approved = True
            approved_count += 1

        batch.status = "approved"
        db.session.commit()

        return jsonify({"ok": True, "approved_count": approved_count})

    except Exception as e:
        db.session.rollback()
        return jsonify({"error": str(e)}), 500


# ═══════════════════════════════════════════════════════════════════
#  POSTING API
# ═══════════════════════════════════════════════════════════════════

@telegram_bot_bp.route("/api/post-now", methods=["POST"])
def api_post_now():
    """Immediately post selected MCQs to Telegram."""
    from models import db
    from models.mcq_question import MCQQuestion
    from models.mcq_post_queue import MCQPostQueue
    from models.telegram_post_log import TelegramPostLog
    from models.telegram_target import TelegramTarget
    from models.telegram_config import TelegramBotConfig
    from services.telegram_service import send_quiz_poll, get_bot_token

    data = request.get_json(silent=True) or {}
    question_ids = data.get("question_ids", [])
    target_id = data.get("target_id")

    if not question_ids:
        return jsonify({"error": "No questions selected"}), 400
    if not target_id:
        return jsonify({"error": "No target selected"}), 400

    target = TelegramTarget.query.get(target_id)
    if not target or target.verification_status < 3:
        return jsonify({"error": "Target not fully verified (Level 3 required)"}), 400

    config = TelegramBotConfig.query.filter_by(is_active=True).first()
    if not config:
        return jsonify({"error": "No bot configuration found"}), 400

    bot_token = get_bot_token(config.bot_token_env_key)
    if not bot_token:
        return jsonify({"error": f"Bot token env var '{config.bot_token_env_key}' not set"}), 400

    results = []
    try:
        for qid in question_ids:
            question = MCQQuestion.query.get(qid)
            if not question or not question.is_approved:
                results.append({"question_id": qid, "status": "skipped", "error": "Not approved"})
                continue

            # Validate before posting
            if question.validation_status == "invalid":
                results.append({"question_id": qid, "status": "skipped", "error": "Invalid question"})
                continue

            # Check duplicate in queue
            existing = MCQPostQueue.query.filter(
                MCQPostQueue.question_id == qid,
                MCQPostQueue.target_id == target_id,
                MCQPostQueue.status.in_(["sent", "sending"]),
            ).first()
            if existing:
                results.append({"question_id": qid, "status": "skipped", "error": "Already sent"})
                continue

            # Create queue entry
            token = str(uuid.uuid4())
            queue_entry = MCQPostQueue(
                question_id=qid,
                target_id=target_id,
                batch_id=question.batch_id,
                status="sending",
                lock_token=token,
                locked_at=datetime.now(timezone.utc),
                lock_expires_at=datetime.now(timezone.utc),
                last_attempted_at=datetime.now(timezone.utc),
            )
            db.session.add(queue_entry)
            db.session.flush()

            # Send poll
            options = [question.option_a, question.option_b,
                       question.option_c, question.option_d]
            resp = send_quiz_poll(
                chat_id=target.chat_id,
                question=question.question_text,
                options=options,
                correct_option_id=question.correct_option_id,
                bot_token=bot_token,
            )

            # Log it
            log_entry = TelegramPostLog(
                queue_id=queue_entry.id,
                question_id=qid,
                target_id=target_id,
                status="success" if resp["ok"] else "failed",
                telegram_message_id=resp.get("message_id"),
                telegram_poll_id=resp.get("poll_id"),
                error_message=resp.get("error"),
                http_status_code=resp.get("http_status"),
                raw_response=resp.get("raw_response"),
            )
            db.session.add(log_entry)

            if resp["ok"]:
                queue_entry.status = "sent"
                queue_entry.sent_at = datetime.now(timezone.utc)
                queue_entry.release_lock()
                results.append({"question_id": qid, "status": "sent", "poll_id": resp.get("poll_id")})
            else:
                queue_entry.status = "failed"
                queue_entry.failure_reason = resp.get("error", "Unknown")
                queue_entry.release_lock()
                results.append({"question_id": qid, "status": "failed", "error": resp.get("error")})

            db.session.commit()
            time.sleep(1)  # Rate limit

        return jsonify({"results": results})

    except Exception as e:
        db.session.rollback()
        log.error("[API] Post-now error: %s", e)
        return jsonify({"error": str(e)}), 500


@telegram_bot_bp.route("/api/queue", methods=["POST"])
def api_queue():
    """Add MCQs to the posting queue."""
    from models import db
    from models.mcq_question import MCQQuestion
    from models.mcq_post_queue import MCQPostQueue
    from models.telegram_target import TelegramTarget
    from datetime import datetime as _dt

    data = request.get_json(silent=True) or {}
    question_ids = data.get("question_ids", [])
    target_id = data.get("target_id")
    scheduled_for = data.get("scheduled_for")  # ISO string or null

    if not question_ids:
        return jsonify({"error": "No questions selected"}), 400
    if not target_id:
        return jsonify({"error": "No target selected"}), 400

    target = TelegramTarget.query.get(target_id)
    if not target or target.verification_status < 3:
        return jsonify({"error": "Target not fully verified"}), 400

    queued = 0
    skipped = 0
    errors = []

    try:
        for qid in question_ids:
            question = MCQQuestion.query.get(qid)
            if not question or not question.is_approved:
                errors.append({"question_id": qid, "reason": "Not approved"})
                skipped += 1
                continue
            if question.validation_status == "invalid":
                errors.append({"question_id": qid, "reason": "Invalid question"})
                skipped += 1
                continue

            # Duplicate check
            existing = MCQPostQueue.query.filter(
                MCQPostQueue.question_id == qid,
                MCQPostQueue.target_id == target_id,
                MCQPostQueue.status.notin_(["cancelled", "failed"]),
            ).first()
            if existing:
                errors.append({"question_id": qid, "reason": "Already queued or sent"})
                skipped += 1
                continue

            status = "pending"
            sched_dt = None
            if scheduled_for:
                try:
                    sched_dt = _dt.fromisoformat(scheduled_for)
                    status = "scheduled"
                except (ValueError, TypeError):
                    pass

            entry = MCQPostQueue(
                question_id=qid,
                target_id=target_id,
                batch_id=question.batch_id,
                status=status,
                scheduled_for=sched_dt,
            )
            db.session.add(entry)
            queued += 1

        db.session.commit()
        return jsonify({"queued": queued, "skipped": skipped, "errors": errors})

    except Exception as e:
        db.session.rollback()
        return jsonify({"error": str(e)}), 500


@telegram_bot_bp.route("/api/logs")
def api_get_logs():
    """Fetch posting logs (paginated)."""
    from models.telegram_post_log import TelegramPostLog

    page = request.args.get("page", 1, type=int)
    per_page = request.args.get("per_page", 25, type=int)
    status = request.args.get("status", "all")
    target_id = request.args.get("target_id", "all")

    query = TelegramPostLog.query

    if status and status != "all":
        query = query.filter_by(status=status)
    if target_id and target_id != "all":
        try:
            query = query.filter_by(target_id=int(target_id))
        except (ValueError, TypeError):
            pass

    query = query.order_by(TelegramPostLog.posted_at.desc())
    paginated = query.paginate(page=page, per_page=per_page, error_out=False)

    return jsonify({
        "logs": [l.to_dict() for l in paginated.items],
        "total": paginated.total,
        "pages": paginated.pages,
        "page": paginated.page,
    })


@telegram_bot_bp.route("/api/queue-status")
def api_queue_status():
    """Get queue summary counts."""
    from models.mcq_post_queue import MCQPostQueue
    from models import db

    counts = {}
    for status in ["pending", "scheduled", "sending", "sent", "failed", "retry_pending", "cancelled"]:
        counts[status] = MCQPostQueue.query.filter_by(status=status).count()

    return jsonify(counts)


@telegram_bot_bp.route("/api/queue/<int:queue_id>/cancel", methods=["POST"])
def api_cancel_queue(queue_id):
    """Cancel a pending/scheduled/retry_pending queue entry."""
    from models import db
    from models.mcq_post_queue import MCQPostQueue

    entry = MCQPostQueue.query.get(queue_id)
    if not entry:
        return jsonify({"error": "Queue entry not found"}), 404

    if entry.status not in ("pending", "scheduled", "retry_pending"):
        return jsonify({"error": f"Cannot cancel entry in '{entry.status}' status"}), 400

    entry.status = "cancelled"
    entry.release_lock()
    db.session.commit()
    return jsonify({"ok": True})


# ═══════════════════════════════════════════════════════════════════
#  SETTINGS API — Config & Targets
# ═══════════════════════════════════════════════════════════════════

@telegram_bot_bp.route("/api/config")
def api_get_config():
    """Get or create default bot config."""
    from models import db
    from models.telegram_config import TelegramBotConfig
    from services.telegram_service import get_bot_token

    config = TelegramBotConfig.query.filter_by(is_active=True).first()
    if not config:
        config = TelegramBotConfig(bot_name="EduSeva Bot")
        db.session.add(config)
        db.session.commit()

    token = get_bot_token(config.bot_token_env_key)
    cfg = config.to_dict()
    cfg["token_set"] = token is not None and len(token) > 0
    return jsonify({"config": cfg})


@telegram_bot_bp.route("/api/config", methods=["POST"])
def api_save_config():
    """Update bot name."""
    from models import db
    from models.telegram_config import TelegramBotConfig

    data = request.get_json(silent=True) or {}
    config = TelegramBotConfig.query.filter_by(is_active=True).first()

    if not config:
        config = TelegramBotConfig()
        db.session.add(config)

    if "bot_name" in data:
        config.bot_name = data["bot_name"]

    db.session.commit()
    return jsonify({"config": config.to_dict()})


@telegram_bot_bp.route("/api/config/test", methods=["POST"])
def api_test_connection():
    """Test bot token validity."""
    from models.telegram_config import TelegramBotConfig
    from services.telegram_service import get_bot_token, validate_bot_token

    config = TelegramBotConfig.query.filter_by(is_active=True).first()
    if not config:
        return jsonify({"error": "No bot config found"}), 400

    token = get_bot_token(config.bot_token_env_key)
    if not token:
        return jsonify({"error": f"Environment variable '{config.bot_token_env_key}' not set"}), 400

    result = validate_bot_token(token)
    return jsonify(result)


@telegram_bot_bp.route("/api/targets")
def api_get_targets():
    """List active targets."""
    from models.telegram_target import TelegramTarget

    targets = TelegramTarget.query.filter_by(is_active=True).order_by(TelegramTarget.created_at.desc()).all()
    return jsonify({"targets": [t.to_dict() for t in targets]})


@telegram_bot_bp.route("/api/targets", methods=["POST"])
def api_add_target():
    """Add a new target channel/group."""
    from models import db
    from models.telegram_target import TelegramTarget
    from models.telegram_config import TelegramBotConfig

    data = request.get_json(silent=True) or {}
    chat_id = data.get("chat_id", "").strip()
    chat_title = data.get("chat_title", "").strip()

    if not chat_id:
        return jsonify({"error": "Chat ID is required"}), 400

    config = TelegramBotConfig.query.filter_by(is_active=True).first()
    if not config:
        config = TelegramBotConfig(bot_name="EduSeva Bot")
        db.session.add(config)
        db.session.commit()

    # Check for duplicate
    existing = TelegramTarget.query.filter_by(chat_id=chat_id, is_active=True).first()
    if existing:
        return jsonify({"error": "Target with this Chat ID already exists"}), 400

    target = TelegramTarget(
        bot_config_id=config.id,
        chat_id=chat_id,
        chat_title=chat_title or f"Chat {chat_id}",
        verification_status=0,
    )
    db.session.add(target)
    db.session.commit()

    return jsonify({"target": target.to_dict()})


@telegram_bot_bp.route("/api/targets/<int:target_id>", methods=["DELETE"])
def api_delete_target(target_id):
    """Soft-delete a target."""
    from models import db
    from models.telegram_target import TelegramTarget

    target = TelegramTarget.query.get(target_id)
    if not target:
        return jsonify({"error": "Target not found"}), 404

    target.is_active = False
    db.session.commit()
    return jsonify({"ok": True})


@telegram_bot_bp.route("/api/targets/<int:target_id>/verify", methods=["POST"])
def api_verify_target(target_id):
    """Run multi-step verification on a target."""
    from models import db
    from models.telegram_target import TelegramTarget
    from models.telegram_config import TelegramBotConfig
    from services.telegram_service import get_bot_token, verify_target

    target = TelegramTarget.query.get(target_id)
    if not target:
        return jsonify({"error": "Target not found"}), 404

    config = TelegramBotConfig.query.filter_by(is_active=True).first()
    if not config:
        return jsonify({"error": "No bot config found"}), 400

    bot_token = get_bot_token(config.bot_token_env_key)
    if not bot_token:
        return jsonify({"error": f"Bot token env var '{config.bot_token_env_key}' not set"}), 400

    result = verify_target(target.chat_id, bot_token)

    target.verification_status = result["verification_status"]
    target.verification_message = result["verification_message"]
    target.last_verified_at = datetime.now(timezone.utc)

    if result.get("chat_title"):
        target.chat_title = result["chat_title"]
    if result.get("chat_type"):
        target.chat_type = result["chat_type"]

    db.session.commit()

    return jsonify({
        "target": target.to_dict(),
        "verification": result,
    })


# ═══════════════════════════════════════════════════════════════════
#  SCHEDULER API
# ═══════════════════════════════════════════════════════════════════

@telegram_bot_bp.route("/api/scheduler/status")
def api_scheduler_status():
    """Get scheduler state."""
    from flask import current_app
    from services.scheduler_service import get_scheduler_status
    return jsonify(get_scheduler_status(current_app._get_current_object()))


@telegram_bot_bp.route("/api/scheduler/settings", methods=["POST"])
def api_scheduler_settings():
    """Update scheduler settings."""
    from flask import current_app
    from services.scheduler_service import update_schedule

    data = request.get_json(silent=True) or {}
    hour = data.get("hour", 9)
    minute = data.get("minute", 0)
    questions_per_day = data.get("questions_per_day", 5)
    enabled = data.get("enabled", False)

    result = update_schedule(
        current_app._get_current_object(),
        int(hour), int(minute), int(questions_per_day), bool(enabled)
    )
    return jsonify(result)


@telegram_bot_bp.route("/api/scheduler/run-now", methods=["POST"])
def api_scheduler_run_now():
    """Manually trigger one posting cycle."""
    from flask import current_app
    from services.scheduler_service import trigger_manual_run
    result = trigger_manual_run(current_app._get_current_object())
    return jsonify(result)
