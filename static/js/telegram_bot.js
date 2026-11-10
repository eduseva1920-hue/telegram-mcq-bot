/**
 * telegram_bot.js — Main page interactions
 * Handles parse, preview, approve, post-now, queue operations.
 */
(function () {
    'use strict';

    const API = '/telegram/api';
    let currentBatchId = null;
    let currentBatchStatus = null;
    let selectedFiles = [];

    // ── Init ──────────────────────────────────────────────────────
    document.addEventListener('DOMContentLoaded', () => {
        loadStats();
        loadRecentBatches();
        loadTargets();

        document.getElementById('tgParseBtn').addEventListener('click', parseMCQ);
        const parseFileBtn = document.getElementById('tgParseFileBtn');
        if (parseFileBtn) parseFileBtn.addEventListener('click', parseUploadedFiles);

        const clearFileBtn = document.getElementById('tgClearFileBtn');
        if (clearFileBtn) clearFileBtn.addEventListener('click', clearSelectedFiles);

        // Input mode tabs (File Upload vs Paste Text)
        const tabFileBtn = document.getElementById('tgTabFileBtn');
        const tabPasteBtn = document.getElementById('tgTabPasteBtn');
        if (tabFileBtn && tabPasteBtn) {
            tabFileBtn.addEventListener('click', () => switchInputMode('file'));
            tabPasteBtn.addEventListener('click', () => switchInputMode('paste'));
        }

        // File input & drag-and-drop
        const fileInput = document.getElementById('tgFileInput');
        const uploadZone = document.getElementById('tgUploadZone');
        if (fileInput) {
            fileInput.addEventListener('change', (e) => {
                handleFilesSelected(Array.from(e.target.files || []));
            });
        }
        if (uploadZone) {
            uploadZone.addEventListener('dragover', (e) => {
                e.preventDefault();
                uploadZone.classList.add('dragover');
            });
            uploadZone.addEventListener('dragleave', () => {
                uploadZone.classList.remove('dragover');
            });
            uploadZone.addEventListener('drop', (e) => {
                e.preventDefault();
                uploadZone.classList.remove('dragover');
                if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) {
                    handleFilesSelected(Array.from(e.dataTransfer.files));
                }
            });
        }

        document.getElementById('tgApproveBtn').addEventListener('click', () => approveBatch(currentBatchId));
        document.getElementById('tgPostNowBtn').addEventListener('click', postNow);
        document.getElementById('tgQueueBtn').addEventListener('click', addToQueue);
        document.getElementById('tgSelectAll').addEventListener('change', toggleSelectAll);
        document.getElementById('tgTargetSelect').addEventListener('change', updateActionButtons);

        // Event delegation for delete buttons in preview table
        document.getElementById('tgPreviewBody').addEventListener('click', (e) => {
            const btn = e.target.closest('.tg-btn-delete');
            if (btn) {
                const qid = btn.dataset.qid;
                if (qid) deleteQuestion(parseInt(qid));
            }
        });
    });

    function switchInputMode(mode) {
        const fileTab = document.getElementById('tgTabFileBtn');
        const pasteTab = document.getElementById('tgTabPasteBtn');
        const filePanel = document.getElementById('tgFileUploadPanel');
        const pastePanel = document.getElementById('tgPastePanel');
        if (mode === 'file') {
            fileTab.classList.add('active');
            pasteTab.classList.remove('active');
            filePanel.style.display = 'block';
            pastePanel.style.display = 'none';
        } else {
            pasteTab.classList.add('active');
            fileTab.classList.remove('active');
            pastePanel.style.display = 'block';
            filePanel.style.display = 'none';
        }
    }

    function handleFilesSelected(files) {
        if (!files.length) return;
        selectedFiles = files;
        const container = document.getElementById('tgSelectedFiles');
        const parseBtn = document.getElementById('tgParseFileBtn');
        const clearBtn = document.getElementById('tgClearFileBtn');

        container.style.display = 'flex';
        container.innerHTML = selectedFiles.map(f => {
            const ext = (f.name.split('.').pop() || '').toLowerCase();
            const icon = (ext === 'docx' || ext === 'doc') ? 'table_view' : 'description';
            const sizeKb = Math.max(1, Math.round(f.size / 1024));
            return `<span class="tg-file-chip">
                <span class="material-symbols-rounded" style="font-size:15px;">${icon}</span>
                ${f.name} <small style="opacity:.7;">(${sizeKb} KB)</small>
            </span>`;
        }).join('');

        parseBtn.disabled = false;
        clearBtn.style.display = 'inline-flex';
    }

    function clearSelectedFiles() {
        selectedFiles = [];
        const fileInput = document.getElementById('tgFileInput');
        if (fileInput) fileInput.value = '';
        const container = document.getElementById('tgSelectedFiles');
        if (container) { container.style.display = 'none'; container.innerHTML = ''; }
        const parseBtn = document.getElementById('tgParseFileBtn');
        if (parseBtn) parseBtn.disabled = true;
        const clearBtn = document.getElementById('tgClearFileBtn');
        if (clearBtn) clearBtn.style.display = 'none';
    }

    // ── Stats ─────────────────────────────────────────────────────
    async function loadStats() {
        try {
            const r = await fetch(`${API}/queue-status`);
            const d = await r.json();
            document.getElementById('tgStatQueued').textContent = (d.pending || 0) + (d.scheduled || 0);
            document.getElementById('tgStatSent').textContent = d.sent || 0;
            document.getElementById('tgStatFailed').textContent = d.failed || 0;
            document.getElementById('tgStatPending').textContent = d.retry_pending || 0;
        } catch (e) { console.error('Stats error', e); }
    }

    // ── Recent Batches ────────────────────────────────────────────
    async function loadRecentBatches() {
        try {
            const r = await fetch(`${API}/batches`);
            const d = await r.json();
            const batches = (d.batches || []).filter(b => b.status === 'parsed' || b.status === 'approved').slice(0, 3);
            const strip = document.getElementById('tgBatchStrip');

            if (!batches.length) { strip.style.display = 'none'; return; }

            strip.style.display = 'flex';
            strip.innerHTML = batches.map(b => {
                const date = b.created_at ? new Date(b.created_at).toLocaleDateString() : '';
                const statusClass = b.status === 'approved' ? 'tg-badge-approved' : 'tg-badge-parsed';
                const label = b.source_filename ? `Batch #${b.id} (${b.source_filename})` : `Batch #${b.id}`;
                return `<div class="tg-batch-card" data-bid="${b.id}" onclick="window._loadBatch(${b.id})">
                    <div class="tg-batch-card-title">
                        <span class="material-symbols-rounded" style="font-size:16px;color:var(--tg-accent);">description</span>
                        ${label}
                    </div>
                    <div class="tg-batch-card-meta">${b.total_parsed} questions · ${date}</div>
                    <div class="tg-batch-card-status ${statusClass}">${b.status}</div>
                </div>`;
            }).join('');
        } catch (e) { console.error('Batches error', e); }
    }

    // Expose for inline onclick
    window._loadBatch = loadBatch;

    async function loadBatch(batchId) {
        try {
            const r = await fetch(`${API}/batch/${batchId}`);
            const d = await r.json();
            if (d.error) { window.showToast(d.error, 'error'); return; }
            currentBatchId = batchId;
            currentBatchStatus = d.batch.status;
            renderPreview(d.questions, d.batch);
        } catch (e) { window.showToast('Failed to load batch', 'error'); }
    }

    // ── Targets ───────────────────────────────────────────────────
    async function loadTargets() {
        try {
            const r = await fetch(`${API}/targets`);
            const d = await r.json();
            const sel = document.getElementById('tgTargetSelect');
            sel.innerHTML = '<option value="">— Select Target —</option>';
            (d.targets || []).filter(t => t.verification_status >= 3).forEach(t => {
                const o = document.createElement('option');
                o.value = t.id;
                o.textContent = `${t.chat_title || t.chat_id} (${t.chat_type || 'unknown'})`;
                sel.appendChild(o);
            });
        } catch (e) { console.error('Targets error', e); }
    }

    // ── Parse ─────────────────────────────────────────────────────
    async function parseMCQ() {
        const rawText = document.getElementById('tgRawInput').value.trim();
        if (!rawText) { window.showToast('Please paste MCQ text first', 'warning'); return; }

        const btn = document.getElementById('tgParseBtn');
        btn.disabled = true;
        btn.innerHTML = '<span class="tg-spinner"></span> Parsing…';

        try {
            const r = await fetch(`${API}/parse`, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ raw_text: rawText }),
            });
            const d = await r.json();
            if (d.error) { window.showToast(d.error, 'error'); return; }

            currentBatchId = d.batch_id;
            currentBatchStatus = 'parsed';
            renderPreview(d.questions, d.batch);
            loadRecentBatches();
            window.showToast(`Parsed ${d.stats.total} questions (${d.stats.valid} valid)`, 'success');
        } catch (e) {
            window.showToast('Parse failed: ' + e.message, 'error');
        } finally {
            btn.disabled = false;
            btn.innerHTML = '<span class="material-symbols-rounded" style="font-size:18px;">psychology</span> Parse & Preview Text';
        }
    }

    // ── Parse Uploaded Files (.docx table / .md / .mdb / .txt / .json) ──
    async function parseUploadedFiles() {
        if (!selectedFiles.length) {
            window.showToast('Please select a .docx, .md, .mdb, or .txt file first', 'warning');
            return;
        }

        const btn = document.getElementById('tgParseFileBtn');
        btn.disabled = true;
        btn.innerHTML = '<span class="tg-spinner"></span> Extracting & Parsing…';

        try {
            const formData = new FormData();
            selectedFiles.forEach(f => formData.append('files', f));

            const r = await fetch(`${API}/parse-file`, {
                method: 'POST',
                body: formData,
            });
            const d = await r.json();
            if (d.error) {
                window.showToast(d.error, 'error');
                return;
            }

            currentBatchId = d.batch_id;
            currentBatchStatus = 'parsed';
            renderPreview(d.questions, d.batch);
            loadRecentBatches();
            window.showToast(
                `Parsed ${d.stats.total} questions from ${selectedFiles.length} file(s) (${d.stats.valid} valid)`,
                'success'
            );
        } catch (e) {
            window.showToast('File parse failed: ' + e.message, 'error');
        } finally {
            btn.disabled = false;
            btn.innerHTML = '<span class="material-symbols-rounded" style="font-size:18px;">table_chart</span> Upload & Parse File(s)';
        }
    }

    // ── Render Preview ────────────────────────────────────────────
    function renderPreview(questions, batch) {
        const section = document.getElementById('tgPreviewSection');
        const tbody = document.getElementById('tgPreviewBody');
        const approveBar = document.getElementById('tgApproveBar');
        const actionBar = document.getElementById('tgActionBar');

        section.style.display = 'block';

        // Stats
        const valid = questions.filter(q => q.validation_status !== 'invalid').length;
        const invalid = questions.filter(q => q.validation_status === 'invalid').length;
        document.getElementById('tgValidCount').textContent = `${valid} valid`;
        document.getElementById('tgInvalidCount').textContent = `${invalid} invalid`;
        document.getElementById('tgTotalCount').textContent = `${questions.length} total`;

        // Table rows
        tbody.innerHTML = questions.map(q => {
            const rowClass = q.validation_status === 'invalid' ? 'tg-invalid' : 'tg-valid';
            const statusBadge = q.validation_status === 'invalid'
                ? `<span class="tg-badge tg-badge-failed" title="${q.validation_errors || ''}">Invalid</span>`
                : q.validation_status === 'warning'
                    ? `<span class="tg-badge tg-badge-pending" title="${q.validation_errors || ''}">Warning</span>`
                    : '<span class="tg-badge tg-badge-success">Valid</span>';

            const truncQ = q.question_text ? (q.question_text.length > 50 ? q.question_text.substring(0, 50) + '…' : q.question_text) : '—';

            return `<tr class="${rowClass}" data-qid="${q.id}">
                <td class="tg-col-check"><input type="checkbox" class="tg-check tg-q-check" value="${q.id}" ${q.validation_status === 'invalid' ? 'disabled' : ''}></td>
                <td class="tg-col-num">${q.sequence_no}</td>
                <td class="tg-cell-question" title="${(q.question_text || '').replace(/"/g, '&quot;')}">${truncQ}</td>
                <td class="tg-cell-option" title="${(q.option_a || '').replace(/"/g, '&quot;')}">${(q.option_a || '').substring(0, 20)}</td>
                <td class="tg-cell-option" title="${(q.option_b || '').replace(/"/g, '&quot;')}">${(q.option_b || '').substring(0, 20)}</td>
                <td class="tg-cell-option" title="${(q.option_c || '').replace(/"/g, '&quot;')}">${(q.option_c || '').substring(0, 20)}</td>
                <td class="tg-cell-option" title="${(q.option_d || '').replace(/"/g, '&quot;')}">${(q.option_d || '').substring(0, 20)}</td>
                <td class="tg-col-answer">${q.correct_answer || '—'}</td>
                <td class="tg-col-status">${statusBadge}</td>
                <td class="tg-col-actions"><button class="tg-btn-delete" data-qid="${q.id}" title="Delete"><span class="material-symbols-rounded" style="font-size:16px;">delete</span></button></td>
            </tr>`;
        }).join('');

        // Show/hide approve vs action bar based on status
        if (currentBatchStatus === 'parsed') {
            approveBar.style.display = 'flex';
            actionBar.style.display = 'none';
            document.getElementById('tgApproveCount').textContent = valid;
        } else if (currentBatchStatus === 'approved') {
            approveBar.style.display = 'none';
            actionBar.style.display = 'flex';
        } else {
            approveBar.style.display = 'none';
            actionBar.style.display = 'none';
        }

        updateActionButtons();
    }

    // ── Delete Question ───────────────────────────────────────────
    async function deleteQuestion(qid) {
        try {
            const r = await fetch(`${API}/questions/${qid}`, { method: 'DELETE' });
            const d = await r.json();
            if (d.ok) {
                const row = document.querySelector(`tr[data-qid="${qid}"]`);
                if (row) row.remove();
                window.showToast('Question deleted', 'info');
                // Reload batch to refresh counts
                if (currentBatchId) loadBatch(currentBatchId);
            } else {
                window.showToast(d.error || 'Delete failed', 'error');
            }
        } catch (e) { window.showToast('Delete failed', 'error'); }
    }

    // ── Approve Batch ─────────────────────────────────────────────
    async function approveBatch(batchId) {
        if (!batchId) return;
        const btn = document.getElementById('tgApproveBtn');
        btn.disabled = true;

        try {
            const r = await fetch(`${API}/batch/${batchId}/approve`, { method: 'POST' });
            const d = await r.json();
            if (d.ok) {
                currentBatchStatus = 'approved';
                document.getElementById('tgApproveBar').style.display = 'none';
                document.getElementById('tgActionBar').style.display = 'flex';
                window.showToast(`Batch approved — ${d.approved_count} questions ready`, 'success');
                loadRecentBatches();
            } else {
                window.showToast(d.error || 'Approve failed', 'error');
            }
        } catch (e) { window.showToast('Approve failed', 'error'); }
        finally { btn.disabled = false; }
    }

    // ── Select All ────────────────────────────────────────────────
    function toggleSelectAll() {
        const checked = document.getElementById('tgSelectAll').checked;
        document.querySelectorAll('.tg-q-check:not(:disabled)').forEach(cb => { cb.checked = checked; });
        updateActionButtons();
    }

    function getSelectedIds() {
        return Array.from(document.querySelectorAll('.tg-q-check:checked')).map(cb => parseInt(cb.value));
    }

    function updateActionButtons() {
        const hasSelection = getSelectedIds().length > 0;
        const hasTarget = document.getElementById('tgTargetSelect').value !== '';
        document.getElementById('tgPostNowBtn').disabled = !(hasSelection && hasTarget);
        document.getElementById('tgQueueBtn').disabled = !(hasSelection && hasTarget);
    }

    // Listen for individual checkbox changes
    document.addEventListener('change', (e) => {
        if (e.target.classList.contains('tg-q-check')) updateActionButtons();
    });

    // ── Post Now ──────────────────────────────────────────────────
    async function postNow() {
        const ids = getSelectedIds();
        const targetId = document.getElementById('tgTargetSelect').value;
        if (!ids.length || !targetId) return;

        const btn = document.getElementById('tgPostNowBtn');
        btn.disabled = true;
        btn.innerHTML = '<span class="tg-spinner"></span> Posting…';

        try {
            const r = await fetch(`${API}/post-now`, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ question_ids: ids, target_id: parseInt(targetId) }),
            });
            const d = await r.json();
            if (d.error) { window.showToast(d.error, 'error'); return; }

            const sent = (d.results || []).filter(x => x.status === 'sent').length;
            const failed = (d.results || []).filter(x => x.status === 'failed').length;
            window.showToast(`Posted: ${sent} sent, ${failed} failed`, sent > 0 ? 'success' : 'error');
            loadStats();
        } catch (e) { window.showToast('Post failed: ' + e.message, 'error'); }
        finally {
            btn.disabled = false;
            btn.innerHTML = '<span class="material-symbols-rounded" style="font-size:16px;">send</span> Post Now';
        }
    }

    // ── Add to Queue ──────────────────────────────────────────────
    async function addToQueue() {
        const ids = getSelectedIds();
        const targetId = document.getElementById('tgTargetSelect').value;
        if (!ids.length || !targetId) return;

        const btn = document.getElementById('tgQueueBtn');
        btn.disabled = true;
        btn.innerHTML = '<span class="tg-spinner"></span> Queueing…';

        try {
            const r = await fetch(`${API}/queue`, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ question_ids: ids, target_id: parseInt(targetId) }),
            });
            const d = await r.json();
            if (d.error) { window.showToast(d.error, 'error'); return; }

            window.showToast(`Queued: ${d.queued}, Skipped: ${d.skipped}`, d.queued > 0 ? 'success' : 'warning');
            loadStats();
        } catch (e) { window.showToast('Queue failed: ' + e.message, 'error'); }
        finally {
            btn.disabled = false;
            btn.innerHTML = '<span class="material-symbols-rounded" style="font-size:16px;">schedule_send</span> Add to Queue';
        }
    }
})();
