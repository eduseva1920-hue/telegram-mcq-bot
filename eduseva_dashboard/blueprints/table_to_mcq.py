"""
Table to MCQ Blueprint — Full 3-Stage Pipeline
=================================================
Stage 1: Raw to Table (text/file → table-formatted .docx)
Stage 2: Table to Word (table .docx → finalized, formatted .docx)
         Supports: multi-file upload, sorting, template, rename,
         4 checkboxes (shuffle, explanations, two-col, answer-below)
Stage 3: Table Splitter (split large .docx into N parts → zip download)
"""

import io
import os
import re
import json
import shutil
import zipfile
import tempfile

from flask import Blueprint, render_template, request, send_file, jsonify
from werkzeug.utils import secure_filename
from docx import Document
from docx.shared import Inches, Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT

mcq_bp = Blueprint("mcq", __name__)

# Temp folder for uploads
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_FOLDER = os.path.join(os.path.dirname(BASE_DIR), "temp_uploads")
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

TABLES_PER_PAGE = 3

IMAGE_BASE_DIR = os.path.abspath(
    os.path.join(os.path.dirname(__file__), "..", "temp_uploads", "images")
)

# Global dict to store batch processing progress
PROCESS_PROGRESS = {}

@mcq_bp.route("/progress/<task_id>")
def get_progress(task_id):
    """Return the current progress for a given task ID."""
    return jsonify(PROCESS_PROGRESS.get(task_id, {"status": "unknown"}))


# ═══════════════════════════════════════════════════════════════
#  TABLE-TO-WORD UTILS (EXTRACT + GENERATE + PROCESS)
#  Import from original utils.py
# ═══════════════════════════════════════════════════════════════

import sys
PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
_backend_dir = os.path.join(PROJECT_ROOT, "..", "TABLE TO MCQ", "backend")
if os.path.isdir(_backend_dir):
    sys.path.insert(0, os.path.abspath(_backend_dir))

try:
    from eduseva_dashboard.utils.mcq_utils import (
    extract_mcqs_from_docx,
    generate_docx_output,
    convert_text_to_docx_bytes,
    convert_json_to_final_docx_bytes,
    convert_table_to_format2,
)
    HAS_UTILS = True
except ImportError:
    HAS_UTILS = False


def convert_doc_to_docx_if_needed(file_path):
    if not file_path.lower().endswith('.doc'):
        return file_path
    
    import win32com.client
    import pythoncom
    
    docx_path = file_path + 'x'
    try:
        pythoncom.CoInitialize()
        word = win32com.client.Dispatch('Word.Application')
        word.Visible = False
        # SaveAs2 FileFormat=16 is docx
        doc = word.Documents.Open(os.path.abspath(file_path))
        doc.SaveAs2(os.path.abspath(docx_path), FileFormat=16)
        doc.Close()
        word.Quit()
        return docx_path
    except Exception as e:
        print(f"Error converting {file_path} to docx: {e}")
        try:
            word.Quit()
        except:
            pass
        return file_path

# ═══════════════════════════════════════════════════════════════
#  ROUTES
# ═══════════════════════════════════════════════════════════════

@mcq_bp.route("/")
def index():
    from .eduseva_ai import TABLE_MCQ_PROMPT
    return render_template("table_to_mcq.html", active_page="mcq", default_prompt=TABLE_MCQ_PROMPT)


@mcq_bp.route("/api/word-templates")
def api_word_templates():
    """Return list of .docx templates available in the word_template folder."""
    from flask import current_app
    tpl_dir = current_app.config.get("WORD_TEMPLATE_DIR", "")
    if not tpl_dir or not os.path.isdir(tpl_dir):
        return jsonify([])
    
    files = [f for f in os.listdir(tpl_dir) if f.endswith(".docx") and not f.startswith("~$")]
    return jsonify(files)

@mcq_bp.route("/api/open-template", methods=["POST"])
def open_template():
    """Opens a specified word template in the default OS application."""
    from flask import current_app
    data = request.json or {}
    template_name = data.get("template_name", "").strip()
    if not template_name:
         return jsonify({"error": "No template name provided"}), 400

    tpl_dir = current_app.config.get("WORD_TEMPLATE_DIR", "")
    candidate = os.path.join(tpl_dir, template_name)
    if os.path.isfile(candidate):
        try:
            import os
            # Use os.startfile on Windows
            if os.name == 'nt':
                os.startfile(candidate)
            else:
                import subprocess
                # MacOS or Linux fallback
                opener = 'open' if sys.platform == 'darwin' else 'xdg-open'
                subprocess.call([opener, candidate])
            return jsonify({"success": True})
        except Exception as e:
            return jsonify({"error": str(e)}), 500
    else:
        return jsonify({"error": "Template not found"}), 404



# ── Stage 1: Raw to Table ─────────────────────────────────────
@mcq_bp.route("/convert-raw", methods=["POST"])
def convert_raw():
    try:
        raw_text = ""
        output_filename = request.form.get("output_filename", "Converted_Table.docx")
        if not output_filename.endswith(".docx"):
            output_filename += ".docx"

        input_json_str = request.form.get("input_json", "")
        input_text = request.form.get("input_text", "")
        file_mode = request.form.get("file_mode", "merged")  # 'merged' or 'separate'

        # Process uploaded files
        uploaded_files = request.files.getlist("files")
        file_contents = []  # Store (filename, content) pairs
        
        for f in uploaded_files:
            if f and f.filename:
                fname = f.filename.lower()
                # Get custom filename if provided (from rename feature)
                custom_name = request.form.get(f"custom_name_{f.filename}", f.filename)
                
                if fname.endswith(('.txt', '.md', '.markdown')):
                    try:
                        content = f.read().decode('utf-8')
                        ftype = 'md' if fname.endswith(('.md', '.markdown')) else 'txt'
                        file_contents.append((custom_name, content, ftype))
                    except UnicodeDecodeError:
                        f.seek(0)
                        content = f.read().decode('cp1252', errors='ignore')
                        ftype = 'md' if fname.endswith(('.md', '.markdown')) else 'txt'
                        file_contents.append((custom_name, content, ftype))
                        
                elif fname.lower().endswith(('.doc', '.docx')):
                    try:
                        temp_path = os.path.join(UPLOAD_FOLDER, secure_filename(f.filename))
                        f.save(temp_path)
                        temp_path = convert_doc_to_docx_if_needed(temp_path)
                        from docx import Document
                        doc = Document(temp_path)
                        text_list = []
                        for p in doc.paragraphs:
                            text_list.append(p.text)
                        content = "\n".join(text_list)
                        file_contents.append((custom_name, content, 'docx'))
                        try:
                            os.remove(temp_path)
                        except:
                            pass
                    except Exception as e:
                        print(f"[ERROR] Failed to read word doc {fname}: {e}")
                        file_contents.append((custom_name, "", 'docx', str(e)))
                        
                elif fname.endswith('.json'):
                    try:
                        content = f.read().decode('utf-8')
                        # Validate JSON
                        json.loads(content)
                        file_contents.append((custom_name, content, 'json'))
                    except (UnicodeDecodeError, json.JSONDecodeError) as e:
                        file_contents.append((custom_name, "", 'json', f'Invalid JSON: {str(e)}'))

        # Combine text inputs
        json_parts = []
        for filename, content, ftype, *error in file_contents:
            if error:
                continue
            if ftype == 'json':
                try:
                    parsed = json.loads(content)
                    if isinstance(parsed, list):
                        json_parts.extend(parsed)
                except (json.JSONDecodeError, ValueError):
                    pass
            elif ftype in ('txt', 'md', 'docx'):
                input_text += "\n\n" + content

        if json_parts:
            input_json_str = json.dumps(json_parts)

        has_content = bool(input_json_str.strip()) or bool(input_text.strip())
        has_files = len(file_contents) > 0
        if not has_content and not has_files:
            return jsonify({"error": "No input JSON or text provided"}), 400

        session_id = request.form.get("session_id", "")
        print(f"[DEBUG] Word route received session_id: '{session_id}', mode: {file_mode}")
        output_format = request.form.get("output_format", "appx")

        # Parse bold_labels checkbox
        bold_labels_str = request.form.get("bold_labels", "false")
        bold_labels = (str(bold_labels_str).lower() in ('true', '1', 'on', 'yes'))
        if not bold_labels:
            bold_labels = any('bold' in k.lower() and str(v).lower() in ('true', '1', 'on', 'yes') for k, v in request.form.items())

        try:
            from utils import convert_json_to_docx_bytes, convert_text_to_docx_bytes
            
            positive_marks = request.form.get('positive_marks', '1')
            negative_marks = request.form.get('negative_marks', '0')
            font_name = request.form.get('font_name', 'Hind Vadodara')
            shuffle_mode = request.form.get("shuffle_mode", "off")
            
            # Handle SEPARATE mode — each file becomes its own docx, returned as ZIP
            if file_mode == "separate":
                import zipfile
                import io
                
                zip_io = io.BytesIO()
                generated_files = []
                
                with zipfile.ZipFile(zip_io, "w", zipfile.ZIP_DEFLATED) as zf:
                    for filename, content, ftype, *error in file_contents:
                        if error:
                            continue
                        
                        # Use custom name directly — strip only known extensions (.txt/.md/.json/.docx/.doc)
                        base_name = filename
                        for ext in ('.txt', '.md', '.markdown', '.json', '.docx', '.doc'):
                            if base_name.lower().endswith(ext):
                                base_name = base_name[:-len(ext)]
                                break
                        output_name = f"{base_name}.docx"
                        
                        if ftype == 'json':
                            # Process JSON directly
                            docx_io = convert_json_to_docx_bytes(content, session_id=session_id, table_format=output_format, positive_marks=positive_marks, negative_marks=negative_marks, font_name=font_name, bold_labels=bold_labels)
                        elif ftype in ('txt', 'docx', 'md'):
                            # Process as plain text
                            if shuffle_mode not in ('smart', 'basic', 'off'):
                                shuffle_mode = "off"
                            docx_io = convert_text_to_docx_bytes(content, session_id=session_id, shuffle_mode=shuffle_mode, table_format=output_format, positive_marks=positive_marks, negative_marks=negative_marks, font_name=font_name, bold_labels=bold_labels)
                        else:
                            continue
                        
                        # Add to ZIP
                        zf.writestr(output_name, docx_io.getvalue())
                        generated_files.append(output_name)
                
                if not generated_files:
                    return jsonify({"error": "No files could be processed"}), 400
                
                zip_io.seek(0)
                zip_name = output_filename.replace('.docx', '') + '_Separate.zip'
                return send_file(
                    zip_io,
                    mimetype="application/zip",
                    as_attachment=True,
                    download_name=zip_name,
                )
            
            # Handle MERGED mode — combine all into one docx
            else:
                # Check if input_text is actually JSON
                if input_text:
                    clean_text = input_text.strip()
                    first_idx = clean_text.find('[')
                    last_idx = clean_text.rfind(']')
                    if first_idx != -1 and last_idx != -1 and last_idx > first_idx:
                        clean_text = clean_text[first_idx:last_idx+1]
                    
                    # Combine multiple JSON arrays into one by replacing ] [ with ,
                    import re
                    clean_text = re.sub(r'\]\s*,?\s*\[', ',', clean_text)
                    
                    try:
                        json.loads(clean_text)
                        input_json_str = clean_text
                        input_text = ""
                    except json.JSONDecodeError:
                        pass

                if input_json_str:
                    docx_io = convert_json_to_docx_bytes(input_json_str, session_id=session_id, table_format=output_format, positive_marks=positive_marks, negative_marks=negative_marks, font_name=font_name, bold_labels=bold_labels)
                else:
                    if shuffle_mode not in ('smart', 'basic', 'off'):
                        shuffle_mode = "off"
                    docx_io = convert_text_to_docx_bytes(input_text, session_id=session_id, shuffle_mode=shuffle_mode, table_format=output_format, positive_marks=positive_marks, negative_marks=negative_marks, font_name=font_name, bold_labels=bold_labels)
                    
        except Exception as e:
            return jsonify({"error": f"Docx generation error: {str(e)}"}), 500
            
        return send_file(
            docx_io,
            mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            as_attachment=True,
            download_name=output_filename,
        )
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


# ── Stage 2: Table to Word (Process) ──────────────────────────
@mcq_bp.route("/process", methods=["POST"])
def process_file():
    if not HAS_UTILS:
        return jsonify({"error": "Backend utils not found. Ensure TABLE TO MCQ/backend/utils.py exists."}), 500

    input_json_stage2 = request.form.get('input_json_stage2', '').strip()
    uploaded_files = request.files.getlist("files")
    
    # Check if we have files OR JSON
    has_files = len(uploaded_files) > 0 and uploaded_files[0].filename != ''
    if not has_files and not input_json_stage2:
        return jsonify({"error": "No files uploaded or JSON provided"}), 400

    # If we have JSON, convert directly using the full Stage-2 pipeline
    if input_json_stage2:
        session_id = request.form.get("session_id", "")
        output_filename = request.form.get("output_filename", "Processed_MCQs.docx")
        if not output_filename.endswith(".docx"):
            output_filename += ".docx"

        # Clean the JSON array
        clean_text = input_json_stage2
        first_idx = clean_text.find('[')
        last_idx = clean_text.rfind(']')
        if first_idx != -1 and last_idx != -1 and last_idx > first_idx:
            clean_text = clean_text[first_idx:last_idx+1]
            
        import re
        clean_text = re.sub(r'\]\s*,?\s*\[', ',', clean_text)

        # Read all options from form
        shuffle_mode_param = request.form.get('shuffle_mode', '')
        if shuffle_mode_param in ('smart', 'basic', 'off'):
            shuffle_mode = shuffle_mode_param
            shuffle = shuffle_mode != 'off'
        else:
            shuffle           = request.form.get("shuffle",                 "false").lower() == "true"
            shuffle_mode = 'basic' if shuffle else 'off'
        include_expl      = request.form.get("include_explanations",    "false").lower() == "true"
        two_col           = request.form.get("two_column_options",       "false").lower() == "true"
        ans_below         = request.form.get("answer_below_question",    "false").lower() == "true"
        sol_below         = request.form.get("solution_below_question",  "false").lower() == "true"
        font_name         = request.form.get("font_name", "Hind Vadodara")
        bold_labels       = str(request.form.get("bold_labels", "false")).lower() in ("true", "1", "on", "yes")
        if not bold_labels:
            bold_labels = any('bold' in k.lower() and str(v).lower() in ('true', '1', 'on', 'yes') for k, v in request.form.items())
        q_numbering_style = request.form.get("q_numbering_style", "q1_dot")

        # Resolve template path
        template_path = None
        template_name = request.form.get("template_name", "").strip()
        if template_name:
            from flask import current_app
            tpl_dir = current_app.config.get("WORD_TEMPLATE_DIR", "")
            candidate = os.path.join(tpl_dir, template_name)
            if os.path.isfile(candidate):
                template_path = candidate
        elif "template" in request.files:
            tpl = request.files["template"]
            if tpl and tpl.filename.endswith(".docx"):
                tpl_name = secure_filename(tpl.filename)
                template_path = os.path.join(UPLOAD_FOLDER, tpl_name)
                tpl.save(template_path)

        try:
            docx_io = convert_json_to_final_docx_bytes(
                clean_text,
                template_path=template_path,
                shuffle=shuffle,
                shuffle_mode=shuffle_mode,
                include_explanations=include_expl,
                two_column_options=two_col,
                answer_below_question=ans_below,
                solution_below_question=sol_below,
                session_id=session_id,
                font_name=font_name,
                bold_labels=bold_labels,
                q_numbering_style=q_numbering_style
            )
            return send_file(
                docx_io,
                mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                as_attachment=True,
                download_name=output_filename
            )
        except Exception as e:
            return jsonify({"error": f"JSON to Final Docx error: {str(e)}"}), 500

    # Otherwise proceed with file processing
    all_mcqs = []
    first_filename = None

    # Template handling: prefer dropdown selection, fallback to uploaded file
    template_path = None
    template_name = request.form.get("template_name", "").strip()
    if template_name:
        from flask import current_app
        tpl_dir = current_app.config.get("WORD_TEMPLATE_DIR", "")
        candidate = os.path.join(tpl_dir, template_name)
        if os.path.isfile(candidate):
            template_path = candidate
    elif "template" in request.files:
        tpl = request.files["template"]
        if tpl and tpl.filename.endswith(".docx"):
            tpl_name = secure_filename(tpl.filename)
            template_path = os.path.join(UPLOAD_FOLDER, tpl_name)
            tpl.save(template_path)

    processed_count = 0
    for file in uploaded_files:
        if file and file.filename.lower().endswith(('.doc', '.docx')):
            if not first_filename:
                first_filename = file.filename
            filename = secure_filename(file.filename)
            input_path = os.path.join(UPLOAD_FOLDER, filename)
            file.save(input_path)
            input_path = convert_doc_to_docx_if_needed(input_path)
            try:
                file_mcqs = extract_mcqs_from_docx(input_path)
                if file_mcqs:
                    all_mcqs.extend(file_mcqs)
                    processed_count += 1
            except Exception as e:
                print(f"Error processing {filename}: {e}")
                continue

    if not all_mcqs:
        return jsonify({"error": "No questions found in the uploaded documents"}), 400

    try:
        # Output filename
        custom_filename = request.form.get("output_filename", "").strip()
        if custom_filename:
            output_filename = custom_filename if custom_filename.endswith(".docx") else custom_filename + ".docx"
        else:
            if processed_count > 1:
                base_name = f"Merged_{len(all_mcqs)}_Questions"
            else:
                base_name = os.path.splitext(first_filename)[0]
            new_base_name = re.sub(r'(\d+)T\b', r'\1W', base_name, flags=re.IGNORECASE)
            output_filename = f"{new_base_name}_Processed.docx"

        output_path = os.path.join(UPLOAD_FOLDER, output_filename)

        # Options
        shuffle_mode_param = request.form.get('shuffle_mode', '')
        if shuffle_mode_param in ('smart', 'basic', 'off'):
            shuffle_mode = shuffle_mode_param
            shuffle = shuffle_mode != 'off'
        else:
            shuffle = request.form.get("shuffle", "true").lower() == "true"
            shuffle_mode = 'basic' if shuffle else 'off'
        include_explanations = request.form.get("include_explanations", "false").lower() == "true"
        two_column_options = request.form.get("two_column_options", "false").lower() == "true"
        answer_below_question = request.form.get("answer_below_question", "false").lower() == "true"
        solution_below_question = request.form.get("solution_below_question", "false").lower() == "true"
        
        font_name = request.form.get('font_name', 'Hind Vadodara')
        bold_labels_str = request.form.get('bold_labels', 'false')
        bold_labels = (str(bold_labels_str).lower() in ('true', '1', 'on', 'yes'))
        if not bold_labels:
            bold_labels = any('bold' in k.lower() and str(v).lower() in ('true', '1', 'on', 'yes') for k, v in request.form.items())
        q_numbering_style = request.form.get("q_numbering_style", "q1_dot")

        generate_docx_output(
            all_mcqs, output_path,
            template_path=template_path,
            shuffle=shuffle,
            shuffle_mode=shuffle_mode,
            include_explanations=include_explanations,
            two_column_options=two_column_options,
            answer_below_question=answer_below_question,
            solution_below_question=solution_below_question,
            font_name=font_name,
            bold_labels=bold_labels,
            q_numbering_style=q_numbering_style
        )

        from flask import after_this_request
        import shutil
        
        @after_this_request
        def cleanup_session(response):
            try:
                session_id = request.form.get("session_id", "").strip()
                if session_id:
                    # Delete session image folder
                    img_folder = os.path.abspath(
                        os.path.join(IMAGE_BASE_DIR, session_id)
                    )
                    if os.path.exists(img_folder):
                        shutil.rmtree(img_folder, ignore_errors=True)
                    
                    # Delete session JSON map
                    map_file = os.path.abspath(
                        os.path.join(IMAGE_BASE_DIR, f"{session_id}_map.json")
                    )
                    if os.path.exists(map_file):
                        os.remove(map_file)
                    
                    print(f"[EduSeva] Cleaned up session: {session_id}")
            except Exception as e:
                print(f"[EduSeva] Cleanup error: {e}")
            return response

        return send_file(output_path, as_attachment=True, download_name=output_filename)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


# ── Stage 2B: Process Separate (each file → own Word → ZIP) ────
@mcq_bp.route("/process-separate", methods=["POST"])
def process_separate():
    """Process each uploaded table file separately, return a ZIP of all Word files."""
    if not HAS_UTILS:
        return jsonify({"error": "Backend utils not found."}), 500

    uploaded_files = request.files.getlist("files")
    if not uploaded_files:
        return jsonify({"error": "No files uploaded"}), 400

    # Template handling (same as /process)
    template_path = None
    template_name = request.form.get("template_name", "").strip()
    if template_name:
        from flask import current_app
        tpl_dir = current_app.config.get("WORD_TEMPLATE_DIR", "")
        candidate = os.path.join(tpl_dir, template_name)
        if os.path.isfile(candidate):
            template_path = candidate
    elif "template" in request.files:
        tpl = request.files["template"]
        if tpl and tpl.filename.endswith(".docx"):
            tpl_name = secure_filename(tpl.filename)
            template_path = os.path.join(UPLOAD_FOLDER, tpl_name)
            tpl.save(template_path)

    # Options
    shuffle = request.form.get("shuffle", "true").lower() == "true"
    shuffle_mode_param = request.form.get('shuffle_mode', '')
    if shuffle_mode_param in ('smart', 'basic', 'off'):
        shuffle_mode = shuffle_mode_param
    else:
        shuffle_mode = 'basic' if shuffle else 'off'
    include_explanations = request.form.get("include_explanations", "false").lower() == "true"
    two_column_options = request.form.get("two_column_options", "false").lower() == "true"
    answer_below_question = request.form.get("answer_below_question", "false").lower() == "true"
    solution_below_question = request.form.get("solution_below_question", "false").lower() == "true"
    font_name = request.form.get("font_name", "Hind Vadodara")
    bold_labels_str = request.form.get("bold_labels", "false")
    bold_labels = (str(bold_labels_str).lower() in ('true', '1', 'on', 'yes'))
    if not bold_labels:
        bold_labels = any('bold' in k.lower() and str(v).lower() in ('true', '1', 'on', 'yes') for k, v in request.form.items())
    q_numbering_style = request.form.get("q_numbering_style", "q1_dot")
    task_id = request.form.get("task_id", "")

    generated_files = []  # list of (path, download_name)
    errors = []
    
    total_files = len(uploaded_files)

    for i, file in enumerate(uploaded_files):
        if not (file and file.filename.lower().endswith(('.doc', '.docx'))):
            continue
            
        if task_id:
            PROCESS_PROGRESS[task_id] = {
                "status": "processing",
                "current": i + 1,
                "total": total_files,
                "percentage": int(((i) / total_files) * 100),
                "filename": file.filename
            }

        filename = secure_filename(file.filename)
        input_path = os.path.join(UPLOAD_FOLDER, filename)
        file.save(input_path)
        input_path = convert_doc_to_docx_if_needed(input_path)

        try:
            file_mcqs = extract_mcqs_from_docx(input_path)
            if not file_mcqs:
                errors.append(f"No questions found in {file.filename}")
                continue

            # Build output name: replace T→W in original name
            base_name = os.path.splitext(file.filename)[0]
            new_base_name = re.sub(r'(\d+)T\b', r'\1W', base_name, flags=re.IGNORECASE)
            output_filename = f"{new_base_name}_Processed.docx"
            output_path = os.path.join(UPLOAD_FOLDER, secure_filename(output_filename))

            generate_docx_output(
                file_mcqs, output_path,
                template_path=template_path,
                shuffle=shuffle,
                shuffle_mode=shuffle_mode,
                include_explanations=include_explanations,
                two_column_options=two_column_options,
                answer_below_question=answer_below_question,
                solution_below_question=solution_below_question,
                font_name=font_name,
                bold_labels=bold_labels,
                q_numbering_style=q_numbering_style
            )
            generated_files.append((output_path, output_filename))
        except Exception as e:
            errors.append(f"Error processing {file.filename}: {e}")
            continue

    if not generated_files:
        return jsonify({"error": "No files could be processed. " + "; ".join(errors)}), 400

    # Create ZIP
    zip_io = io.BytesIO()
    with zipfile.ZipFile(zip_io, "w", zipfile.ZIP_DEFLATED) as zf:
        for fpath, fname in generated_files:
            zf.write(fpath, arcname=fname)
    zip_io.seek(0)

    # Cleanup session images
    from flask import after_this_request
    @after_this_request
    def cleanup_session(response):
        try:
            session_id = request.form.get("session_id", "").strip()
            if session_id:
                img_folder = os.path.abspath(os.path.join(IMAGE_BASE_DIR, session_id))
                if os.path.exists(img_folder):
                    shutil.rmtree(img_folder, ignore_errors=True)
                map_file = os.path.abspath(os.path.join(IMAGE_BASE_DIR, f"{session_id}_map.json"))
                if os.path.exists(map_file):
                    os.remove(map_file)
        except Exception as e:
            print(f"[EduSeva] Cleanup error: {e}")
        return response

    if task_id:
        PROCESS_PROGRESS[task_id] = {
            "status": "completed",
            "current": total_files,
            "total": total_files,
            "percentage": 100,
            "filename": "Finalizing ZIP..."
        }

    return send_file(
        zip_io,
        mimetype="application/zip",
        as_attachment=True,
        download_name=f"Separate_{len(generated_files)}_Files.zip",
    )


# ── Stage 2C: Interleave / Distribute MCQs ────────────────────
@mcq_bp.route("/interleave", methods=["POST"])
def interleave_mcqs():
    """
    Distribute MCQs from 'insert' files evenly across 'main' files.
    Supports multiple files for both main and insert.
    E.g., 50 MCQs spread evenly into 200 MCQs → 250 MCQ output.
    """
    if not HAS_UTILS:
        return jsonify({"error": "Backend utils not found."}), 500

    main_files = request.files.getlist("main_files")
    insert_files = request.files.getlist("insert_files")

    has_main = len(main_files) > 0 and main_files[0].filename != ''
    has_insert = len(insert_files) > 0 and insert_files[0].filename != ''

    if not has_main:
        return jsonify({"error": "At least one main .docx file is required"}), 400
    if not has_insert:
        return jsonify({"error": "At least one distribute .docx file is required"}), 400

    try:
        # Extract MCQs from all main files
        main_mcqs = []
        for mf in main_files:
            if mf and mf.filename.lower().endswith(('.doc', '.docx')):
                fname = secure_filename(mf.filename)
                fpath = os.path.join(UPLOAD_FOLDER, "interleave_main_" + fname)
                mf.save(fpath)
                fpath = convert_doc_to_docx_if_needed(fpath)
                file_mcqs = extract_mcqs_from_docx(fpath)
                if file_mcqs:
                    main_mcqs.extend(file_mcqs)

        # Extract MCQs from all insert files
        insert_mcqs = []
        for inf in insert_files:
            if inf and inf.filename.lower().endswith(('.doc', '.docx')):
                fname = secure_filename(inf.filename)
                fpath = os.path.join(UPLOAD_FOLDER, "interleave_insert_" + fname)
                inf.save(fpath)
                fpath = convert_doc_to_docx_if_needed(fpath)
                file_mcqs = extract_mcqs_from_docx(fpath)
                if file_mcqs:
                    insert_mcqs.extend(file_mcqs)

        if not main_mcqs:
            return jsonify({"error": "No MCQs found in main file(s)"}), 400
        if not insert_mcqs:
            return jsonify({"error": "No MCQs found in distribute file(s)"}), 400

        # Pre-shuffle the question orders of main and insert independently based on shuffle mode
        shuffle_mode_param = request.form.get('shuffle_mode', '')
        if shuffle_mode_param in ('smart', 'basic', 'off'):
            shuffle_mode = shuffle_mode_param
        else:
            shuffle_mode = 'basic' if request.form.get("shuffle", "true").lower() == "true" else 'off'

        if shuffle_mode in ('smart', 'basic'):
            import random
            random.shuffle(main_mcqs)
            random.shuffle(insert_mcqs)

        # Calculate even distribution
        main_count = len(main_mcqs)
        insert_count = len(insert_mcqs)

        # gap = how many main MCQs between each inserted MCQ
        # E.g., 200 main / 50 insert = gap of 4 → insert after every 4th main MCQ
        gap = main_count / insert_count if insert_count > 0 else main_count

        # Build the interleaved list
        result_mcqs = []
        insert_idx = 0

        for i, mcq in enumerate(main_mcqs):
            result_mcqs.append(mcq)
            # Check if we should insert one here
            # Insert after position gap*(insert_idx+1) - 1
            if insert_idx < insert_count:
                threshold = gap * (insert_idx + 1)
                if (i + 1) >= threshold:
                    result_mcqs.append(insert_mcqs[insert_idx])
                    insert_idx += 1

        # Append any remaining insert MCQs (edge case)
        while insert_idx < insert_count:
            result_mcqs.append(insert_mcqs[insert_idx])
            insert_idx += 1

        # Template handling
        template_path = None
        template_name = request.form.get("template_name", "").strip()
        if template_name:
            from flask import current_app
            tpl_dir = current_app.config.get("WORD_TEMPLATE_DIR", "")
            candidate = os.path.join(tpl_dir, template_name)
            if os.path.isfile(candidate):
                template_path = candidate
        elif "template" in request.files:
            tpl = request.files["template"]
            if tpl and tpl.filename.endswith(".docx"):
                tpl_name = secure_filename(tpl.filename)
                template_path = os.path.join(UPLOAD_FOLDER, tpl_name)
                tpl.save(template_path)

        # Options — we already pre-shuffled the question order.
        # Now we ask generate_docx_output to smartly/randomly shuffle the options WITHOUT changing the question order.
        include_explanations = request.form.get("include_explanations", "false").lower() == "true"
        two_column_options = request.form.get("two_column_options", "false").lower() == "true"
        answer_below_question = request.form.get("answer_below_question", "false").lower() == "true"
        solution_below_question = request.form.get("solution_below_question", "false").lower() == "true"
        font_name = request.form.get("font_name", "Hind Vadodara")
        bold_labels_str = request.form.get("bold_labels", "false")
        bold_labels = (str(bold_labels_str).lower() in ('true', '1', 'on', 'yes'))
        if not bold_labels:
            bold_labels = any('bold' in k.lower() and str(v).lower() in ('true', '1', 'on', 'yes') for k, v in request.form.items())
        q_numbering_style = request.form.get("q_numbering_style", "q1_dot")

        # Output filename
        custom_filename = request.form.get("output_filename", "").strip()
        if custom_filename:
            output_filename = custom_filename if custom_filename.endswith(".docx") else custom_filename + ".docx"
        else:
            output_filename = f"Interleaved_{main_count}+{insert_count}_MCQs.docx"

        output_path = os.path.join(UPLOAD_FOLDER, output_filename)

        # Generate output — pass preserve_question_order=True to preserve interleave order
        generate_docx_output(
            result_mcqs, output_path,
            template_path=template_path,
            shuffle=True,  # Doesn't matter because shuffle_mode overrides
            shuffle_mode=shuffle_mode,
            preserve_question_order=True,
            include_explanations=include_explanations,
            two_column_options=two_column_options,
            answer_below_question=answer_below_question,
            solution_below_question=solution_below_question,
            font_name=font_name,
            bold_labels=bold_labels,
            q_numbering_style=q_numbering_style
        )

        # Return info + file
        return send_file(output_path, as_attachment=True, download_name=output_filename)

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


# ── Stage 2D: Interleave — Analyze (count MCQs) ───────────────
@mcq_bp.route("/analyze-interleave", methods=["POST"])
def analyze_interleave():
    """Return the MCQ count from an uploaded .docx file (for UI preview)."""
    try:
        file = request.files.get("file")
        if not file or not file.filename.lower().endswith(('.doc', '.docx')):
            return jsonify({"error": "Please upload a .docx file"}), 400

        filename = secure_filename(file.filename)
        temp_path = os.path.join(UPLOAD_FOLDER, "analyze_" + filename)
        file.save(temp_path)
        temp_path = convert_doc_to_docx_if_needed(temp_path)

        doc = Document(temp_path)
        count = len(doc.tables)

        return jsonify({"mcq_count": count, "filename": file.filename})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


# ── Stage 3: Table Splitter — Analyze ─────────────────────────
@mcq_bp.route("/analyze-split", methods=["POST"])
def analyze_split():
    try:
        if "file" not in request.files:
            return jsonify({"error": "No file uploaded"}), 400
        file = request.files["file"]
        if not file.filename.lower().endswith(('.doc', '.docx')):
            return jsonify({"error": "File must be a .docx"}), 400
        filename = secure_filename(file.filename)
        input_path = os.path.join(UPLOAD_FOLDER, filename)
        file.save(input_path)
        input_path = convert_doc_to_docx_if_needed(input_path)
        try:
            doc = Document(input_path)
            count = len(doc.tables)
            return jsonify({"total_mcqs": count, "temp_filename": filename})
        except Exception as e:
            return jsonify({"error": f"Error reading DOCX: {str(e)}"}), 500
    except Exception as e:
        return jsonify({"error": str(e)}), 500


# ── Stage 3: Table Splitter — Perform Split ───────────────────
@mcq_bp.route("/perform-split", methods=["POST"])
def perform_split():
    try:
        if "split_config" not in request.form:
            return jsonify({"error": "No split config provided"}), 400
        split_config = json.loads(request.form["split_config"])
        temp_filename = request.form.get("temp_filename")
        if not temp_filename:
            return jsonify({"error": "No filename provided"}), 400
        input_path = os.path.join(UPLOAD_FOLDER, temp_filename)
        if not os.path.exists(input_path):
            return jsonify({"error": "File not found. Please upload again."}), 400

        doc_check = Document(input_path)
        total_tables = len(doc_check.tables)
        if sum(split_config) > total_tables:
            return jsonify({"error": f"Split count ({sum(split_config)}) exceeds total tables ({total_tables})"}), 400

        def is_empty_p(element):
            if element.tag != '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p':
                return False
            text = "".join([t.text for t in element.findall(
                './/{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t') if t.text])
            return not text.strip()

        start_idx = 0
        generated_files = []
        base_name_clean = os.path.splitext(temp_filename)[0]

        for i, count in enumerate(split_config):
            end_idx = start_idx + count
            if start_idx >= total_tables:
                break
            new_base_name = re.sub(r'(\d+)(t)', f'{count}\\2', base_name_clean, flags=re.IGNORECASE)
            part_filename = f"{new_base_name}_part-{i+1}.docx"
            part_path = os.path.join(UPLOAD_FOLDER, part_filename)
            shutil.copy2(input_path, part_path)
            doc_part = Document(part_path)

            tables_to_delete = []
            for t_idx, table in enumerate(doc_part.tables):
                if t_idx < start_idx or t_idx >= end_idx:
                    tables_to_delete.append(table)

            for table in tables_to_delete:
                t_element = table._element
                parent = t_element.getparent()
                if parent is None:
                    continue
                curr = t_element.getprevious()
                while curr is not None and is_empty_p(curr):
                    prev = curr.getprevious()
                    parent.remove(curr)
                    curr = prev
                curr = t_element.getnext()
                while curr is not None and is_empty_p(curr):
                    nxt = curr.getnext()
                    parent.remove(curr)
                    curr = nxt
                parent.remove(t_element)

            doc_part.save(part_path)
            generated_files.append(part_filename)
            start_idx = end_idx

        zip_filename = f"{base_name_clean}_Split_Files.zip"
        zip_path = os.path.join(UPLOAD_FOLDER, zip_filename)
        with zipfile.ZipFile(zip_path, "w") as zipf:
            for gf in generated_files:
                gf_path = os.path.join(UPLOAD_FOLDER, gf)
                zipf.write(gf_path, arcname=gf)

        return send_file(zip_path, as_attachment=True, download_name=zip_filename)
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


# ── Stage 3: Table Organizer (question shuffle; option shuffle & bulk edit later) ──
def _organizer_load_uploads():
    """Save uploaded files ('files' or 'file') and return [(original_name, Document)]."""
    uploads = request.files.getlist("files") or request.files.getlist("file")
    loaded = []
    for f in uploads:
        if not f or not f.filename.lower().endswith(('.doc', '.docx')):
            continue
        safe = secure_filename(f.filename) or "upload.docx"
        path = os.path.join(UPLOAD_FOLDER, "org_" + safe)
        f.save(path)
        path = convert_doc_to_docx_if_needed(path)
        original = os.path.basename(f.filename.replace("\\", "/"))
        loaded.append((original, Document(path)))
    return loaded


def _organizer_out_name(original_name):
    base = os.path.splitext(original_name)[0]
    return f"{base}_shuffled.docx"


@mcq_bp.route("/organizer/analyze", methods=["POST"])
def organizer_analyze():
    try:
        from services.table_organizer import load_mcq_tables, answer_report, marks_report
        
        # Check file sizes before loading (limit: 10MB per file, 15 files max)
        uploads = request.files.getlist("files") or request.files.getlist("file")
        if len(uploads) > 15:
            return jsonify({"error": "Maximum 15 files allowed for analysis"}), 400
        for f in uploads:
            if f and f.filename:
                f.seek(0, 2)  # Seek to end to get size
                size = f.tell()
                f.seek(0)
                if size > 10 * 1024 * 1024:  # 10MB
                    return jsonify({"error": f"File {f.filename} too large ({size//1024//1024}MB). Max 10MB per file."}), 400
        
        loaded = _organizer_load_uploads()
        if not loaded:
            return jsonify({"error": "Please upload at least one .docx table file"}), 400
        
        # Use fast mode (max_chars=200) for analysis — we only need answer keys
        reports = []
        for name, doc in loaded:
            mcqs = load_mcq_tables(doc, max_chars=200)
            reports.append({"filename": name, **answer_report(mcqs), "marks": marks_report(mcqs)})
        return jsonify({"reports": reports})
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


@mcq_bp.route("/organizer/process", methods=["POST"])
def organizer_process():
    try:
        from services.table_organizer import organize_document
        loaded = _organizer_load_uploads()
        if not loaded:
            return jsonify({"error": "Please upload at least one .docx table file"}), 400

        truthy = ('true', '1', 'on', 'yes')
        options = {
            "question_shuffle": str(request.form.get("question_shuffle", "false")).lower() in truthy,
            "qs_mode": request.form.get("qs_mode", "smart"),
            "option_shuffle": str(request.form.get("option_shuffle", "false")).lower() in truthy,
            "os_mode": request.form.get("os_mode", "smart"),
            "marks_edit": str(request.form.get("marks_edit", "false")).lower() in truthy,
            "pos_marks": request.form.get("pos_marks", ""),
            "neg_marks": request.form.get("neg_marks", ""),
        }
        if not (options["question_shuffle"] or options["option_shuffle"] or options["marks_edit"]):
            return jsonify({"error": "Select at least one organizer operation"}), 400

        outputs, reports = [], []
        for name, doc in loaded:
            result = organize_document(doc, options)
            buf = io.BytesIO()
            doc.save(buf)
            buf.seek(0)
            out_name = _organizer_out_name(name)
            outputs.append((out_name, buf))
            reports.append({"filename": name, "output": out_name, **result})

        if len(outputs) == 1:
            out_name, buf = outputs[0]
            custom = (request.form.get("output_filename") or "").strip()
            if custom:
                out_name = custom if custom.lower().endswith(".docx") else custom + ".docx"
                reports[0]["output"] = out_name
            response = send_file(
                buf,
                mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                as_attachment=True,
                download_name=out_name,
            )
        else:
            zip_buf = io.BytesIO()
            with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zipf:
                for out_name, buf in outputs:
                    zipf.writestr(out_name, buf.getvalue())
            zip_buf.seek(0)
            response = send_file(zip_buf, mimetype="application/zip", as_attachment=True,
                                 download_name="Organized_Tables.zip")

        # ensure_ascii keeps Gujarati/Hindi filenames header-safe
        response.headers["X-Organizer-Report"] = json.dumps(reports, ensure_ascii=True)
        return response
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


# ── Stage 3: Table Splitter / Converter — Convert to Format 2 Beta 
@mcq_bp.route("/convert-format", methods=["POST"])
def convert_format():
    if not HAS_UTILS:
        return jsonify({"error": "Backend utils not found."}), 500

    try:
        if 'file' not in request.files:
            return jsonify({'error': 'No file uploaded'}), 400
        
        file = request.files['file']
        if not file.filename.lower().endswith(('.doc', '.docx')):
            return jsonify({'error': 'File must be a .docx'}), 400

        output_format = request.form.get('output_format', 'format2_beta')
        output_filename = request.form.get('output_filename', '')
        
        font_name = request.form.get('font_name', 'Hind Vadodara')
        bold_labels = (str(request.form.get('bold_labels', 'false')).lower() in ('true', '1', 'on', 'yes'))
        if not bold_labels:
            bold_labels = any('bold' in k.lower() and str(v).lower() in ('true', '1', 'on', 'yes') for k, v in request.form.items())
        
        filename = secure_filename(file.filename)
        input_path = os.path.join(UPLOAD_FOLDER, filename)
        file.save(input_path)
        input_path = convert_doc_to_docx_if_needed(input_path)

        if output_format == 'format2_beta':
            result_io = convert_table_to_format2(input_path, font_name=font_name, bold_labels=bold_labels)
            if result_io is None:
                return jsonify({'error': 'No questions found in the uploaded document'}), 400
            
            if not output_filename:
                base_name = os.path.splitext(filename)[0]
                output_filename = f"{base_name}_Format2.docx"
            elif not output_filename.endswith('.docx'):
                output_filename += '.docx'

            return send_file(
                result_io,
                mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                as_attachment=True,
                download_name=output_filename
            )
        else:
            return jsonify({'error': f'Unknown output format: {output_format}'}), 400

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500

# ── Stage 3: Table Merger 
@mcq_bp.route("/count-tables", methods=["POST"])
def count_tables():
    try:
        counts = []
        # Frontend sends multiple files under the key 'files'
        for file in request.files.getlist('files'):
            if file and file.filename.lower().endswith(('.doc', '.docx')):
                filename = secure_filename(file.filename)
                fpath = os.path.join(UPLOAD_FOLDER, filename)
                file.save(fpath)
                fpath = convert_doc_to_docx_if_needed(fpath)
                doc = Document(fpath)
                counts.append({'filename': file.filename, 'count': len(doc.tables)})
        return jsonify({'counts': counts})
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500

@mcq_bp.route("/merge-tables", methods=["POST"])
def merge_tables():
    try:
        from docxcompose.composer import Composer
        
        output_filename = request.form.get('output_filename', 'Merged_Table.docx')
        if not output_filename.endswith('.docx'):
            output_filename += '.docx'
            
        # Frontend sends all files under the key 'files' in the exact order specified in the UI
        uploaded_files = request.files.getlist('files')
        
        if not uploaded_files:
            return jsonify({'error': 'No files uploaded'}), 400
            
        paths = []
        for file in uploaded_files:
            if file and file.filename.lower().endswith(('.doc', '.docx')):
                filename = secure_filename(file.filename)
                fpath = os.path.join(UPLOAD_FOLDER, filename)
                file.save(fpath)
                fpath = convert_doc_to_docx_if_needed(fpath)
                paths.append(fpath)
                
        if not paths:
            return jsonify({'error': 'No valid docx files found'}), 400
            
        master = Document(paths[0])
        composer = Composer(master)
        
        for path in paths[1:]:
            doc = Document(path)
            composer.append(doc)
            
        f = io.BytesIO()
        composer.save(f)
        f.seek(0)
        
        return send_file(
            f,
            mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            as_attachment=True,
            download_name=output_filename
        )
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500
