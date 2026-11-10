import random
import os
import io
import re
import json
from docx import Document
from docx.shared import Pt, Inches
from docx.oxml.ns import qn
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.oxml import OxmlElement

IMAGE_BASE_DIR = os.path.abspath(
    os.path.join(os.path.dirname(__file__), "..", "..", "eduseva_dashboard", "temp_uploads", "images")
)

def _inject_image_into_paragraph(para, line, session_id, image_base_dir):
    import re, os, json
    from docx.shared import Inches
    
    pattern = re.compile(
        r'\[IMAGE_PLACEHOLDER:\s*page=([A-Za-z0-9_]+)\]',
        re.IGNORECASE
    )
    match = pattern.search(line)
    if not match:
        return False
    
    key = f"page={match.group(1)}"
    
    # Fallback: if Gemini used numbers instead of letters
    num_to_letter = {'option_1':'option_A', 'option_2':'option_B',
                     'option_3':'option_C', 'option_4':'option_D'}
    for num_label, letter_label in num_to_letter.items():
        if key.endswith(num_label):
            # We need to find the image map first to check if alt_key exists
            # So we move this inside the loading block below
            pass # logic moved below
            
    # Load map
    map_path = os.path.join(image_base_dir, f"{session_id}_map.json")
    if not os.path.exists(map_path):
        print(f"[DEBUG] map not found: {map_path}")
        return False
    
    with open(map_path, "r", encoding="utf-8") as f:
        image_db = json.load(f)

    # Apply fallback logic now that we have image_db
    for num_label, letter_label in num_to_letter.items():
        if key.endswith(num_label):
            alt_key = key[:-len(num_label)] + letter_label
            if alt_key in image_db:
                key = alt_key
            break
    
    img_info = image_db.get(key)
    if not img_info:
        print(f"[DEBUG] key not in map: {key}")
        # print(f"[DEBUG] available keys: {list(image_db.keys())[:10]}")
        return False
    
    # Handle both string path and dict
    if isinstance(img_info, str):
        img_path = img_info
    elif isinstance(img_info, dict):
        img_path = img_info.get("path", "")
    else:
        return False
    
    img_path = os.path.abspath(img_path)
    if not os.path.exists(img_path):
        print(f"[DEBUG] image file not found: {img_path}")
        return False
    
    try:
        # Determine width based on key
        if "question_figure" in key or "diagram" in key:
            width = Inches(2.0)
        else:
            width = Inches(1.5)
            
        run = para.add_run()
        run.add_picture(img_path, width=width)
        print(f"[DEBUG] image injected into table cell: {key}")
        return True
    except Exception as e:
        print(f"[DEBUG] add_picture failed in table: {e}")
        return False

def insert_image_if_placeholder(doc, line, session_id, image_base_dir):
    """
    Checks if a line contains [IMAGE_PLACEHOLDER: page=X_imgY].
    If yes: loads session map JSON, finds image path, inserts into doc.
    If no match or image missing: returns False so caller writes text normally.
    Returns True if image was inserted, False otherwise.
    """
    pattern = re.compile(
        r'\[IMAGE_PLACEHOLDER:\s*page=([A-Za-z0-9_]+)\]',
        re.IGNORECASE
    )
    match = pattern.search(line)
    
    if not match:
        return False
    
    key = f"page={match.group(1)}"

    # Load map
    map_path = os.path.abspath(
        os.path.join(image_base_dir, f"{session_id}_map.json")
    )
    
    if not os.path.exists(map_path):
        return True  # Silent skip
    
    with open(map_path, "r", encoding="utf-8") as f:
        image_db = json.load(f)

    # Fallback: if Gemini used numbers instead of letters
    num_to_letter = {'option_1':'option_A', 'option_2':'option_B',
                     'option_3':'option_C', 'option_4':'option_D'}
    for num_label, letter_label in num_to_letter.items():
        if key.endswith(num_label):
            alt_key = key[:-len(num_label)] + letter_label
            if alt_key in image_db:
                key = alt_key
            break
        
    img_info = image_db.get(key)
    if not img_info:
        # Key not in map — skip silently
        return True
    
    # Handle both string path and dict formats
    if isinstance(img_info, str):
        img_path = img_info
    elif isinstance(img_info, dict):
        img_path = img_info.get("path", "")
    else:
        return True  # Unknown format — skip silently
    
    img_path = os.path.abspath(img_path)
    if not os.path.exists(img_path):
        # File missing on disk — skip silently
        return True
    
    try:
        # IMPORTANT: Add at PARAGRAPH level, not run level
        if doc:
            doc.add_picture(img_path, width=Inches(4.5))
            # Add small spacing paragraph after image
            doc.add_paragraph("")
    except Exception as e:
        # Log but never crash
        print(f"[EduSeva] Image insert failed for {img_path}: {e}")
    
    return True

def extract_mcqs_from_docx(docx_path):
    """
    Extracts MCQs from a DOCX file where each question is in a table.
    Returns a list of dictionaries with 'question_elements', 'option_elements', etc.
    instead of just text.
    """
    if not os.path.exists(docx_path):
        return []

    try:
        doc = Document(docx_path)
    except Exception as e:
        print(f"Error reading {docx_path}: {e}")
        return []

    mcqs = []

    for table in doc.tables:
        current_mcq = {
            "question_elements": [],
            "options_data": [], # List of { 'elements': [], 'text': '...' } for easy shuffle
            "answer": None,
            "solution_elements": []
        }

        # Helper to collect elements from a cell
        def get_cell_elements(cell):
            # We want to capture paragraphs and tables within the cell
            # The cell._element is a TC (Table Cell) object. 
            # We iterate over its children.
            elements = []
            for child in cell._element:
                if child.tag.endswith('p') or child.tag.endswith('tbl'):
                    elements.append(child)
            return elements

        for row in table.rows:
            if len(row.cells) < 2:
                continue

            key_cell = row.cells[0]
            value_cell = row.cells[1]

            key_text = key_cell.text.strip().lower()
            # We still keep text for basic validation/logic, but use elements for output
            val_text = value_cell.text.strip() 
            
            elements = get_cell_elements(value_cell)

            if key_text == "question":
                current_mcq["question_elements"] = elements
                current_mcq["question_text"] = val_text # Store text for fallbacks/logic
            elif key_text == "option":
                # Store both elements and text (for simple validation)
                if elements or val_text:
                    current_mcq["options_data"].append({
                        "elements": elements, 
                        "text": val_text
                    })
            elif key_text == "answer":
                current_mcq["answer"] = val_text
            elif key_text == "solution" or key_text == "explanation":
                current_mcq["solution_elements"] = elements

        if current_mcq["question_elements"] and len(current_mcq["options_data"]) >= 2:
            # We pass the source doc reference so we can copy relationships later
            current_mcq["source_doc"] = doc 
            mcqs.append(current_mcq)

    return mcqs

def make_element_bold(element):
    from docx.oxml.shared import OxmlElement, qn
    
    # 1. Bold paragraph properties (default run style for the paragraph)
    paragraphs = [element] if element.tag.endswith('p') else list(element.iter(qn('w:p')))
    for p in paragraphs:
        pPr = p.find(qn('w:pPr'))
        if pPr is None:
            pPr = OxmlElement('w:pPr')
            p.insert(0, pPr)
        rPr = pPr.find(qn('w:rPr'))
        if rPr is None:
            rPr = OxmlElement('w:rPr')
            pPr.append(rPr)
        for tag in ('w:b', 'w:bCs'):
            b_el = rPr.find(qn(tag))
            if b_el is None:
                b_el = OxmlElement(tag)
                rPr.append(b_el)
            b_el.set(qn('w:val'), '1')

    # 2. Bold standard text runs (w:r)
    for r in element.iter(qn('w:r')):
        rPr = r.find(qn('w:rPr'))
        if rPr is None:
            rPr = OxmlElement('w:rPr')
            r.insert(0, rPr)
        
        for tag in ('w:b', 'w:bCs'):
            b_el = rPr.find(qn(tag))
            if b_el is None:
                b_el = OxmlElement(tag)
                rPr.append(b_el)
            b_el.set(qn('w:val'), '1')

    # 3. Bold math text runs (m:r)
    for m_r in element.iter(qn('m:r')):
        m_rPr = m_r.find(qn('m:rPr'))
        if m_rPr is None:
            m_rPr = OxmlElement('m:rPr')
            m_r.insert(0, m_rPr)
            
        m_sty = m_rPr.find(qn('m:sty'))
        if m_sty is None:
            m_sty = OxmlElement('m:sty')
            m_rPr.append(m_sty)
        m_sty.set(qn('m:val'), 'bi')  # Bold-italic for math variables
        
        # Also ensure w:rPr inside m:rPr has w:b and w:bCs
        w_rPr = m_rPr.find(qn('w:rPr'))
        if w_rPr is None:
            w_rPr = OxmlElement('w:rPr')
            m_rPr.append(w_rPr)
        for tag in ('w:b', 'w:bCs'):
            b_el = w_rPr.find(qn(tag))
            if b_el is None:
                b_el = OxmlElement(tag)
                w_rPr.append(b_el)
            b_el.set(qn('w:val'), '1')

def append_element(target_doc, element, source_doc):
    """
    Appends an XML element (paragraph or table) to the target document.
    Handles deep copying and relationship transfer (images, hyperlinks).
    """
    import copy
    
    # 1. Deep copy the element
    new_element = copy.deepcopy(element)
    
    # 2. Add to target document's body BEFORE sectPr (section properties must be last)
    body = target_doc.element.body
    # Find sectPr (it should be the last element)
    sectPr = body.find(qn('w:sectPr'))
    if sectPr is not None:
        sectPr.addprevious(new_element)
    else:
        body.append(new_element)
    
    # 3. Handle Relationships (Images, etc.)
    # Scan for r:id attributes in the new element
    # We need to find all attributes that look like 'r:embed', 'r:id' etc.
    # The namespace for relationships is usually http://schemas.openxmlformats.org/officeDocument/2006/relationships
    
    rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    
    # Walk through all descendants to find relationship references
    for elem in new_element.iter():
        for attr, value in elem.attrib.items():
            # Check if attribute key has the relationship namespace or close to it
            # python-docx uses the expanded name like '{http://...}embed'
            if rel_ns in attr:
                rId = value
                
                # Retrieve the relationship from the SOURCE document part
                # Note: source_doc here is the Document object. 
                # The elements usually belong to the Main Document Part (source_doc.part)
                try:
                    rel = source_doc.part.rels[rId]
                except KeyError:
                    # Relationship not found (might be external or already broken)
                    continue
                    
                target_part = target_doc.part
                
                # Check if this relationship involves a target part (like an image)
                if rel.is_external:
                   # External link (e.g. hyperlink) - create new relation with same URL
                   new_rid = target_part.relate_to(rel.target_ref, rel.reltype, is_external=True)
                else:
                   # Internal target (Image, embedded object, etc.)
                   # We need to add this part to the target document
                   # The 'target_part' attribute of 'rel' contains the Part object (e.g. ImagePart)
                   
                   # We can use 'target_part.relate_to' but passing an existing Part from another package
                   # might be tricky. python-docx's 'relate_to' expects a part belonging to *its* package usually?
                   # Actually, if we pass the blob, we can create a new part.
                   
                   source_rel_part = rel.target_part
                   
                   # For images
                   if "image" in rel.reltype:
                        # Create new image part in target doc using the BLOB from source
                        new_rid, _ = target_part.get_or_add_image(io.BytesIO(source_rel_part.blob))
                   else:
                        # Fallback for other parts (might not work perfectly for everything)
                        # but standard copying often misses this.
                        # For now, we focus on images.
                        print(f"Skipping non-image relationship: {rel.reltype}")
                        continue
                
                # Update the attribute in the new element to point to the new rId
                elem.set(attr, new_rid)


def should_freeze_question(options_texts):
    """
    Checks if a question should be excluded from option shuffling
    because it contains referential or generic anchor options.
    """
    freeze_keywords = [
        "all of the above", "none of the above", "all of these", "none of these", 
        "उपरोक्त सभी", "इनमें से कोई नहीं", "सभी विकल्प", "कोई भी नहीं", "all options", 
        "all the above", "none of the", "all of the", "none of them", "all of them", 
        "all are true", "none are true",
        "both a", "both b", "both c", "a and b", "a & b", "b and c", "b & c", 
        "a and c", "a & c", "a और b", "b और c", "a तथा b", "only a", "only b", 
        "only c", "केवल a", "केवल b", "both 1", "1 and 2", "i and ii", "ii and iii"
    ]
    for text in options_texts:
        text_lower = text.lower()
        for kw in freeze_keywords:
            if kw in text_lower:
                return True
    return False


def _fix_streaks(sequence, max_consecutive=2):
    """Ensure no more than max_consecutive same values in a row."""
    for _attempt in range(100):  # Max 100 repair attempts
        fixed = True
        for i in range(max_consecutive, len(sequence)):
            window = sequence[i - max_consecutive:i + 1]
            if len(set(window)) == 1:  # All same in window
                # Swap with a random non-adjacent position that has a different value
                swap_candidates = [
                    j for j in range(len(sequence))
                    if sequence[j] != sequence[i]
                    and abs(j - i) > max_consecutive
                ]
                if swap_candidates:
                    j = random.choice(swap_candidates)
                    sequence[i], sequence[j] = sequence[j], sequence[i]
                    fixed = False
        if fixed:
            break
    return sequence


def _break_patterns(sequence):
    """Break obvious repeating patterns (ABCDABCD...)."""
    if len(sequence) < 8:
        return sequence
    # Check for repeating patterns of length 3 or 4
    for pattern_len in [4, 3]:
        if len(sequence) < pattern_len * 2:
            continue
        pattern = sequence[:pattern_len]
        is_pattern = True
        check_len = min(len(sequence), pattern_len * 3)
        for i in range(pattern_len, check_len):
            if sequence[i] != pattern[i % pattern_len]:
                is_pattern = False
                break
        if is_pattern:
            # Inject controlled randomness — swap ~20% of positions
            swap_count = max(1, len(sequence) // 5)
            indices = list(range(len(sequence)))
            for _ in range(swap_count):
                a, b = random.sample(indices, 2)
                sequence[a], sequence[b] = sequence[b], sequence[a]
            # Re-fix any streaks introduced by swapping
            sequence = _fix_streaks(sequence, max_consecutive=2)
    return sequence


def _place_correct_option_at(mcq_item, target_position):
    """
    Shuffle options of a single MCQ such that the correct answer
    ends up at target_position (0=A, 1=B, 2=C, 3=D).
    Wrong options are also shuffled among themselves.
    """
    options_data = mcq_item['options_data']
    answer_str = mcq_item['answer']

    # Find current correct index (1-based in data → 0-based)
    try:
        ans_digit = ''.join(filter(str.isdigit, str(answer_str)))
        correct_idx = int(ans_digit) - 1
    except (ValueError, TypeError):
        correct_idx = -1

    if correct_idx < 0 or correct_idx >= len(options_data):
        # Can't determine correct answer — just do a basic shuffle
        random.shuffle(options_data)
        return

    num_opts = len(options_data)
    if target_position >= num_opts:
        target_position = num_opts - 1

    # Tag each option
    opt_struct = []
    for idx, opt in enumerate(options_data):
        opt_struct.append({
            'data': opt,
            'is_correct': (idx == correct_idx)
        })

    # Separate correct from wrong
    correct_opt = opt_struct[correct_idx]
    wrong_opts = [o for o in opt_struct if not o['is_correct']]
    random.shuffle(wrong_opts)  # Shuffle wrong options among themselves

    # Place correct at target position, fill rest with wrong
    result = []
    wrong_idx = 0
    for pos in range(num_opts):
        if pos == target_position:
            result.append(correct_opt)
        else:
            if wrong_idx < len(wrong_opts):
                result.append(wrong_opts[wrong_idx])
                wrong_idx += 1

    # Update the mcq_item in-place
    mcq_item['options_data'] = [r['data'] for r in result]
    mcq_item['answer'] = str(target_position + 1)  # 1-based


def smart_shuffle(mcqs, num_options=4, preserve_order=False):
    """
    Smart Shuffle Algorithm — Human-like answer distribution.

    3 Phases:
    1. Equal Distribution: A≈B≈C≈D counts (±1 tolerance)
    2. Anti-Streak: No 3+ same consecutive answers
    3. Anti-Pattern: No ABCD ABCD repetition

    Modifies mcqs list IN-PLACE and returns it.
    """
    n = len(mcqs)
    if n == 0:
        return mcqs

    # Phase 0: Shuffle question ORDER randomly first if not preserving order
    if not preserve_order:
        random.shuffle(mcqs)

    # NEW: Identify frozen questions
    frozen_indices = set()
    for i, mcq in enumerate(mcqs):
        options_texts = [opt.get('text', '') for opt in mcq.get('options_data', [])]
        if should_freeze_question(options_texts):
            frozen_indices.add(i)

    shufflable_count = n - len(frozen_indices)

    # Phase 1: Calculate target distribution (equal split) for shufflable questions
    answer_pool = []
    if shufflable_count > 0:
        base = shufflable_count // num_options
        remainder = shufflable_count % num_options
        target_counts = {i: base for i in range(num_options)}
        # Distribute remainder randomly
        for i in random.sample(range(num_options), remainder):
            target_counts[i] += 1

        # Phase 2: Build target answer sequence from the counts
        for pos, count in target_counts.items():
            answer_pool.extend([pos] * count)

        # Initial random shuffle of the pool
        random.shuffle(answer_pool)

        # Fix streaks (max 2 consecutive same)
        answer_pool = _fix_streaks(answer_pool, max_consecutive=2)

        # Break any obvious repeating patterns
        answer_pool = _break_patterns(answer_pool)

    # Phase 3: For each question, place the correct option at the target position
    pool_idx = 0
    for i, mcq in enumerate(mcqs):
        if i in frozen_indices:
            continue
            
        target_pos = answer_pool[pool_idx]
        pool_idx += 1
        _place_correct_option_at(mcq, target_pos)

    return mcqs


def _shuffle_dict_questions(questions, shuffle_mode='smart', num_options=4):
    """
    Smart shuffle for dict-format questions (option1, option2, option3, option4, answer).
    Used by convert_text_to_docx_bytes (Raw → Table path).
    """
    n = len(questions)
    if n == 0:
        return questions

    # Shuffle question order
    random.shuffle(questions)

    # NEW: Identify frozen questions
    frozen_indices = set()
    for i, q in enumerate(questions):
        opts = [q.get(f'option{j+1}', '') for j in range(num_options)]
        if should_freeze_question(opts):
            frozen_indices.add(i)

    if shuffle_mode == 'basic':
        # Basic: just shuffle options randomly per question
        for i, q in enumerate(questions):
            if i in frozen_indices:
                continue
            opts = [q.get(f'option{j+1}', '') for j in range(num_options)]
            try:
                ans_digit = ''.join(filter(str.isdigit, str(q.get('answer', ''))))
                correct_idx = int(ans_digit) - 1
            except (ValueError, TypeError):
                correct_idx = -1

            if 0 <= correct_idx < len(opts):
                correct_text = opts[correct_idx]
                random.shuffle(opts)
                new_idx = opts.index(correct_text)
                for j, opt in enumerate(opts):
                    q[f'option{j+1}'] = opt
                q['answer'] = str(new_idx + 1)
        return questions

    # Smart mode: equal distribution + anti-streak + anti-pattern
    shufflable_count = n - len(frozen_indices)
    answer_pool = []
    
    if shufflable_count > 0:
        base = shufflable_count // num_options
        remainder = shufflable_count % num_options
        target_counts = {i: base for i in range(num_options)}
        for i in random.sample(range(num_options), remainder):
            target_counts[i] += 1

        for pos, count in target_counts.items():
            answer_pool.extend([pos] * count)

        random.shuffle(answer_pool)
        answer_pool = _fix_streaks(answer_pool, max_consecutive=2)
        answer_pool = _break_patterns(answer_pool)

    pool_idx = 0
    for i, q in enumerate(questions):
        if i in frozen_indices:
            continue
            
        target_pos = answer_pool[pool_idx]
        pool_idx += 1
        opts = [q.get(f'option{j+1}', '') for j in range(num_options)]
        try:
            ans_digit = ''.join(filter(str.isdigit, str(q.get('answer', ''))))
            correct_idx = int(ans_digit) - 1
        except (ValueError, TypeError):
            correct_idx = -1

        if 0 <= correct_idx < len(opts):
            correct_text = opts[correct_idx]
            wrong_opts = [o for idx, o in enumerate(opts) if idx != correct_idx]
            random.shuffle(wrong_opts)

            new_opts = []
            wrong_i = 0
            for pos in range(num_options):
                if pos == target_pos:
                    new_opts.append(correct_text)
                else:
                    if wrong_i < len(wrong_opts):
                        new_opts.append(wrong_opts[wrong_i])
                        wrong_i += 1
                    else:
                        new_opts.append('')

            for j, opt in enumerate(new_opts):
                q[f'option{j+1}'] = opt
            q['answer'] = str(target_pos + 1)

    return questions


def generate_docx_output(mcqs, output_path, template_path=None, shuffle=True, shuffle_mode='basic', preserve_question_order=False, include_explanations=False, two_column_options=False, answer_below_question=False, solution_below_question=False, q_numbering_style='q1_dot', font_name='Hind Vadodara', bold_labels=False):
    """
    Generates a DOCX file with shuffled questions and options.
    Uses XML element copying to preserve RICH CONTENT.
    
    shuffle_mode: 'smart' | 'basic' | 'off'
      - 'smart': Equal distribution + anti-streak + anti-pattern (human-like)
      - 'basic': Simple random.shuffle (original behavior)
      - 'off': No shuffling at all
    
    q_numbering_style determines the prefix:
      'q1_dot': "Q1. "
      '1_dot': "1. "
      'q1_bracket': "Q1) "
      '1_bracket': "1) "
      'question_1_colon': "Question 1: "
      'q_dot_1': "Q.1 "
      'none': ""

    The 'shuffle' bool param is kept for backward compatibility.
    If shuffle=False, it overrides shuffle_mode to 'off'.
    """
    # Backward compatibility: if shuffle=False, force mode to 'off'
    if not shuffle:
        shuffle_mode = 'off'
    
    # Apply shuffle based on mode
    if shuffle_mode == 'smart':
        smart_shuffle(mcqs, preserve_order=preserve_question_order)
    elif shuffle_mode == 'basic':
        if not preserve_question_order:
            random.shuffle(mcqs)  # Only shuffle question order here; options shuffled per-question below
    # 'off' = do nothing
    
    if template_path and os.path.exists(template_path):
        try:
            doc = Document(template_path)
        except Exception as e:
            print(f"Error loading template: {e}")
            doc = Document()
    else:
        doc = Document()
    
    # Set default style
    try:
        style = doc.styles['Normal']
        font = style.font
        font.name = font_name
        font.size = Pt(11)
        # Set complex-script font for Devanagari/Gujarati support
        rFonts = style.element.get_or_add_rPr().get_or_add_rFonts()
        rFonts.set(qn('w:cs'), font_name)
        rFonts.set(qn('w:eastAsia'), font_name)
    except:
        pass
    
    answer_key_data = []
    option_labels = ['(a)', '(b)', '(c)', '(d)']

    for i, item in enumerate(mcqs):
        q_num = i + 1
        source_doc = item.get('source_doc')
        question_elements = item['question_elements']
        original_options_data = item['options_data']
        original_answer_str = item['answer']
        solution_elements = item.get('solution_elements', [])

        # Parse answer index (Logic remains same)
        try:
            ans_digit = ''.join(filter(str.isdigit, str(original_answer_str)))
            correct_idx_0based = int(ans_digit) - 1
        except (ValueError, TypeError):
            correct_idx_0based = -1

        # Prepare options struct
        # Structure: { 'data': {elements, text}, 'is_correct': bool }
        opt_struct = []
        for idx, opt_data in enumerate(original_options_data):
            is_correct = (idx == correct_idx_0based)
            opt_struct.append({'data': opt_data, 'is_correct': is_correct})

        # For 'basic' mode, shuffle options randomly per question
        # For 'smart' mode, options are already placed by smart_shuffle()
        if shuffle_mode == 'basic':
            options_texts = [opt['data'].get('text', '') for opt in opt_struct]
            if not should_freeze_question(options_texts):
                random.shuffle(opt_struct)

        # Determine new correct answer label
        new_correct_char = '?'
        for j, opt in enumerate(opt_struct):
            if opt['is_correct']:
                if j < len(option_labels):
                    new_correct_char = chr(65 + j) # A, B, C...
                else:
                    new_correct_char = "?"

        # Store data for Answer Key
        answer_key_data.append({
            'q_num': q_num,
            'char': new_correct_char,
            'solution_elements': solution_elements,
            'source_doc': source_doc # Needed for copying solution elements later
        })

        # --- INSERT QUESTION ---
        
        if q_numbering_style == '1_dot':
            prefix_text = f"{q_num}. "
        elif q_numbering_style == 'q1_bracket':
            prefix_text = f"Q{q_num}) "
        elif q_numbering_style == '1_bracket':
            prefix_text = f"{q_num}) "
        elif q_numbering_style == 'question_1_colon':
            prefix_text = f"Question {q_num}: "
        elif q_numbering_style == 'q_dot_1':
            prefix_text = f"Q.{q_num} "
        elif q_numbering_style == 'none':
            prefix_text = ""
        else: # 'q1_dot' or default fallback
            prefix_text = f"Q{q_num}. "
        
        # Insert question elements
        for idx_el, el in enumerate(question_elements):
            if idx_el == 0:
                if el.tag.endswith('p'):
                    # Append paragraph, then inject prefix
                    append_element(doc, el, source_doc)
                    p = doc.paragraphs[-1]
                    if prefix_text:
                        r = p.add_run()
                        r.text = prefix_text
                        r.bold = True
                        pPr = p._element.find(qn('w:pPr'))
                        if pPr is not None:
                            pPr.addnext(r._element)
                        else:
                            p._element.insert(0, r._element)
                    if bold_labels:
                        make_element_bold(p._element)
                else:
                    # Not a paragraph (e.g. Table). Add distinct label paragraph first.
                    p_lbl = doc.add_paragraph()
                    r_lbl = p_lbl.add_run(prefix_text)
                    r_lbl.bold = True
                    p_lbl.paragraph_format.space_after = Pt(0)
                    if bold_labels:
                        make_element_bold(p_lbl._element)
                    
                    append_element(doc, el, source_doc)
                    if bold_labels and el.tag.endswith('tbl'):
                        make_element_bold(doc.tables[-1]._element)
            else:
                append_element(doc, el, source_doc)
                if bold_labels:
                    if el.tag.endswith('p'):
                        make_element_bold(doc.paragraphs[-1]._element)
                    elif el.tag.endswith('tbl'):
                        make_element_bold(doc.tables[-1]._element)

        # --- INSERT OPTIONS ---
        # Helper function to check if options are simple (text-only, single paragraph)
        def is_simple_option(opt_data):
            elements = opt_data['elements']
            if len(elements) != 1:
                return False
            el = elements[0]
            if not el.tag.endswith('p'):
                return False
            # Check if paragraph contains only text (no images, tables, etc.)
            for child in el.iter():
                # Check for drawings (images), embedded objects, etc.
                if 'drawing' in child.tag or 'pict' in child.tag or 'object' in child.tag:
                    return False
            return True
        
        # Helper to get plain text from option
        def get_option_text(opt_data):
            return opt_data['text'].strip()

        # Helper to get the VISIBLE text of an option, including equation (OMML) text.
        # NOTE: python-docx's cell.text only reads <w:t>, so Word equations (<m:t>,
        # e.g. LaTeX converted to OMML) are invisible to it. Using that text made
        # equation-only options look empty (length 0) in the two-column check.
        def get_option_visible_text(opt_data):
            elements = opt_data.get('elements') or []
            if not elements:
                return get_option_text(opt_data)
            parts = []
            for el in elements:
                for node in el.iter(qn('w:t'), qn('m:t')):
                    if node.text:
                        parts.append(node.text)
            return ''.join(parts).strip()

        # Helper to copy an option's inline content (text runs + equations) into
        # the target two-column paragraph, preserving formatting and math.
        # Paragraph properties (w:pPr) are NOT copied so the tab stop / spacing
        # of the two-column line stays intact.
        def append_option_inline_content(target_p, opt_data):
            import copy
            elements = opt_data.get('elements') or []
            if not elements or not elements[0].tag.endswith('p'):
                target_p.add_run(get_option_text(opt_data))
                return

            W_R, W_PPR = qn('w:r'), qn('w:pPr')
            M_OMATH, M_OMATHPARA = qn('m:oMath'), qn('m:oMathPara')
            # Wrappers whose child runs should be unwrapped (hyperlinks carry r:id
            # relationships that would break when moved; tracked insertions etc.)
            UNWRAP = {qn('w:hyperlink'), qn('w:smartTag'), qn('w:ins'), qn('w:customXml'), qn('w:sdtContent')}
            SDT = qn('w:sdt')

            def _copy_children(parent):
                for child in parent:
                    tag = child.tag
                    if tag == W_PPR:
                        continue
                    if tag == W_R or tag == M_OMATH:
                        target_p._element.append(copy.deepcopy(child))
                    elif tag == M_OMATHPARA:
                        # Display-math block -> insert its equations inline
                        for om in child.iter(M_OMATH):
                            target_p._element.append(copy.deepcopy(om))
                    elif tag in UNWRAP:
                        _copy_children(child)
                    elif tag == SDT:
                        content = child.find(qn('w:sdtContent'))
                        if content is not None:
                            _copy_children(content)
                    # Everything else (bookmarks, proofErr, w:del, ...) is skipped

            _copy_children(elements[0])

        from docx.enum.text import WD_TAB_ALIGNMENT
        use_two_col = False
        if two_column_options and len(opt_struct) == 4:
            # All options must be simple text-only
            all_simple = all(is_simple_option(opt['data']) for opt in opt_struct)
            if all_simple:
                # Check if option texts are reasonably short to fit before 1.75 inches
                # (counts equation text too, so long equations fall back to 4-line layout)
                max_option_len = max(len(get_option_visible_text(opt['data'])) for opt in opt_struct)
                if max_option_len <= 18:
                    use_two_col = True
        
        if use_two_col:
            # Two-column layout: (a) X   (b) Y on first line, (c) Z   (d) W on second line using proper tab stops
            for row_start in [0, 2]:
                p = doc.add_paragraph()
                p.paragraph_format.space_after = Pt(0)
                # Absolute position tab stop to ensure B and D perfectly align across all questions!
                p.paragraph_format.tab_stops.add_tab_stop(Inches(1.75), WD_TAB_ALIGNMENT.LEFT)
                for col_offset in [0, 1]:
                    j = row_start + col_offset
                    if j < len(opt_struct):
                        opt = opt_struct[j]
                        label_text = option_labels[j] if j < len(option_labels) else f"({j+1})"
                        if col_offset > 0:
                            p.add_run("\t")
                        run1 = p.add_run(f"{label_text} ")
                        run1.bold = False  # Changed: User wants only question bold, not option labels
                        # Copy real option content (keeps LaTeX/OMML equations, not just w:t text)
                        append_option_inline_content(p, opt['data'])
        else:
            # Normal 4-line layout
            for j, opt in enumerate(opt_struct):
                label_text = option_labels[j] if j < len(option_labels) else f"({j+1})"
                opt_data_elements = opt['data']['elements']
                
                # Similar logic: Inject label "(a) " into first paragraph
                if not opt_data_elements:
                    # Empty option? Just skip or add placeholder
                    continue
                    
                for idx_el, el in enumerate(opt_data_elements):
                    if idx_el == 0:
                        if el.tag.endswith('p'):
                            append_element(doc, el, source_doc)
                            p = doc.paragraphs[-1]
                            r = p.add_run()
                            r.text = f"{label_text} "
                            r.bold = False  # Changed: User wants only question bold, not option labels
                            p._element.insert(0, r._element)
                        else:
                            p_lbl = doc.add_paragraph()
                            r_lbl = p_lbl.add_run(f"{label_text} ")
                            r_lbl.bold = False  # Changed: User wants only question bold, not option labels
                            p_lbl.paragraph_format.space_after = Pt(0)
                            append_element(doc, el, source_doc)
                    else:
                         append_element(doc, el, source_doc)

        # --- INSERT ANSWER BELOW QUESTION (if enabled) ---
        if answer_below_question:
            ans_para = doc.add_paragraph()
            ans_run = ans_para.add_run(f"Answer-({new_correct_char})")
            ans_run.bold = True
            ans_para.paragraph_format.space_before = Pt(2)
            ans_para.paragraph_format.space_after = Pt(4)

        # --- INSERT SOLUTION BELOW QUESTION (if enabled) ---
        if solution_below_question and solution_elements:
            sol_para = doc.add_paragraph()
            sol_run = sol_para.add_run("Solution: ")
            sol_run.bold = True
            sol_para.paragraph_format.space_before = Pt(2)
            sol_para.paragraph_format.space_after = Pt(2)
            for el in solution_elements:
                append_element(doc, el, source_doc)

    # --- 1. ANSWER KEY (only when answer_below_question is NOT active) ---
    if not answer_below_question:
        doc.add_page_break()
        heading = doc.add_paragraph("ANSWER KEY")
        heading.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        heading.runs[0].bold = True 

        simple_keys = [f"{d['q_num']}-{d['char']}" for d in answer_key_data]
        total_items = len(simple_keys)
        cols = 5
        rows = (total_items + cols - 1) // cols
        
        table = doc.add_table(rows=rows, cols=cols)
        table.style = 'Table Grid'
        
        for idx, key_text in enumerate(simple_keys):
            row_idx = idx // cols
            col_idx = idx % cols
            cell = table.cell(row_idx, col_idx)
            cell.text = key_text
            p = cell.paragraphs[0]
            p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.space_before = Pt(0)

    # --- 2. SOLUTIONS ---
    if include_explanations:
        doc.add_page_break()
        sol_heading = doc.add_paragraph("SOLUTIONS")
        sol_heading.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        sol_heading.runs[0].bold = True
        sol_heading.paragraph_format.space_after = Pt(12)

        for d in answer_key_data:
            sol_elements = d['solution_elements']
            if sol_elements:
                # "Solution Q.1" heading
                p_head = doc.add_paragraph()
                run_head = p_head.add_run(f"Solution Q.{d['q_num']}")
                run_head.bold = True
                p_head.paragraph_format.space_after = Pt(2)
                p_head.paragraph_format.space_before = Pt(8)

                # Copy solution elements
                # Note: d['source_doc'] must be valid
                src = d['source_doc']
                for el in sol_elements:
                    append_element(doc, el, src)

    doc.save(output_path)
    return output_path

# --- Raw Text to Table Conversion Logic (Ported from Test App) ---

def style1_to_style2(raw_text):
    questions = re.split(r'\n?\d+\.\s', raw_text.strip())
    blocks = []
    for q in questions:
        if not q.strip():
            continue
        lines = q.strip().split("\n")
        
        # Capture multiline question
        question_parts = []
        for line in lines:
            # Stop if we hit an option start (1), Answer, or Solution
            if re.match(r'^\(\d\)', line.strip()) or \
               line.lower().startswith("answer") or \
               line.lower().startswith("solution"):
                break
            question_parts.append(line.strip())
        
        question_text = "\n".join(question_parts).strip()
        
        options = []
        for i in range(1, 5):
            opt_line = [l for l in lines if l.startswith(f"({i})")]
            if opt_line:
                options.append(re.sub(r'^\(\d\)\s*', '', opt_line[0]).strip())
        answer_line = [l for l in lines if l.lower().startswith("answer")]
        answer = re.search(r'\d+', answer_line[0]).group() if answer_line else ""
        solution_line = [l for l in lines if l.lower().startswith("solution")]
        solution = solution_line[0].split(":", 1)[1].strip() if solution_line else ""
        block = [
            f"Question* {question_text}",
            "Type* multiple choice",
            *[f"Option* {opt}" for opt in options],
            f"Answer* {answer}",
            f"Solution* {solution}",
            "Positive Marks* 1",
            "Negative Marks* 0"
        ]
        blocks.append("\n".join(block))
    return "\n\n".join(blocks)

def parse_blocks(text):
    # Split by "Question*" to ensure we capture the full block even if it has internal newlines
    if not text:
        return []
    # Use regex lookahead to split before Question*, ignoring case
    parts = re.split(r'(?i)(?=Question\*)', text)
    return [p.strip() for p in parts if p.strip()]

def block_to_dict(block):
    result = {"question":"","type":"","option1":"","option2":"","option3":"","option4":"",
              "answer":"","solution":"","positive":"1","negative":"0"}
    options = []
    
    current_key = None
    
    # We split by newlines but do NOT filter out empty lines immediately
    # so that paragraphs in questions are preserved.
    lines = block.split("\n")
    
    for line in lines:
        stripped_line = line.strip()
        lower_line = stripped_line.lower()
        
        if lower_line.startswith('question*'):
            current_key = "question"
            # Handle potential inline content
            val = line.split("*",1)[1].strip()
            result["question"] = val
        elif lower_line.startswith('type*'):
            current_key = "type"
            result["type"] = line.split("*",1)[1].strip()
        elif lower_line.startswith('option*'):
            current_key = "option"
            options.append(line.split("*",1)[1].strip())
        elif lower_line.startswith('answer*'):
            current_key = "answer"
            result["answer"] = line.split("*",1)[1].strip()
        elif lower_line.startswith('solution*'):
            current_key = "solution"
            result["solution"] = line.split("*",1)[1].strip()
        elif lower_line.startswith('positive marks*'):
            current_key = "positive"
            result["positive"] = line.split("*",1)[1].strip()
        elif lower_line.startswith('negative marks*'):
            current_key = "negative"
            result["negative"] = line.split("*",1)[1].strip()
        else:
            # Multiline handling: append to the current key's value
            # We append the stripped content but keep the newline separator
            
            # Helper to append safely
            def append_val(key, val, newline=True):
                 sep = "\n" if newline else ""
                 if key == "question":
                     if result["question"]: result["question"] += sep + val
                     else: result["question"] = val
                 elif key == "solution":
                     if result["solution"]: result["solution"] += sep + val
                     else: result["solution"] = val
                 elif key == "option" and options:
                     if options[-1]: options[-1] += sep + val
                     else: options[-1] = val

            if current_key in ["question", "solution", "option"]:
                append_val(current_key, stripped_line)

    # Final cleanup
    result["question"] = result["question"].strip()
    result["solution"] = result["solution"].strip()
    
    for i in range(4):
        result[f"option{i+1}"] = options[i] if i < len(options) else ""
    return result

def set_cell_border(cell, side, size=4, color="000000"):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    el = OxmlElement(f'w:{side}')
    el.set(qn('w:val'), 'single')
    el.set(qn('w:sz'), str(size))
    el.set(qn('w:space'), '0')
    el.set(qn('w:color'), color)
    tcPr.append(el)

def enable_autofit(table):
    tbl = table._tbl
    tblPr = tbl.tblPr

    # Ensure <w:tblW w:type="auto" w:w="0"/>
    tblW = tblPr.find(qn('w:tblW'))
    if tblW is None:
        tblW = OxmlElement('w:tblW')
        tblPr.append(tblW)
    tblW.set(qn('w:type'), 'auto')
    tblW.set(qn('w:w'), '0')

    # Ensure <w:tblLayout w:type="autofit"/>
    tblLayout = tblPr.find(qn('w:tblLayout'))
    if tblLayout is None:
        tblLayout = OxmlElement('w:tblLayout')
        tblPr.append(tblLayout)
    tblLayout.set(qn('w:type'), 'autofit')

    # Remove any fixed cell widths
    for row in table.rows:
        for cell in row.cells:
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = tcPr.find(qn('w:tcW'))
            if tcW is not None:
                tcPr.remove(tcW)

    # Remove/neutralize grid column widths if present
    tblGrid = tbl.tblGrid
    if tblGrid is not None:
        for gridCol in list(tblGrid):
            if gridCol.get(qn('w:w')) is not None:
                gridCol.set(qn('w:w'), '0')
    
    try: table.autofit = True
    except: pass
    try: table.allow_autofit = True
    except: pass

# ── LaTeX to Word Equation Conversion ──────────────────────────

def identify_math_expressions(text):
    """
    Identify mathematical expressions in text, including those without $...$ delimiters.
    Returns a list of tuples: (expression, start_index, end_index, is_delimited)
    """
    math_patterns = []

    # 1. Keep existing $...$ detection
    for match in re.finditer(r'(?<!\')\$[^$]+\$(?!\')', text):
        math_patterns.append((match.group(), match.start(), match.end(), True))

    # 2. Detect algebraic expressions (x^2, 2y+5, etc.)
    # More sophisticated pattern to catch common math structures
    algebraic_patterns = [
        r'([a-zA-Z]\^[\d]+)',          # x^2, y^3
        r'(\d+[a-zA-Z]+[\d]*)',        # 2x, 3y^2
        r'([a-zA-Z]+\^[\d]+)',         # x^2, a^3
        r'(\d+[a-zA-Z]+)',             # 2x, 3y
    ]

    for pattern in algebraic_patterns:
        for match in re.finditer(pattern, text):
            # Check if it's not part of a $...$ expression
            if not any(s <= match.start() < e for _, s, e, _ in math_patterns):
                math_patterns.append((match.group(), match.start(), match.end(), False))

    # 3. Detect equations with operators
    # Look for patterns like "x = 5", "y + 2 = 7", "2x - 3 = 0"
    equation_patterns = [
        r'([a-zA-Z]+\s*[=+\-*/]\s*[\d]+)',           # x = 5, y + 2 = 7
        r'(\d+[a-zA-Z]+\s*[=+\-*/]\s*[\d]+)',       # 2x + 3 = 7
        r'([a-zA-Z]+\s*[=+\-*/]\s*[a-zA-Z]+)',     # x = y, a + b = c
        r'(\d+[a-zA-Z]+\s*[=+\-*/]\s*[a-zA-Z]+)',   # 2x + 3y = 5
    ]

    for pattern in equation_patterns:
        for match in re.finditer(pattern, text):
            if not any(s <= match.start() < e for _, s, e, _ in math_patterns):
                math_patterns.append((match.group(), match.start(), match.end(), False))

    # 4. Detect common mathematical symbols and functions
    math_symbols = [
        r'(\\sum|\\int|\\pi|\\alpha|\\beta|\\gamma|\\delta|\\theta|\\phi)',
        r'(\\frac\{[^}]+\}\{[^}]+\})',  # \frac{a}{b}
        r'(\\sqrt\{[^}]+\})',          # \sqrt{x}
    ]

    for pattern in math_symbols:
        for match in re.finditer(pattern, text):
            if not any(s <= match.start() < e for _, s, e, _ in math_patterns):
                math_patterns.append((match.group(), match.start(), match.end(), False))

    return sorted(math_patterns, key=lambda x: x[1])

# Cache the XSLT transform for performance
_omml_transform = None

def _get_omml_transform():
    """Load and cache the MML2OMML XSLT transform."""
    global _omml_transform
    if _omml_transform is None:
        from lxml import etree
        import sys
        
        if sys.platform == "darwin":
            xsl_path = r'/Applications/Microsoft Word.app/Contents/Resources/mathml2omml.xsl'
        else:
            xsl_path = r'C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL'
            
        if os.path.exists(xsl_path):
            xsl_tree = etree.parse(xsl_path)
            _omml_transform = etree.XSLT(xsl_tree)
        else:
            print(f"Warning: XSL transform file not found at {xsl_path}")
    return _omml_transform

def latex_to_omml(latex_str):
    """
    Convert a LaTeX math string to an OMML XML element for Word.
    Returns the oMath element, or None if conversion fails.
    """
    try:
        from lxml import etree
        import latex2mathml.converter
        
        # Remove null bytes and other problematic characters
        if latex_str:
            latex_str = latex_str.replace('\x00', '').replace('\x01', '').replace('\x02', '')
            latex_str = ''.join(c for c in latex_str if ord(c) >= 32 or c in '\n\r\t')
            
        if not latex_str or not latex_str.strip():
            return None
        
        # Step 1: LaTeX -> MathML
        mathml_str = latex2mathml.converter.convert(latex_str)
        
        # Step 2: MathML -> OMML via XSLT
        transform = _get_omml_transform()
        if transform is None:
            return None
        
        mathml_tree = etree.fromstring(mathml_str.encode('utf-8'))
        omml_tree = transform(mathml_tree)
        
        # The result is an oMath element
        return omml_tree.getroot()
    except Exception as e:
        # Silent fail - return None to fall back to plain text
        return None

def write_text_with_equations(paragraph, text, doc=None, session_id=None, image_base_dir=None):
    """
    Write text to a paragraph, converting $...$ and identified non-delimited LaTeX patterns
    into proper Word equation (OMML) objects.
    Plain text segments become normal runs, preserving multi-line formatting.
    Uses a unified state machine so that formatting tags (**bold**, __underline__, ##red##)
    persist correctly across LaTeX segments.
    """
    if not text:
        return
        
    # Split by IMAGE_PLACEHOLDER to preserve image insertion logic
    img_pattern = r'(\[IMAGE_PLACEHOLDER:\s*page=[A-Za-z0-9_]+\])'
    parts = re.split(img_pattern, text)
    
    is_bold = False
    is_underline = False
    is_red = False
    
    for part in parts:
        if not part:
            continue
            
        # Bypass ALL text processing for IMAGE placeholders
        if part.startswith('[IMAGE_PLACEHOLDER:'):
            if session_id and image_base_dir:
                insert_image_if_placeholder(
                    doc, part, session_id, image_base_dir
                )
            continue
                
        # Tokenize by exactly 2 asterisks, underscores, hashes, or $...$ equations
        # Uses lookbehind and lookahead to ignore sequences of 3 or more (like ______ blanks)
        # Also ignores $...$ if they are explicitly wrapped in single quotes (like '$')
        tokens = re.split(r'((?<!\*)\*\*(?!\*)|(?<!_)__(?!_)|(?<!#)##(?!#)|(?<!\')\$[^$]+\$(?!\'))', part)
        
        for token in tokens:
            if not token:
                continue
            if token == '**':
                is_bold = not is_bold
            elif token == '__':
                is_underline = not is_underline
            elif token == '##':
                is_red = not is_red
            elif token.startswith('$') and token.endswith('$') and len(token) > 2:
                latex_str = token[1:-1]
                if '\\' in latex_str or '_' in latex_str or '^' in latex_str or '|' in latex_str or '{' in latex_str:
                    omml_element = latex_to_omml(latex_str)
                    if omml_element is not None:
                        # Apply bold/underline/red state to OMML internal math runs (<m:r>)
                        if is_bold or is_underline or is_red:
                            from lxml import etree
                            WNS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                            MNS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
                            
                            for math_run in omml_element.xpath(".//m:r | .//w:r", namespaces={'m': MNS, 'w': WNS}):
                                # 1. Inject Math Run Properties (m:rPr) for bold-italic style
                                m_rPr = math_run.find(f"{{{MNS}}}rPr")
                                if m_rPr is None:
                                    m_rPr = etree.Element(f"{{{MNS}}}rPr")
                                    math_run.insert(0, m_rPr)
                                
                                if is_bold:
                                    sty = m_rPr.find(f"{{{MNS}}}sty")
                                    if sty is None:
                                        sty = etree.SubElement(m_rPr, f"{{{MNS}}}sty")
                                    # Use 'bi' (bold-italic) to preserve the math variable look, but make it bold
                                    sty.set(f"{{{MNS}}}val", "bi")
                                    
                                # 2. Inject Word Run Properties (w:rPr) for standard bold/underline/color
                                w_rPr = math_run.find(f"{{{WNS}}}rPr")
                                if w_rPr is None:
                                    w_rPr = etree.Element(f"{{{WNS}}}rPr")
                                    # Must insert w:rPr AFTER m:rPr but BEFORE m:t
                                    t_el = math_run.find(f"{{{MNS}}}t")
                                    if t_el is not None:
                                        t_idx = math_run.index(t_el)
                                        math_run.insert(t_idx, w_rPr)
                                    else:
                                        math_run.append(w_rPr)

                                if is_bold:
                                    if w_rPr.find(f"{{{WNS}}}b") is None:
                                        etree.SubElement(w_rPr, f"{{{WNS}}}b")
                                    if w_rPr.find(f"{{{WNS}}}bCs") is None:
                                        etree.SubElement(w_rPr, f"{{{WNS}}}bCs")
                                        
                                if is_underline:
                                    if w_rPr.find(f"{{{WNS}}}u") is None:
                                        u_el = etree.SubElement(w_rPr, f"{{{WNS}}}u")
                                        u_el.set(f"{{{WNS}}}val", "single")
                                        
                                if is_red:
                                    if w_rPr.find(f"{{{WNS}}}color") is None:
                                        c_el = etree.SubElement(w_rPr, f"{{{WNS}}}color")
                                        c_el.set(f"{{{WNS}}}val", "FF0000")

                        paragraph._element.append(omml_element)
                        continue
                
                # Fallback run (if not converted to OMML)
                run = paragraph.add_run(latex_str)
                if is_bold:
                    run.bold = True
                if is_underline:
                    run.underline = True
                if is_red:
                    from docx.shared import RGBColor
                    run.font.color.rgb = RGBColor(255, 0, 0)
            else:
                # Normal text
                run = paragraph.add_run(token)
                if is_bold:
                    run.bold = True
                if is_underline:
                    run.underline = True
                if is_red:
                    from docx.shared import RGBColor
                    run.font.color.rgb = RGBColor(255, 0, 0)

def process_cell_text_with_tables(cell, text, doc=None, session_id=None, image_base_dir=None):
    if not text:
        return
        
    lines = [line.strip() for line in text.split('\n') if line.strip()]
    
    if not any('|' in line for line in lines):
        write_text_with_equations(cell.paragraphs[0], text, doc=doc, session_id=session_id, image_base_dir=image_base_dir)
        return
        
    current_table = []
    first_p = True
    
    def render_pending_text(line):
        nonlocal first_p
        if first_p:
            p = cell.paragraphs[0]
            first_p = False
        else:
            p = cell.add_paragraph()
        write_text_with_equations(p, line, doc=doc, session_id=session_id, image_base_dir=image_base_dir)
        
    def render_pending_table():
        nonlocal current_table, first_p
        if not current_table:
            return
            
        max_cols = max((len(r.split('|')) for r in current_table), default=1)
        tbl = cell.add_table(rows=len(current_table), cols=max_cols)
        tbl.style = 'Table Grid'
        
        from docx.oxml.ns import qn
        if tbl._tbl.tblPr is not None:
            tblW = tbl._tbl.tblPr.find(qn('w:tblW'))
            if tblW is not None:
                tblW.set(qn('w:type'), 'auto')
                tblW.set(qn('w:w'), '0')
                
        for i, r in enumerate(current_table):
            cells = tbl.rows[i].cells
            parts = r.split('|')
            for j, part in enumerate(parts):
                if j < len(cells):
                    cells[j].text = part.strip()
                    
                    tcW = cells[j]._tc.get_or_add_tcPr().get_or_add_tcW()
                    tcW.type = 'auto'
                    tcW.w = 0
                    
                    if i == 0:
                        for run in cells[j].paragraphs[0].runs:
                            run.bold = True
        
        current_table = []
        first_p = False
        
    for line in lines:
        if '|' in line:
            current_table.append(line)
        else:
            render_pending_table()
            render_pending_text(line)
            
    render_pending_table()

def _boldify_text(text):
    """Wrap text in ** markers if not already wrapped, to force bold rendering."""
    if not text:
        return text
    stripped = text.strip()
    if stripped.startswith('**') and stripped.endswith('**'):
        return text  # Already bold
    return '**' + stripped + '**'


def add_table(doc, q, session_id=None, image_base_dir=None, bold_labels=False):
    question_text = q.get("question", "")
    if bold_labels and question_text:
        question_text = _boldify_text(question_text)

    rows = [
        ("Question", question_text),
        ("Type", q.get("type", "")),
        ("Option", q.get("option1", "")),
        ("Option", q.get("option2", "")),
        ("Option", q.get("option3", "")),
        ("Option", q.get("option4", "")),
        ("Answer", q.get("answer", "")),
        ("Solution", q.get("solution", "")),
        ("Positive Marks", q.get("positive", "1")),
        ("Negative Marks", q.get("negative", "0"))
    ]

    table = doc.add_table(rows=len(rows), cols=2)
    table.style = 'Table Grid'
    enable_autofit(table)

    for i, (label, value) in enumerate(rows):
        row = table.rows[i]
        # Left cell (label) bold
        row.cells[0].text = ""
        run_lbl = row.cells[0].paragraphs[0].add_run(label)
        run_lbl.bold = True
        # Right cell (value) — use equation-aware writing for relevant cells
        if label in ("Question", "Option", "Solution"):
             if value and '[IMAGE_PLACEHOLDER' in value:
                 row.cells[1].paragraphs[0].clear()
                 para = row.cells[1].paragraphs[0]
                 _inject_image_into_paragraph(para, value, session_id, image_base_dir)
             else:
                 process_cell_text_with_tables(row.cells[1], value, doc=doc, session_id=session_id, image_base_dir=image_base_dir)
        elif (value and '$' in value):
            row.cells[1].text = ''  # Clear default text
            process_cell_text_with_tables(row.cells[1], value, doc=doc, session_id=session_id, image_base_dir=image_base_dir)
        else:
            row.cells[1].text = str(value)
        # Borders
        for side in ("top", "bottom", "left", "right"):
            set_cell_border(row.cells[0], side)
            set_cell_border(row.cells[1], side)

    # Spacing after each question block
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(8)

def add_classplus_table(doc, q, session_id=None, image_base_dir=None, bold_labels=False):
    pos_val = str(q.get("positive", "1")).strip()
    neg_val = str(q.get("negative", "0")).strip()
    
    rows_count = 8
    table = doc.add_table(rows=rows_count, cols=3)
    table.style = 'Table Grid'
    enable_autofit(table)
    
    ans_str = str(q.get("answer", "")).strip()
    def is_correct(opt_num):
        ans_digit = ''.join(filter(str.isdigit, ans_str))
        if ans_digit and str(opt_num) == ans_digit:
            return "Correct"
        return "Incorrect"

    row0 = table.rows[0]
    row0.cells[0].text = ""
    row0.cells[0].paragraphs[0].add_run("Question").bold = True
    row0.cells[1].merge(row0.cells[2])
    
    row1 = table.rows[1]
    row1.cells[0].text = ""
    row1.cells[0].paragraphs[0].add_run("Type").bold = True
    row1.cells[1].merge(row1.cells[2])
    row1.cells[1].text = "multiple_choice"
    
    for i in range(2, 6):
        r = table.rows[i]
        r.cells[0].text = ""
        r.cells[0].paragraphs[0].add_run("Option").bold = True
        r.cells[2].text = is_correct(i - 1)
        
    row6 = table.rows[6]
    row6.cells[0].text = ""
    row6.cells[0].paragraphs[0].add_run("Solution").bold = True
    row6.cells[1].merge(row6.cells[2])
    
    row7 = table.rows[7]
    row7.cells[0].text = ""
    row7.cells[0].paragraphs[0].add_run("Marks").bold = True
    row7.cells[1].text = pos_val
    row7.cells[2].text = neg_val
    
    question_text = q.get("question", "")
    if bold_labels and question_text:
        question_text = _boldify_text(question_text)

    format_mapping = [
        (row0.cells[1], question_text),
        (table.rows[2].cells[1], q.get("option1", "")),
        (table.rows[3].cells[1], q.get("option2", "")),
        (table.rows[4].cells[1], q.get("option3", "")),
        (table.rows[5].cells[1], q.get("option4", "")),
        (row6.cells[1], q.get("solution", ""))
    ]
    
    for cell, value in format_mapping:
        if cell.paragraphs:
            cell.paragraphs[0].clear()
        
        if value and '[IMAGE_PLACEHOLDER' in value:
            para = cell.paragraphs[0] if cell.paragraphs else cell.add_paragraph()
            _inject_image_into_paragraph(para, value, session_id, image_base_dir)
        else:
            if not cell.paragraphs:
                cell.add_paragraph()
            process_cell_text_with_tables(cell, value, doc=doc, session_id=session_id, image_base_dir=image_base_dir)

    for row in table.rows:
        for cell in row.cells:
             for side in ("top", "bottom", "left", "right"):
                 set_cell_border(cell, side)

    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(8)

def convert_text_to_docx_bytes(raw_text, session_id=None, image_base_dir=None, shuffle_mode='off', table_format='appx', positive_marks="1", negative_marks="0", font_name='Hind Vadodara', bold_labels=False):
    if image_base_dir is None:
        image_base_dir = IMAGE_BASE_DIR

    # Auto-detect: if content is actually a JSON array, use JSON converter
    stripped = raw_text.strip()
    if stripped.startswith('['):
        try:
            test_parse = json.loads(stripped)
            if isinstance(test_parse, list) and len(test_parse) > 0 and isinstance(test_parse[0], dict) and 'q' in test_parse[0]:
                return convert_json_to_docx_bytes(stripped, session_id=session_id, image_base_dir=image_base_dir, table_format=table_format, positive_marks=positive_marks, negative_marks=negative_marks, font_name=font_name, bold_labels=bold_labels)
        except (json.JSONDecodeError, ValueError):
            pass

    if "Question*" not in raw_text:
        raw_text = style1_to_style2(raw_text)
    blocks = parse_blocks(raw_text)
    questions = [block_to_dict(b) for b in blocks]
    
    for q in questions:
        q["positive"] = positive_marks
        q["negative"] = negative_marks
    # Apply smart shuffle on dict-format questions
    if shuffle_mode in ('smart', 'basic'):
        questions = _shuffle_dict_questions(questions, shuffle_mode)

    doc = Document()
    section = doc.sections[0]
    section.left_margin = Inches(0.7)
    section.right_margin = Inches(0.7)
    section.top_margin = Inches(0.5)
    section.bottom_margin = Inches(0.5)

    try:
        style = doc.styles['Normal']
        font = style.font
        font.name = font_name
        font.size = Pt(11)
        rFonts = style.element.get_or_add_rPr().get_or_add_rFonts()
        rFonts.set(qn('w:cs'), font_name)
        rFonts.set(qn('w:eastAsia'), font_name)
    except:
        pass

    tables_per_page = 3
    for idx, q in enumerate(questions):
        if table_format == 'classplus':
            add_classplus_table(doc, q, session_id=session_id, image_base_dir=image_base_dir, bold_labels=bold_labels)
        else:
            add_table(doc, q, session_id=session_id, image_base_dir=image_base_dir, bold_labels=bold_labels)
        if (idx + 1) % tables_per_page == 0 and idx != len(questions) - 1:
            doc.add_page_break()

    f = io.BytesIO()
    doc.save(f)
    f.seek(0)
    return f

def convert_json_to_final_docx_bytes(input_json_str, template_path=None, shuffle=True, shuffle_mode='basic', include_explanations=False, two_column_options=False, answer_below_question=False, solution_below_question=False, session_id=None, image_base_dir=None, font_name='Hind Vadodara', bold_labels=False, q_numbering_style='q1_dot'):
    """
    Convert a JSON MCQ array directly to a FINAL formatted Word document.
    Uses generate_docx_output() so it supports templates, shuffle, two-col,
    answer-below-question, solutions section, etc. — identical to Stage 2.

    Each JSON item format:
      {"q": "...", "opt": ["A","B","C","D"], "ans": 2, "sol": "...", "pm": 1, "nm": 0}
    """
    if image_base_dir is None:
        image_base_dir = IMAGE_BASE_DIR

    try:
        mcq_data = json.loads(input_json_str)
    except Exception:
        mcq_data = []

    # Convert JSON items → MCQ dicts compatible with generate_docx_output
    # generate_docx_output expects dicts with:
    #   question_elements, options_data, answer, solution_elements, source_doc (optional)
    # We build simple text-based structures (no XML elements — plain text runs)
    from docx.oxml import OxmlElement as _OxmlElement
    from docx.oxml.ns import qn as _qn

    def _make_p_element(text):
        """
        Create a <w:p> XML element with formatted runs.
        Supports: **bold**, __underline__, **__bold+underline__**
        """
        from lxml import etree
        WNS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'

        p = etree.Element(f'{{{WNS}}}p')

        # Use state machine for formatting tags to support nesting
        # Ignore sequences of 3 or more characters (like ______) so they act as literal blanks
        tokens = re.split(r'((?<!\*)\*\*(?!\*)|(?<!_)__(?!_)|(?<!#)##(?!#))', text or '')
        is_bold = False
        is_underline = False
        is_red = False
        
        for token in tokens:
            if token == '**':
                is_bold = not is_bold
            elif token == '__':
                is_underline = not is_underline
            elif token == '##':
                is_red = not is_red
            elif token:
                r = etree.SubElement(p, f'{{{WNS}}}r')
                
                # Build rPr (run properties) only if formatting needed
                if is_bold or is_underline or is_red:
                    rPr = etree.SubElement(r, f'{{{WNS}}}rPr')
                    if is_bold:
                        etree.SubElement(rPr, f'{{{WNS}}}b')
                        etree.SubElement(rPr, f'{{{WNS}}}bCs')
                    if is_underline:
                        u_el = etree.SubElement(rPr, f'{{{WNS}}}u')
                        u_el.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val', 'single')
                    if is_red:
                        c_el = etree.SubElement(rPr, f'{{{WNS}}}color')
                        c_el.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val', 'FF0000')

                # Handle tab and newline characters correctly
                parts = re.split(r'(\t|\n)', token)
                for part in parts:
                    if part == '\t':
                        etree.SubElement(r, f'{{{WNS}}}tab')
                    elif part == '\n':
                        etree.SubElement(r, f'{{{WNS}}}br')
                    elif part:
                        t = etree.SubElement(r, f'{{{WNS}}}t')
                        t.text = part
                        t.attrib[XML_SPACE] = 'preserve'

        # Fallback: empty paragraph if no matches
        if len(p) == 0:
            r = etree.SubElement(p, f'{{{WNS}}}r')
            t = etree.SubElement(r, f'{{{WNS}}}t')
            t.text = ''
            t.attrib[XML_SPACE] = 'preserve'

        return p

    mcqs = []
    for item in mcq_data:
        q_text = item.get("q", "")
        opts = item.get("opt", [])
        ans_num = item.get("ans")
        sol_text = item.get("sol", "")

        # Build question_elements as a single paragraph containing line breaks
        q_text_real = q_text.replace("\\n", "\n")
        question_elements = [_make_p_element(q_text_real)] if q_text_real else [_make_p_element("")]

        # Build options_data
        options_data = []
        for opt_text in opts:
            opt_text_real = str(opt_text).replace("\\n", "\n")
            opt_elements = [_make_p_element(opt_text_real)] if opt_text_real else [_make_p_element("")]
            options_data.append({"elements": opt_elements, "text": str(opt_text)})

        # Build solution_elements
        sol_text_real = sol_text.replace("\\n", "\n")
        solution_elements = [_make_p_element(sol_text_real)] if sol_text_real else []

        ans_str = str(ans_num) if ans_num is not None else ""

        mcqs.append({
            "question_elements": question_elements,
            "question_text": q_text,
            "options_data": options_data,
            "answer": ans_str,
            "solution_elements": solution_elements,
            "source_doc": None,  # no source doc — we created elements from scratch
        })

    # Use a temp file for generate_docx_output (it saves to path)
    import tempfile, io as _io
    tmp = tempfile.NamedTemporaryFile(suffix=".docx", delete=False)
    tmp.close()

    try:
        generate_docx_output(
            mcqs,
            tmp.name,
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
        with open(tmp.name, "rb") as f:
            result = _io.BytesIO(f.read())
        result.seek(0)
    finally:
        try:
            os.remove(tmp.name)
        except Exception:
            pass

    return result


def convert_json_to_docx_bytes(input_json_str, session_id=None, image_base_dir=None, table_format='appx', positive_marks="1", negative_marks="0", font_name='Hind Vadodara', bold_labels=False):
    if image_base_dir is None:
        image_base_dir = IMAGE_BASE_DIR
        
    try:
        mcq_data = json.loads(input_json_str)
    except:
        mcq_data = []

    questions = []
    for m in mcq_data:
        ans_num = m.get("ans")
        ans_str = str(ans_num) if ans_num is not None else ""
        opts = m.get("opt", ["", "", "", ""])
        questions.append({
            "question": m.get("q", ""),
            "type": m.get("type", "multiple choice"),
            "option1": opts[0] if len(opts) > 0 else "",
            "option2": opts[1] if len(opts) > 1 else "",
            "option3": opts[2] if len(opts) > 2 else "",
            "option4": opts[3] if len(opts) > 3 else "",
            "answer": ans_str,
            "solution": m.get("sol", ""),
            "positive": str(positive_marks),
            "negative": str(negative_marks)
        })

    doc = Document()
    section = doc.sections[0]
    section.left_margin = Inches(0.7)
    section.right_margin = Inches(0.7)
    section.top_margin = Inches(0.5)
    section.bottom_margin = Inches(0.5)

    try:
        style = doc.styles['Normal']
        font = style.font
        font.name = font_name
        font.size = Pt(11)
        rFonts = style.element.get_or_add_rPr().get_or_add_rFonts()
        rFonts.set(qn('w:cs'), font_name)
        rFonts.set(qn('w:eastAsia'), font_name)
    except:
        pass

    tables_per_page = 3
    for idx, q in enumerate(questions):
        if table_format == 'classplus':
            add_classplus_table(doc, q, session_id=session_id, image_base_dir=image_base_dir, bold_labels=bold_labels)
        else:
            add_table(doc, q, session_id=session_id, image_base_dir=image_base_dir, bold_labels=bold_labels)
        if (idx + 1) % tables_per_page == 0 and idx != len(questions) - 1:
            doc.add_page_break()

    f = io.BytesIO()
    doc.save(f)
    f.seek(0)
    return f

def convert_table_to_format2(docx_path, font_name='Hind Vadodara', bold_labels=False):
    """
    Convert a table-format .docx (internal MCQ table format) into
    Format 2 Beta: a clean, readable MCQ worksheet layout.
    
    Output format per question:
      {num}. {Question}
      A. {Option1}  B. {Option2}  C. {Option3}  D. {Option4}
      Answer {Letter}
      Solution.
      {Solution text}
    
    Images embedded in table cells are extracted and placed inline.
    Returns io.BytesIO of the generated .docx.
    """
    if not os.path.exists(docx_path):
        return None

    # Extract MCQs using existing extraction logic (preserves rich elements + images)
    mcqs = extract_mcqs_from_docx(docx_path)
    if not mcqs:
        return None

    # Create output document
    doc = Document()
    section = doc.sections[0]
    section.left_margin = Inches(0.7)
    section.right_margin = Inches(0.7)
    section.top_margin = Inches(0.5)
    section.bottom_margin = Inches(0.5)

    try:
        style = doc.styles['Normal']
        font = style.font
        font.name = font_name
        font.size = Pt(11)
        rFonts = style.element.get_or_add_rPr().get_or_add_rFonts()
        rFonts.set(qn('w:cs'), font_name)
        rFonts.set(qn('w:eastAsia'), font_name)
    except:
        pass

    option_labels = ['A', 'B', 'C', 'D', 'E', 'F']

    for i, item in enumerate(mcqs):
        q_num = i + 1
        source_doc = item.get('source_doc')
        question_elements = item.get('question_elements', [])
        options_data = item.get('options_data', [])
        answer_str = item.get('answer', '')
        solution_elements = item.get('solution_elements', [])

        # --- QUESTION ---
        # Write "Q_NUM. " prefix, then append question elements with rich content
        prefix_text = f"{q_num}. "
        for idx_el, el in enumerate(question_elements):
            if idx_el == 0:
                if el.tag.endswith('p'):
                    append_element(doc, el, source_doc)
                    p = doc.paragraphs[-1]
                    if prefix_text:
                        r = p.add_run()
                        r.text = prefix_text
                        r.bold = True
                        pPr = p._element.find(qn('w:pPr'))
                        if pPr is not None:
                            pPr.addnext(r._element)
                        else:
                            p._element.insert(0, r._element)
                    if bold_labels:
                        make_element_bold(p._element)
                else:
                    p_lbl = doc.add_paragraph()
                    r_lbl = p_lbl.add_run(prefix_text)
                    r_lbl.bold = True
                    p_lbl.paragraph_format.space_after = Pt(0)
                    if bold_labels:
                        make_element_bold(p_lbl._element)
                    append_element(doc, el, source_doc)
                    if bold_labels and el.tag.endswith('tbl'):
                        make_element_bold(doc.tables[-1]._element)
            else:
                append_element(doc, el, source_doc)
                if bold_labels:
                    if el.tag.endswith('p'):
                        make_element_bold(doc.paragraphs[-1]._element)
                    elif el.tag.endswith('tbl'):
                        make_element_bold(doc.tables[-1]._element)

        # --- OPTIONS ---
        for j, opt in enumerate(options_data):
            label = option_labels[j] if j < len(option_labels) else f"{j+1}"
            label_text = f"{label}. "
            opt_elements = opt.get('elements', [])

            if not opt_elements:
                # Fallback: plain text option
                p_opt = doc.add_paragraph()
                r_opt = p_opt.add_run(f"{label_text}{opt.get('text', '')}")
                r_opt.bold = False
                p_opt.paragraph_format.space_after = Pt(1)
                continue

            for idx_el, el in enumerate(opt_elements):
                if idx_el == 0:
                    if el.tag.endswith('p'):
                        append_element(doc, el, source_doc)
                        p = doc.paragraphs[-1]
                        r = p.add_run()
                        r.text = label_text
                        r.bold = False
                        p._element.insert(0, r._element)
                        p.paragraph_format.space_after = Pt(1)
                    else:
                        p_lbl = doc.add_paragraph()
                        r_lbl = p_lbl.add_run(label_text)
                        r_lbl.bold = False
                        p_lbl.paragraph_format.space_after = Pt(0)
                        append_element(doc, el, source_doc)
                else:
                    append_element(doc, el, source_doc)

        # --- ANSWER ---
        # User explicitly requested to convert 1,2,3,4 to A,B,C,D
        try:
            ans_digit = ''.join(filter(str.isdigit, str(answer_str)))
            correct_idx = int(ans_digit) - 1
            if 0 <= correct_idx < len(option_labels):
                correct_letter = option_labels[correct_idx]
            else:
                correct_letter = answer_str
        except (ValueError, TypeError):
            correct_letter = answer_str

        ans_para = doc.add_paragraph()
        ans_run = ans_para.add_run(f"Answer {correct_letter}")
        ans_run.bold = True
        ans_para.paragraph_format.space_after = Pt(4)

        # --- SOLUTION ---
        if solution_elements:
            sol_heading = doc.add_paragraph()
            sol_run = sol_heading.add_run("Solution.")
            sol_run.bold = True
            sol_heading.paragraph_format.space_after = Pt(2)

            for el in solution_elements:
                append_element(doc, el, source_doc)

        # --- SEPARATOR between questions ---
        # Add page break every 3 questions if needed, but DO NOT add empty paragraphs
        if (q_num) % 3 == 0 and q_num != len(mcqs):
            doc.add_page_break()

    # Save to BytesIO
    f = io.BytesIO()
    doc.save(f)
    f.seek(0)
    return f

