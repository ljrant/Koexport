// ==UserScript==
// @name         Abitti CSV/XLSX FAST API grades + notes import/export
// @namespace    https://chat.openai.com/
// @version      28.1-annotation-import-fixes
// @description  Fast Abitti CSV/XLSX import using Abitti APIs. Imports grades, notes and native annotations, exports CSV with LaTeX, and returns completed grading in bulk.
// @match        https://oma.abitti.fi/school/grading/*
// @run-at       document-idle
// @grant        none
// @require      https://cdn.jsdelivr.net/npm/papaparse@5.4.1/papaparse.min.js
// @require      https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js
// ==/UserScript==

(function () {
  'use strict';

  const IMPORT_BTN_ID = 'abitti-import-csv-btn';
  const EXPORT_BTN_ID = 'abitti-export-csv-btn';
  const EXPORT_ALL_BTN_ID = 'abitti-export-all-csv-btn';
  const CLEAR_GRADES_BTN_ID = 'abitti-clear-grades-btn';
  const CLEAR_ALL_NOTES_BTN_ID = 'abitti-clear-all-notes-btn';
  const CLEAR_NOTES_BTN_ID = 'abitti-clear-notes-btn';
  const REVERT_QUESTION_BTN_ID = 'abitti-revert-question-btn';
  const REVERT_ALL_BTN_ID = 'abitti-revert-all-btn';
  const STOP_BTN_ID = 'abitti-stop-csv-btn';
  const FILE_INPUT_ID = 'abitti-import-csv-file';

  const CLEAR_ANNOTATIONS_ID = 'abitti-clear-annotations';
  const CLEAR_ALL_ANNOTATIONS_ID = 'abitti-clear-all-annotations';

  const IMPORT_PARALLEL_REQUESTS = 6;
  const CLEAR_PARALLEL_REQUESTS = 6;

  let stopRequested = false;
  let buttonsBusy = false;
  let cachedStudentAnswers = null;
  let cachedStudentAnswersExamId = null;

  function textClean(text) {
    return String(text || '')
      .replace(/\u00a0/g, ' ')
      .replace(/[ \t]+/g, ' ')
      .replace(/\n{3,}/g, '\n\n')
      .trim();
  }

  function csvClean(text) {
    return String(text || '')
      .replace(/\u00a0/g, ' ')
      .replace(/\r\n/g, '\n')
      .replace(/\r/g, '\n')
      .replace(/\n+/g, ' ')
      .replace(/[ \t]+/g, ' ')
      .trim();
  }

  function decodeHtml(html) {
    if (!html) return '';

    const div = document.createElement('div');
    div.innerHTML = String(html);

    return textClean(div.textContent || div.innerText || '');
  }

  // Preserve Abitti math images as original LaTeX in student answers.
  function decodeAnswerHtml(html) {
    if (!html) return '';

    const template = document.createElement('template');
    template.innerHTML = String(html);
    const root = template.content;

    for (const img of root.querySelectorAll('img[src]')) {
      let url;
      try {
        url = new URL(img.getAttribute('src'), location.href);
      } catch (_) {
        continue;
      }
      if (!url.pathname.endsWith('/math.svg')) continue;

      const latex = img.getAttribute('alt') || url.searchParams.get('latex');
      if (latex) img.replaceWith(document.createTextNode(`$${latex}$`));
    }

    for (const br of root.querySelectorAll('br')) {
      br.replaceWith(document.createTextNode('\n'));
    }
    for (const block of root.querySelectorAll('p, div, li, blockquote, h1, h2, h3, h4, h5, h6')) {
      block.append(document.createTextNode('\n'));
    }
    return (root.textContent || '').trim();
  }

  function sanitizeFilePart(text) {
    return String(text || 'export')
      .replace(/[<>:"/\\|?*\x00-\x1F]/g, '_')
      .replace(/\s+/g, '_')
      .slice(0, 80);
  }

  function getUrlParts() {
    const parts = location.pathname.split('/').filter(Boolean);

    return {
      examId: parts[2] || '',
      studentId: parts[3] || '',
      question: parts[4] || ''
    };
  }

  function currentExamId() {
    return getUrlParts().examId;
  }

  function currentQuestion() {
    return getUrlParts().question;
  }

  function getSelectedQuestionFromHeader() {
    const selected = document.querySelector(
      '#scoreTable thead tr.questionNumberRow th .wrapper.selected'
    );

    if (!selected) return '';

    const textNode = [...selected.childNodes]
      .find(n => n.nodeType === Node.TEXT_NODE);

    return String(textNode?.textContent || '').trim();
  }

  function getActiveQuestion() {
    return currentQuestion() || getSelectedQuestionFromHeader();
  }

  async function runPool(items, limit, worker) {
    const results = new Array(items.length);
    let nextIndex = 0;

    async function runner() {
      while (nextIndex < items.length && !stopRequested) {
        const index = nextIndex++;
        results[index] = await worker(items[index], index);
      }
    }

    const runners = Array.from(
      { length: Math.min(limit, items.length) },
      () => runner()
    );

    await Promise.all(runners);
    return results;
  }

  function rowsToImportRecords(rows) {
    const records = [];
    const headers = (rows?.[0] || []).map(x => String(x ?? '').replace(/^\uFEFF/, '').trim().toLowerCase());
    const annotationCol = headers.indexOf('annotations');
    const gradeCol = headers.indexOf('grade');
    const noteCol = headers.indexOf('notes');
    const referenceCol = headers.indexOf('annotation_text');
    const attachmentCol = headers.indexOf('attachments');
    const seen = new Set();

    for (const row of (rows || []).slice(1)) {
      const cells = Array.isArray(row) ? row : [row];

      const cleaned = cells.map(cell =>
        String(cell ?? '')
          .replace(/^\uFEFF/, '')
          .trim()
      );

      const studentId = cleaned[0] || '';

      let grade = '';
      let note = '';

      /*
        Supported CSV/XLSX import formats:

        Export-style:
        student_id ; answer_text ; grade ; notes

        Minimal:
        student_id ; grade ; notes

        answer_text is ignored.

        XLSX:
        - first worksheet is used
        - first row is treated as header
      */

      if (annotationCol >= 0) {
        if (gradeCol < 0 || noteCol < 0) throw new Error('Annotation imports require grade and notes headers.');
        grade = cleaned[gradeCol] || '';
        note = cleaned[noteCol] || '';
      } else if (cleaned.length >= 4) {
        grade = cleaned[2] || '';
        note = cleaned.slice(3).join(';').trim();
      } else if (cleaned.length >= 3) {
        grade = cleaned[1] || '';
        note = cleaned.slice(2).join(';').trim();
      } else if (cleaned.length >= 2) {
        grade = cleaned[1] || '';
        note = '';
      }

      if (!studentId) continue;

      if (seen.has(studentId)) throw new Error(`Duplicate student row: ${studentId}`);
      seen.add(studentId);
      records.push({
        studentId, grade, note,
        exportedAnswer: annotationCol >= 0 && gradeCol === 2 ? String(cells[1] ?? '') : null,
        annotations: annotationCol < 0 ? '' : cleaned[annotationCol] || '',
        reference: referenceCol < 0 ? null : String(cells[referenceCol] ?? ''),
        attachments: attachmentCol < 0 ? null : String(cells[attachmentCol] ?? '')
      });
    }

    return records;
  }

  function parseCsv(file) {
    return new Promise((resolve, reject) => {
      Papa.parse(file, {
        header: false,
        skipEmptyLines: true,
        delimiter: ';',
        quoteChar: '"',
        escapeChar: '"',

        complete: result => {
          if (result.errors?.length) {
            reject(
              new Error(
                result.errors.map(e => e.message).join('; ')
              )
            );
            return;
          }

          resolve(rowsToImportRecords(result.data || []));
        },

        error: reject
      });
    });
  }

  async function parseXlsx(file) {
    if (typeof XLSX === 'undefined') {
      throw new Error('XLSX library is not available.');
    }

    const arrayBuffer = await file.arrayBuffer();

    const workbook = XLSX.read(arrayBuffer, {
      type: 'array'
    });

    const firstSheetName = workbook.SheetNames?.[0];

    if (!firstSheetName) {
      throw new Error(
        'The Excel workbook contains no worksheets.'
      );
    }

    const worksheet = workbook.Sheets[firstSheetName];

    const rows = XLSX.utils.sheet_to_json(
      worksheet,
      {
        header: 1,
        raw: false,
        defval: '',
        blankrows: false
      }
    );

    return rowsToImportRecords(rows);
  }

  async function parseImportFile(file) {
    const name = String(file?.name || '').toLowerCase();

    if (name.endsWith('.xlsx')) {
      return parseXlsx(file);
    }

    if (name.endsWith('.csv')) {
      return parseCsv(file);
    }

    throw new Error(
      'Unsupported file type. Select a .csv or .xlsx file.'
    );
  }

  async function fetchStudentAnswersApi(
    examId,
    forceRefresh = false
  ) {
    if (
      !forceRefresh &&
      cachedStudentAnswers &&
      cachedStudentAnswersExamId === examId
    ) {
      return cachedStudentAnswers;
    }

    const response = await fetch(
      `/exam-api/grading/${encodeURIComponent(examId)}/student-answers`,
      {
        method: 'GET',
        credentials: 'include',
        cache: 'no-store',
        headers: {
          Accept: 'application/json'
        }
      }
    );

    if (!response.ok) {
      throw new Error(
        `Student answers API failed: ${response.status} ${response.statusText}`
      );
    }

    const data = await response.json();

    cachedStudentAnswers = data;
    cachedStudentAnswersExamId = examId;

    return data;
  }

  function clearStudentAnswersCache() {
    cachedStudentAnswers = null;
    cachedStudentAnswersExamId = null;
  }

  function getStudentIdFromApiStudent(student) {
    return String(
      student?.studentAnonIdentifier ??
      student?.studentId ??
      student?.anonIdentifier ??
      ''
    ).trim();
  }

  function getDisplayNumberFromApiAnswer(answer) {
    return String(
      answer?.displayNumber ??
      answer?.questionNumber ??
      answer?.number ??
      ''
    ).trim();
  }

  function getAnswerIdFromApiAnswer(answer) {
    return String(
      answer?.answerId ??
      answer?.id ??
      answer?.answer_id ??
      ''
    ).trim();
  }

  function buildAnswerLookup(data) {
    const lookup = new Map();

    for (const student of data?.students || []) {
      const studentId = getStudentIdFromApiStudent(student);

      if (!studentId) continue;

      for (const answer of student.answers || []) {
        const question =
          getDisplayNumberFromApiAnswer(answer);

        const answerId =
          getAnswerIdFromApiAnswer(answer);

        if (!question || !answerId) continue;

        lookup.set(
          `${studentId}|||${question}`,
          {
            student,
            answer,
            studentId,
            question,
            answerId
          }
        );
      }
    }

    return lookup;
  }

  function lookupApiAnswer(
    lookup,
    studentId,
    question
  ) {
    return (
      lookup.get(
        `${String(studentId).trim()}|||${String(question).trim()}`
      ) || null
    );
  }

  function parseScoreValue(value) {
    const raw = String(value ?? '').trim();

    if (raw === '') {
      return null;
    }

    const normalized =
      raw.replace(',', '.');

    const num =
      Number(normalized);

    if (!Number.isFinite(num)) {
      throw new Error(
        `Invalid grade value "${value}"`
      );
    }

    return num;
  }

  async function postScoreByAnswerId(
    answerId,
    scoreValue
  ) {
    const response = await fetch(
      `/exam-api/grading/scores/${encodeURIComponent(answerId)}`,
      {
        method: 'POST',
        credentials: 'include',
        cache: 'no-store',
        headers: {
          Accept: '*/*',
          'Content-Type': 'application/json'
        },
        body: JSON.stringify({
          scoreValue,
          versionNumber: null
        })
      }
    );

    let body = '';

    try {
      body = await response.text();
    } catch (_) {}

    return {
      ok: response.ok,
      status: response.status,
      statusText: response.statusText,
      body
    };
  }

  async function postCommentByAnswerId(
    answerId,
    comment
  ) {
    const response = await fetch(
      `/exam-api/grading/comments/${encodeURIComponent(answerId)}`,
      {
        method: 'POST',
        credentials: 'include',
        cache: 'no-store',
        headers: {
          Accept: '*/*',
          'Content-Type': 'application/json'
        },
        body: JSON.stringify({
          comment: String(comment ?? '')
        })
      }
    );

    let body = '';

    try {
      body = await response.text();
    } catch (_) {}

    return {
      ok:
        response.status === 204 ||
        response.ok,

      status: response.status,
      statusText: response.statusText,
      body
    };
  }

  function getQuestionOrder() {
    return [
      ...document.querySelectorAll(
        '#scoreTable thead tr.questionNumberRow th'
      )
    ]
      .map(th => {
        const wrapper =
          th.querySelector('.wrapper');

        if (!wrapper) return null;

        const textNode =
          [...wrapper.childNodes]
            .find(
              n =>
                n.nodeType ===
                Node.TEXT_NODE
            );

        const label =
          String(
            textNode?.textContent || ''
          ).trim();

        if (
          !label ||
          label === 'AA' ||
          label === 'Σ'
        ) {
          return null;
        }

        return label;
      })
      .filter(Boolean);
  }

  function getQuestionIndex(question) {
    return getQuestionOrder()
      .indexOf(question);
  }

  function getStudentRows() {
    return [
      ...document.querySelectorAll(
        '#scoreTable tbody tr.student'
      )
    ];
  }

  function getStudentRowByCode(studentId) {
    return getStudentRows()
      .find(
        row =>
          String(
            row.querySelector(
              '.studentCode'
            )?.textContent || ''
          ).trim() ===
          String(studentId)
      );
  }

  function getQuestionCellForStudent(
    studentId,
    question
  ) {
    const row =
      getStudentRowByCode(studentId);

    if (!row) return null;

    const index =
      getQuestionIndex(question);

    if (index < 0) return null;

    return [
      ...row.querySelectorAll(
        'td.answerScore'
      )
    ][index] || null;
  }

  function updateVisibleGradeCell(
    studentId,
    question,
    grade
  ) {
    const cell =
      getQuestionCellForStudent(
        studentId,
        question
      );

    const input =
      cell?.querySelector(
        'input.scorePoints'
      );

    if (input) {
      input.value =
        String(grade ?? '');

      input.defaultValue =
        String(grade ?? '');
    }
  }

  function markNoteSavedInTable(
    studentId,
    question,
    note
  ) {
    const cell =
      getQuestionCellForStudent(
        studentId,
        question
      );

    if (!cell) return;

    let marker =
      cell.querySelector(
        '.abitti-csv-note-marker'
      );

    if (!marker) {
      marker =
        document.createElement('div');

      marker.className =
        'abitti-csv-note-marker';

      marker.style.fontSize = '10px';
      marker.style.lineHeight = '1';
      marker.style.marginTop = '2px';
      marker.style.opacity = '0.8';
      marker.textContent = '📝';

      cell.appendChild(marker);
    }

    cell.title =
      `Note saved by CSV/XLSX import:\n${note}`;
  }

  function clearVisibleNoteMarker(
    studentId,
    question
  ) {
    const cell =
      getQuestionCellForStudent(
        studentId,
        question
      );

    if (!cell) return;

    const marker =
      cell.querySelector(
        '.abitti-csv-note-marker'
      );

    if (marker) {
      marker.remove();
    }

    cell.title = '';
  }


  // Index model inferred from native TESTposition: images occupy one UTF-16
  // code unit, BR elements occupy zero. Complex HTML is not yet verified.
  function annotationReference(answer) {
    const template = document.createElement('template');
    template.innerHTML = String(answer?.content?.value ?? answer?.content?.html ?? answer?.content?.text ?? '');
    const attachments = [];
    for (const img of template.content.querySelectorAll('img')) {
      const src = img.getAttribute('src') || '';
      let latex = null;
      try {
        const url = new URL(src, location.href);
        if (url.pathname.endsWith('/math.svg')) latex = img.getAttribute('alt') || url.searchParams.get('latex');
      } catch (_) {}
      attachments.push({attachmentIndex: attachments.length, latex, ...(latex === null ? {src, alt: img.getAttribute('alt') || ''} : {})});
      img.replaceWith(document.createTextNode('\uFFFC'));
    }
    // Build a readable matching stream and map its UTF-16 units to native offsets.
    let text = '', readable = '', offsets = [];
    function append(value, native) {
      for (let i = 0; i < value.length; i++) {
        offsets.push(native ? text.length : null);
        readable += value[i];
        if (native) text += value[i];
      }
    }
    function walk(node) {
      if (node.nodeType === 3) { append(node.nodeValue || '', true); return; }
      if (node.nodeType === 1 && node.tagName === 'BR') { append('\n', false); return; }
      for (const child of node.childNodes) walk(child);
      if (node.nodeType === 1 && /^(P|DIV|LI|BLOCKQUOTE|H[1-6])$/.test(node.tagName)) append('\n', false);
    }
    walk(template.content);
    return {text, attachments, readable, offsets};
  }

  function existingAnnotations(answer) {
    const value = answer?.metadata?.annotations;
    if (value == null) return [];
    if (!Array.isArray(value)) throw new Error('Unexpected existing annotation format');
    return value;
  }

  function annotationKey(a) {
    // Canonical property order for exact duplicate detection.
    return JSON.stringify(Object.fromEntries(Object.keys(a).sort().map(k => [k, a[k]])));
  }

  function validateAnnotation(a, ref) {
    if (!a || typeof a !== 'object' || Array.isArray(a) || typeof a.message !== 'string' || !a.message.trim()) throw new Error('Annotation requires a nonempty message');
    if (a.type === 'text') {
      if (!Number.isInteger(a.startIndex) || !Number.isInteger(a.length) || a.startIndex < 0 || a.length < 1 || a.startIndex + a.length > ref.text.length) throw new Error('Text annotation outside answer bounds');
    } else if (a.type === 'rect') {
      if (!Number.isInteger(a.attachmentIndex) || a.attachmentIndex < 0 || a.attachmentIndex >= ref.attachments.length) throw new Error('Invalid attachmentIndex');
      if (![a.x,a.y,a.width,a.height].every(Number.isFinite) || a.x < 0 || a.y < 0 || a.width <= 0 || a.height <= 0 || a.x+a.width > 1+1e-9 || a.y+a.height > 1+1e-9) throw new Error('Invalid normalized rectangle');
    } else throw new Error('Unsupported annotation type');
  }

  async function saveAnnotations(answerId, answer, annotations) {
    if (answer.metadata != null && (typeof answer.metadata !== 'object' || Array.isArray(answer.metadata))) throw new Error('Unexpected metadata format');
    const response = await fetch(`/exam-api/grading/metadata/${encodeURIComponent(answerId)}`, {
      method: 'POST', credentials: 'include', cache: 'no-store',
      headers: {Accept: '*/*', 'Content-Type': 'application/json'},
      body: JSON.stringify({metadata: {...(answer.metadata || {}), annotations}})
    });
    if (!response.ok || response.redirected) throw new Error(`Metadata API HTTP ${response.status}`);
  }

  // Match whitespace-normalized text, retaining native offsets.
  // Never guess which occurrence is meant, or silently span an image.
  function normalizeMapped(value, offsets) {
    let text = '', map = [];
    for (let i = 0; i < value.length; i++) {
      const whitespace = /\s/u.test(value[i]);
      if (whitespace && text.endsWith(' ')) {
        if (offsets[i] !== null) map[map.length - 1].end = offsets[i];
      } else {
        text += whitespace ? ' ' : value[i];
        map.push({start: offsets[i], end: offsets[i]});
      }
    }
    return {text, map};
  }

  function selectOccurrence(matches, occurrence, label) {
    if (!matches.length) throw new Error(label + ' not found');
    if (occurrence !== undefined) {
      if (!Number.isInteger(occurrence) || occurrence < 1 || occurrence > matches.length) throw new Error('Invalid occurrence for ' + label);
      return matches[occurrence - 1];
    }
    if (matches.length !== 1) throw new Error('Ambiguous ' + label + ': specify occurrence (1-based)');
    return matches[0];
  }

  function convertAnnotation(a, ref) {
    if (!a || typeof a !== 'object' || Array.isArray(a)) throw new Error('Invalid annotation object');
    const hasQuote = Object.prototype.hasOwnProperty.call(a, 'quote');
    const hasLatex = Object.prototype.hasOwnProperty.call(a, 'latex');
    if (!hasQuote && !hasLatex) return a;
    if (hasQuote && hasLatex || a.type !== undefined) throw new Error('Use exactly one annotation format');
    if (hasLatex) {
      if (typeof a.latex !== 'string' || !a.latex.trim()) throw new Error('LaTeX must be nonempty');
      const matches = ref.attachments.filter(item => item.latex === a.latex);
      const item = selectOccurrence(matches, a.occurrence, 'LaTeX formula');
      return {type:'rect', attachmentIndex:item.attachmentIndex, x:0, y:0, width:1, height:1, message:a.message};
    }
    if (typeof a.quote !== 'string' || !a.quote.trim() || a.quote.includes('\uFFFC')) throw new Error('Quote must contain ordinary text; use latex for formulas');
    // Normalize both sides consistently so occurrence numbering includes NBSP
    // and ordinary-space variants in document order.
    const normalized = normalizeMapped(ref.readable, ref.offsets);
    const quote = a.quote.replace(/\s+/gu, ' ').trim();
    const matches = [];
    for (let pos = normalized.text.indexOf(quote); pos !== -1; pos = normalized.text.indexOf(quote, pos + 1)) {
      const selected = normalized.map.slice(pos, pos + quote.length);
      const native = selected.flatMap(x => [x.start, x.end]).filter(x => x !== null);
      if (!native.length) continue;
      const startIndex = native[0], end = native[native.length - 1] + 1;
      if (ref.text.slice(startIndex, end).includes('\uFFFC')) continue;
      matches.push({startIndex, length:end - startIndex});
    }
    const match = selectOccurrence(matches, a.occurrence, 'quotation');
    return {type:'text', ...match, message:a.message};
  }

  function normalizeAnswerForComparison(value) {
    // Whitespace only: never normalize wording, punctuation or LaTeX commands.
    // Preserve whitespace inside math spans when comparing answer snapshots.
    return String(value ?? '').split(/(\$[^$]*\$)/g).map((part, i) =>
      i % 2 ? part : part.replace(/\s+/gu, ' ')
    ).join('').trim();
  }

  function prepareAnnotations(record, answer) {
    const incoming = JSON.parse(record.annotations);
    if (!Array.isArray(incoming)) throw new Error('Annotations must be a JSON array');
    if (!incoming.length) return null;
    const ref = annotationReference(answer);
    if (record.exportedAnswer != null && record.reference == null && normalizeAnswerForComparison(record.exportedAnswer) !== normalizeAnswerForComparison(getAnswerTextFromAnswer(answer))) throw new Error('Exported answer differs from current answer');
    if (record.reference !== null && record.reference !== ref.text) throw new Error('Annotation reference differs from current answer');
    if (record.attachments !== null && JSON.stringify(JSON.parse(record.attachments)) !== JSON.stringify(ref.attachments)) throw new Error('Attachment reference differs from current answer');
    const merged = [...existingAnnotations(answer)];
    const keys = new Set(merged.map(annotationKey));
    let added = 0, duplicates = 0;
    const errors = [];
    for (const [index, item] of incoming.entries()) {
      try {
        const a = convertAnnotation(item, ref);
        validateAnnotation(a, ref);
        const key = annotationKey(a);
        if (!keys.has(key)) { keys.add(key); merged.push(a); added++; }
        else duplicates++;
      } catch (e) {
        errors.push({index: index + 1, annotation: item, error: e.message});
      }
    }
    return {merged, added, duplicates, errors};
  }

  async function verifyAnnotations(examId, expected) {
    if (!expected.size) return '';
    const fresh = await fetchStudentAnswersApi(examId, true);
    const byId = new Map(fresh.students.flatMap(s => (s.answers || []).map(a => [getAnswerIdFromApiAnswer(a), a])));
    let verified = 0;
    for (const [id, wanted] of expected) {
      const answer = byId.get(id);
      if (!answer) continue;
      const actual = existingAnnotations(answer).map(annotationKey).sort();
      if (JSON.stringify(actual) === JSON.stringify(wanted.map(annotationKey).sort())) verified++;
    }
    return `\nAnnotation writes verified: ${verified}/${expected.size}`;
  }

  async function clearAnnotationsBulk(all) {
    if (buttonsBusy) return;
    const examId = currentExamId(), question = getActiveQuestion();
    if (!examId || (!all && !question)) return alert('Select an exam and question.');
    stopRequested = false;
    setButtonsBusy(true, 'Loading annotations...');
    const expected = new Map();
    let failed = 0;
    try {
      const data = await fetchStudentAnswersApi(examId, true);
      const items = [...new Map(data.students.flatMap(s => (s.answers || []).filter(a => all || getDisplayNumberFromApiAnswer(a) === question).map(a => [getAnswerIdFromApiAnswer(a), a]))).entries()].filter(([id,a]) => id && existingAnnotations(a).length);
      if (!items.length) return alert('No annotations found.');
      if (stopRequested || currentExamId() !== examId || !confirm(`Delete all targeted annotations from ${items.length} answers (${all ? 'whole exam' : question})? General notes and grades are not explicitly changed. Cannot be undone by this script.`)) return;
      await runPool(items, CLEAR_PARALLEL_REQUESTS, async ([id, answer]) => {
        if (currentExamId() !== examId) { stopRequested = true; return; }
        try { await saveAnnotations(id, answer, []); expected.set(id, []); }
        catch (e) { failed++; console.warn('[Abitti] Clear annotation failed', id, e); }
      });
      let verification = '';
      try { verification = await verifyAnnotations(examId, expected); } catch (e) { verification = '\nVerification failed: ' + e.message; }
      alert(`Annotation clearing: ${expected.size} successful requests, ${failed} failed, ${items.length-expected.size-failed} not attempted.${verification}\nRefresh the page.`);
    } catch (e) { alert('Clear annotations failed: ' + e.message); }
    finally { clearStudentAnswersCache(); setButtonsBusy(false); }
  }

  async function importRecords(records) {
    const examId =
      currentExamId();

    const question =
      getActiveQuestion();

    if (!examId) {
      alert(
        'Could not detect exam ID.'
      );
      return;
    }

    if (!question) {
      alert(
        'Could not detect current question. Open/select a specific question first, for example 7.9.'
      );
      return;
    }

    stopRequested = false;

    setButtonsBusy(
      true,
      'Loading answer IDs...'
    );

    const stats = {
      total: records.length,
      grades: 0,
      notes: 0,
      skipped: 0,
      missingAnswerIds: [],
      failedGrades: [],
      failedNotes: [],
      annotations: 0,
      annotationDuplicates: 0,
      failedAnnotations: []
    };
    const expectedAnnotations = new Map();

    try {
      const data =
        await fetchStudentAnswersApi(
          examId,
          true
        );

      const lookup =
        buildAnswerLookup(data);

      await runPool(
        records,
        IMPORT_PARALLEL_REQUESTS,

        async (record, index) => {
          if (currentExamId() !== examId || getActiveQuestion() !== question) { stopRequested = true; return; }
          const importButton =
            document.getElementById(
              IMPORT_BTN_ID
            );

          if (importButton) {
            importButton.textContent =
              `Importing ${index + 1}/${records.length}`;
          }

          if (
            record.grade === '' &&
            record.note === '' && !record.annotations
          ) {
            stats.skipped++;
            return;
          }

          const apiItem =
            lookupApiAnswer(
              lookup,
              record.studentId,
              question
            );

          if (!apiItem?.answerId) {
            stats.missingAnswerIds
              .push(record.studentId);

            if (record.grade !== '') {
              stats.failedGrades
                .push(record.studentId);
            }

            if (record.note !== '') {
              stats.failedNotes
                .push(record.studentId);
            }

            return;
          }

          if (record.annotations && !stopRequested) {
            try {
              const prepared = prepareAnnotations(record, apiItem.answer);
              if (prepared) {
                stats.annotationDuplicates += prepared.duplicates;
                for (const failure of prepared.errors) {
                  stats.failedAnnotations.push(`${record.studentId}, annotation #${failure.index}: ${failure.error}`);
                  console.warn('[Koexport] Annotation rejected:', {studentId:record.studentId, answerId:apiItem.answerId, question, ...failure});
                }
                if (prepared.added && !stopRequested && currentExamId() === examId && getActiveQuestion() === question) {
                  await saveAnnotations(apiItem.answerId, apiItem.answer, prepared.merged);
                  expectedAnnotations.set(apiItem.answerId, prepared.merged);
                  stats.annotations += prepared.added;
                }
              }
            } catch (e) {
              stats.failedAnnotations.push(`${record.studentId}: ${e.message}`);
              console.warn('[Koexport] Annotation row rejected or save failed:', {studentId:record.studentId, answerId:apiItem.answerId, question, error:e.message});
            }
          }

          if (record.grade !== '' && !stopRequested) {
            try {
              const result =
                await postScoreByAnswerId(
                  apiItem.answerId,
                  parseScoreValue(
                    record.grade
                  )
                );

              if (result.ok) {
                stats.grades++;

                updateVisibleGradeCell(
                  record.studentId,
                  question,
                  record.grade
                );
              } else {
                stats.failedGrades
                  .push(
                    record.studentId
                  );

                console.warn(
                  '[Abitti CSV/XLSX] Grade API failed:',
                  {
                    studentId:
                      record.studentId,
                    answerId:
                      apiItem.answerId,
                    result
                  }
                );
              }
            } catch (err) {
              stats.failedGrades
                .push(
                  record.studentId
                );

              console.warn(
                '[Abitti CSV/XLSX] Grade import error:',
                {
                  studentId:
                    record.studentId,
                  answerId:
                    apiItem.answerId,
                  error: err
                }
              );
            }
          }

          if (record.note !== '' && !stopRequested) {
            try {
              const result =
                await postCommentByAnswerId(
                  apiItem.answerId,
                  record.note
                );

              if (result.ok) {
                stats.notes++;

                markNoteSavedInTable(
                  record.studentId,
                  question,
                  record.note
                );
              } else {
                stats.failedNotes
                  .push(
                    record.studentId
                  );

                console.warn(
                  '[Abitti CSV/XLSX] Note API failed:',
                  {
                    studentId:
                      record.studentId,
                    answerId:
                      apiItem.answerId,
                    note:
                      record.note,
                    result
                  }
                );
              }
            } catch (err) {
              stats.failedNotes
                .push(
                  record.studentId
                );

              console.warn(
                '[Abitti CSV/XLSX] Note import error:',
                {
                  studentId:
                    record.studentId,
                  answerId:
                    apiItem.answerId,
                  note:
                    record.note,
                  error: err
                }
              );
            }
          }
        }
      );

      let annotationVerification = '';
      try { annotationVerification = await verifyAnnotations(examId, expectedAnnotations); }
      catch (e) { annotationVerification = '\nAnnotation verification failed: ' + e.message; }
      clearStudentAnswersCache();

      alert(
        `${stopRequested ? 'Stopped' : 'Done'} FAST API import for question ${question}.\n\n` +
        `Total rows: ${stats.total}\n` +
        `Grades saved: ${stats.grades}\n` +
        `Notes saved: ${stats.notes}\n` +
        `New annotations submitted: ${stats.annotations}\n` +
        `Duplicate annotations skipped: ${stats.annotationDuplicates}\n` +
        `Annotation errors: ${stats.failedAnnotations.length}\n` +
        (stats.failedAnnotations.length ? `Annotation errors: ${stats.failedAnnotations.join('; ')}\n` : '') +
        annotationVerification + '\n' +
        (
          stats.skipped
            ? `Skipped empty rows: ${stats.skipped}\n`
            : ''
        ) +
        (
          stats.missingAnswerIds.length
            ? `Missing answer IDs: ${stats.missingAnswerIds.join(', ')}\n`
            : ''
        ) +
        (
          stats.failedGrades.length
            ? `Failed grades: ${stats.failedGrades.join(', ')}\n`
            : ''
        ) +
        (
          stats.failedNotes.length
            ? `Failed notes: ${stats.failedNotes.join(', ')}\n`
            : ''
        ) +
        (
          stats.notes > 0
            ? '\nNotes may appear only after page refresh.'
            : ''
        )
      );
    } catch (err) {
      console.error(
        '[Abitti CSV/XLSX] Import failed:',
        err
      );

      alert(
        `Import failed: ${err.message}`
      );
    } finally {
      setButtonsBusy(false);
    }
  }

  function getAnswerTextFromAnswer(answer) {
    if (!answer) return '';

    const value =
      answer.content?.value ??
      answer.content?.html ??
      answer.content?.text ??
      answer.answerText ??
      answer.answer_text ??
      answer.text ??
      answer.value ??
      '';

    return decodeAnswerHtml(value);
  }

  function getCommentFromAnswer(answer) {
    if (!answer) return '';

    return textClean(
      answer.comment ??
      answer.note ??
      answer.feedback ??
      answer.teacherComment ??
      answer.teacher_comment ??
      ''
    );
  }

  function getScoreFromAnswer(answer) {
    if (!answer) return '';

    return String(
      answer.scoreValue ??
      answer.score ??
      answer.points ??
      answer.valueScore ??
      ''
    ).trim();
  }

  function getQuestionHeader(
    question,
    data
  ) {
    const q =
      String(question || '').trim();

    for (
      const student
      of data?.students || []
    ) {
      const answer =
        (student.answers || [])
          .find(
            a =>
              getDisplayNumberFromApiAnswer(
                a
              ) === q
          );

      if (!answer) continue;

      const candidates = [
        answer.questionText,
        answer.question_text,
        answer.questionTitle,
        answer.question_title,
        answer.title,
        answer.name,
        answer.label,
        answer.prompt,
        answer.question?.text,
        answer.question?.title,
        answer.question?.prompt,
        answer.question?.content?.value,
        answer.question?.content?.html
      ];

      for (
        const candidate
        of candidates
      ) {
        const cleaned =
          decodeHtml(candidate);

        if (
          cleaned &&
          cleaned.length > 3
        ) {
          return csvClean(
            `${q} - ${cleaned}`
          );
        }
      }
    }

    return q;
  }

  function buildCurrentQuestionRowsFromApi(
    data,
    question
  ) {
    const answerHeader =
      getQuestionHeader(
        question,
        data
      );

    const rows = [
      [
        'student_id',
        answerHeader,
        'grade',
        'notes', 'annotations'
      ]
    ];

    const students = [
      ...(data?.students || [])
    ];

    students.sort(
      (a, b) => {
        const aName =
          `${a.lastName || ''} ${a.firstNames || ''}`
            .trim();

        const bName =
          `${b.lastName || ''} ${b.firstNames || ''}`
            .trim();

        return aName.localeCompare(
          bName,
          undefined,
          {
            numeric: true
          }
        );
      }
    );

    for (
      const student
      of students
    ) {
      const studentId =
        getStudentIdFromApiStudent(
          student
        );

      const answer =
        (student.answers || [])
          .find(
            a =>
              getDisplayNumberFromApiAnswer(
                a
              ) ===
              String(question).trim()
          );

      const annotations = existingAnnotations(answer);
      rows.push([
        studentId,
        getAnswerTextFromAnswer(
          answer
        ),
        getScoreFromAnswer(
          answer
        ),
        getCommentFromAnswer(
          answer
        ),
        annotations.length ? JSON.stringify(annotations) : ''
      ]);
    }

    return rows;
  }

  function downloadCsv(
    filename,
    rows
  ) {
    const cleanedRows =
      rows.map(
        (row, rowIndex) =>
          row.map(
            (cell, columnIndex) =>
              rowIndex > 0 && (columnIndex === 1 || columnIndex >= 4)
                ? String(cell ?? '')
                : csvClean(cell)
          )
      );

    const csv =
      Papa.unparse(
        cleanedRows,
        {
          delimiter: ';',
          quotes: true,
          header: false,
          newline: '\r\n',
          escapeChar: '"',
          quoteChar: '"'
        }
      );

    const blob =
      new Blob(
        ['\uFEFF' + csv],
        {
          type:
            'text/csv;charset=utf-8'
        }
      );

    const url =
      URL.createObjectURL(
        blob
      );

    const a =
      document.createElement('a');

    a.href = url;
    a.download = filename;

    document.body.appendChild(a);
    a.click();

    setTimeout(
      () => {
        a.remove();

        URL.revokeObjectURL(
          url
        );
      },
      0
    );
  }

  async function exportCurrentQuestionCsv() {
    const examId =
      currentExamId();

    const question =
      getActiveQuestion();

    if (!examId) {
      alert(
        'Could not detect exam ID.'
      );
      return;
    }

    if (!question) {
      alert(
        'Could not detect current question. Open/select a question first.'
      );
      return;
    }

    stopRequested = false;

    setButtonsBusy(
      true,
      'Fast API export...'
    );

    try {
      const data =
        await fetchStudentAnswersApi(
          examId,
          true
        );

      const rows =
        buildCurrentQuestionRowsFromApi(
          data,
          question
        );

      const examTitle =
        sanitizeFilePart(
          data?.exam?.title ||
          examId
        );

      const safeQuestion =
        sanitizeFilePart(
          question
        );

      const filename =
        `abitti-export-${examTitle}-${safeQuestion}.csv`;

      downloadCsv(
        filename,
        rows
      );

      const nonEmptyAnswers =
        rows
          .slice(1)
          .filter(
            row => row[1]
          ).length;

      const nonEmptyNotes =
        rows
          .slice(1)
          .filter(
            row => row[3]
          ).length;

      alert(
        `Done FAST API export for question ${question}.\n\n` +
        `Rows exported: ${rows.length - 1}\n` +
        `Student answers fetched: ${nonEmptyAnswers}\n` +
        `Non-empty notes fetched: ${nonEmptyNotes}\n\n` +
        `Saved as:\n${filename}`
      );
    } catch (err) {
      console.error(
        '[Abitti CSV] Export failed:',
        err
      );

      alert(
        `Export failed: ${err.message}`
      );
    } finally {
      setButtonsBusy(false);
    }
  }

  async function exportAllQuestionsCsv() {
    if (buttonsBusy) return;
    const examId = currentExamId();
    if (!examId) return alert('Could not detect exam ID.');
    stopRequested = false;
    setButtonsBusy(true, 'Loading all answers...');
    let requested = 0;
    try {
      const data = await fetchStudentAnswersApi(examId, true);
      if (stopRequested || currentExamId() !== examId) return;
      if (!Array.isArray(data?.students)) throw new Error('Unexpected answer data');
      const questions = new Set(getQuestionOrder());
      for (const student of data.students) {
        for (const answer of student.answers || []) {
          const q = getDisplayNumberFromApiAnswer(answer);
          if (q && q !== 'AA' && q !== 'Σ') questions.add(q);
        }
      }
      const ordered = [...questions].sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
      if (!ordered.length) return alert('No questions found.');
      const examTitle = sanitizeFilePart(data?.exam?.title || examId);
      const usedNames = new Set();
      for (const question of ordered) {
        if (stopRequested || currentExamId() !== examId) break;
        const base = `abitti-export-${examTitle}-${sanitizeFilePart(question)}`;
        let filename = `${base}.csv`;
        let suffix = 2;
        while (usedNames.has(filename.toLowerCase())) filename = `${base}-${suffix++}.csv`;
        usedNames.add(filename.toLowerCase());
        const rows = buildCurrentQuestionRowsFromApi(data, question);
        downloadCsv(filename, rows);
        requested++;
        setButtonsBusy(true, `Exporting ${requested}/${ordered.length}...`);
        if (requested < ordered.length) await new Promise(resolve => setTimeout(resolve, 300));
      }
      alert(`${requested === ordered.length ? 'Finished' : 'Stopped'}: requested ${requested}/${ordered.length} CSV downloads.\n\nAllow multiple automatic downloads if your browser prompts you. Check your Downloads folder; the script cannot verify that the browser saved every file.`);
    } catch (error) {
      console.error('[Abitti CSV] All questions export failed:', error);
      alert(`Export failed after ${requested} download requests: ${error.message}`);
    } finally {
      setButtonsBusy(false);
    }
  }

  async function clearAllGradesForCurrentQuestion() {
    const examId =
      currentExamId();

    const question =
      getActiveQuestion();

    if (!examId) {
      alert(
        'Could not detect exam ID.'
      );
      return;
    }

    if (!question) {
      alert(
        'Could not detect current question. Open/select a question first.'
      );
      return;
    }

    const confirmed =
      confirm(
        `Clear ALL grades for question ${question}?\n\n` +
        `This will use Abitti’s score API directly.\n\n` +
        `This cannot be undone by this script.`
      );

    if (!confirmed) return;

    stopRequested = false;

    setButtonsBusy(
      true,
      'Loading answer IDs...'
    );

    try {
      const data =
        await fetchStudentAnswersApi(
          examId,
          true
        );

      const items =
        [...buildAnswerLookup(data).values()]
          .filter(
            item =>
              item.question === question &&
              item.answerId
          );

      let cleared = 0;

      const failed = [];

      await runPool(
        items,
        CLEAR_PARALLEL_REQUESTS,

        async (item, index) => {
          const importButton =
            document.getElementById(
              IMPORT_BTN_ID
            );

          if (importButton) {
            importButton.textContent =
              `Clearing grades ${index + 1}/${items.length}`;
          }

          try {
            const result =
              await postScoreByAnswerId(
                item.answerId,
                null
              );

            if (result.ok) {
              cleared++;

              updateVisibleGradeCell(
                item.studentId,
                question,
                ''
              );
            } else {
              failed.push(
                item.studentId
              );
            }
          } catch (_) {
            failed.push(
              item.studentId
            );
          }
        }
      );

      clearStudentAnswersCache();

      alert(
        `${stopRequested ? 'Stopped' : 'Done'} clearing grades for question ${question}.\n\n` +
        `Grades cleared: ${cleared}\n` +
        (
          failed.length
            ? `Failed: ${failed.join(', ')}`
            : ''
        )
      );
    } catch (err) {
      console.error(
        '[Abitti CSV] Clear grades failed:',
        err
      );

      alert(
        `Clear grades failed: ${err.message}`
      );
    } finally {
      setButtonsBusy(false);
    }
  }

  async function clearAllNotesForCurrentQuestion() {
    const examId =
      currentExamId();

    const question =
      getActiveQuestion();

    if (!examId) {
      alert(
        'Could not detect exam ID.'
      );
      return;
    }

    if (!question) {
      alert(
        'Could not detect current question. Open/select a question first.'
      );
      return;
    }

    const confirmed =
      confirm(
        `Clear ALL notes for question ${question}?\n\n` +
        `This will use Abitti’s comments API directly.\n\n` +
        `This cannot be undone by this script.`
      );

    if (!confirmed) return;

    stopRequested = false;

    setButtonsBusy(
      true,
      'Loading answer IDs...'
    );

    try {
      const data =
        await fetchStudentAnswersApi(
          examId,
          true
        );

      const items =
        [...buildAnswerLookup(data).values()]
          .filter(
            item =>
              item.question === question &&
              item.answerId
          );

      let cleared = 0;

      const failed = [];

      await runPool(
        items,
        CLEAR_PARALLEL_REQUESTS,

        async (item, index) => {
          const importButton =
            document.getElementById(
              IMPORT_BTN_ID
            );

          if (importButton) {
            importButton.textContent =
              `Clearing notes ${index + 1}/${items.length}`;
          }

          try {
            const result =
              await postCommentByAnswerId(
                item.answerId,
                ''
              );

            if (result.ok) {
              cleared++;

              clearVisibleNoteMarker(
                item.studentId,
                question
              );
            } else {
              failed.push(
                item.studentId
              );
            }
          } catch (_) {
            failed.push(
              item.studentId
            );
          }
        }
      );

      clearStudentAnswersCache();

      alert(
        `${stopRequested ? 'Stopped' : 'Done'} clearing notes for question ${question}.\n\n` +
        `Notes cleared: ${cleared}\n` +
        (
          failed.length
            ? `Failed: ${failed.join(', ')}`
            : ''
        ) +
        (
          cleared > 0
            ? '\n\nNotes may appear cleared only after page refresh.'
            : ''
        )
      );
    } catch (err) {
      console.error(
        '[Abitti CSV] Clear notes failed:',
        err
      );

      alert(
        `Clear notes failed: ${err.message}`
      );
    } finally {
      setButtonsBusy(false);
    }
  }

  async function clearAllNotesForExam() {
    if (buttonsBusy) return;
    const examId = currentExamId();
    if (!examId) return alert('Could not detect exam ID.');
    stopRequested = false;
    setButtonsBusy(true, 'Loading exam notes...');
    try {
      const data = await fetchStudentAnswersApi(examId, true);
      if (stopRequested || currentExamId() !== examId) return;
      if (!Array.isArray(data?.students)) throw new Error('Unexpected answer data');
      const byId = new Map();
      for (const student of data.students) {
        for (const answer of student.answers || []) {
          const answerId = getAnswerIdFromApiAnswer(answer);
          if (answerId) byId.set(answerId, {
            answerId, studentId: getStudentIdFromApiStudent(student),
            question: getDisplayNumberFromApiAnswer(answer)
          });
        }
      }
      const items = [...byId.values()];
      if (!items.length) return alert('No answer IDs found.');
      if (!confirm(`Clear ALL notes for the ENTIRE exam?\n\n${items.length} answers across all questions will be processed, including answers with no notes.\n\nScores and grading status will not be explicitly changed. This cannot be undone by this script.`)) return;
      let cleared = 0;
      const failed = [];
      await runPool(items, CLEAR_PARALLEL_REQUESTS, async item => {
        if (currentExamId() !== examId) { stopRequested = true; return; }
        try {
          const result = await postCommentByAnswerId(item.answerId, '');
          if (!result.ok) throw new Error(`HTTP ${result.status}`);
          cleared++;
          if (currentExamId() === examId) clearVisibleNoteMarker(item.studentId, item.question);
        } catch (error) {
          failed.push(item.answerId);
          console.warn('[Abitti] Clear exam note failed:', item.answerId, error);
        }
        setButtonsBusy(true, `Clearing exam notes ${cleared + failed.length}/${items.length}`);
        if (stopRequested) {
          const stop = document.getElementById(STOP_BTN_ID);
          if (stop) stop.disabled = true;
        }
      });
      alert(`${stopRequested ? 'Stopped' : 'Done'} clearing exam notes.\n\nTotal answers: ${items.length}\nSuccessful requests: ${cleared}\nFailed: ${failed.length}\nNot processed: ${items.length - cleared - failed.length}\n\nRefresh the page to see updated notes. Failed answer IDs are logged in the console.`);
    } catch (error) {
      console.error('[Abitti] Clear exam notes failed:', error);
      alert(`Clear exam notes failed: ${error.message}`);
    } finally {
      clearStudentAnswersCache();
      setButtonsBusy(false);
    }
  }

  async function revertGradingBulk(allQuestions) {
    if (buttonsBusy) return;
    const examId = currentExamId();
    const question = getActiveQuestion();
    if (!examId || (!allQuestions && !question)) {
      alert('Open an exam and select a question first.');
      return;
    }

    const scope = allQuestions ? 'all questions' : `question ${question}`;
    stopRequested = false;
    setButtonsBusy(true, 'Loading grading status...');
    let attempted = 0;
    let succeeded = 0;
    const failures = [];
    try {
      const data = await fetchStudentAnswersApi(examId, true);
      const scoped = [...buildAnswerLookup(data).values()]
        .filter(item => allQuestions || item.question === question);
      const eligible = scoped.filter(({ answer }) =>
        answer.pregradingFinishedAt != null &&
        answer.isAutoGradeable === false &&
        answer.userCanScore === false
      );
      const items = [...new Map(eligible.map(item => [item.answerId, item])).values()];
      if (stopRequested) return;
      if (!items.length) {
        alert(`No eligible completed answers in ${scope}.`);
        return;
      }
      if (!confirm(`Palauta arvosteltavaksi: ${scope}?\n\n` +
        `Answers to return: ${items.length}\n` +
        `Other answers excluded: ${scoped.length - eligible.length}\n\n` +
        'Existing scores and notes are not explicitly changed by this script. ' +
        'Abitti controls the effects of returning grading. Continue?')) return;

      const progressButton = document.getElementById(IMPORT_BTN_ID);
      if (progressButton) progressButton.textContent = `Returning 0/${items.length}`;
      await runPool(items, CLEAR_PARALLEL_REQUESTS, async item => {
        if (currentExamId() !== examId) {
          stopRequested = true;
          return;
        }
        try {
          const response = await fetch(
            `/exam-api/grading/scores/${encodeURIComponent(item.answerId)}/revert-grading-finished`,
            {
              method: 'POST',
              credentials: 'include',
              cache: 'no-store',
              headers: { Accept: '*/*', 'Content-Type': 'application/json' }
            }
          );
          if (!response.ok || response.redirected) {
            throw new Error(`HTTP ${response.status}${response.redirected ? ' (redirected)' : ''}`);
          }
          succeeded++;
        } catch (error) {
          failures.push({ question: item.question, answerId: item.answerId, error: String(error) });
        } finally {
          attempted++;
          if (progressButton) progressButton.textContent = `Returning ${attempted}/${items.length}`;
        }
      });
      clearStudentAnswersCache();
      if (failures.length) console.warn('[Abitti] Return grading failures:', failures);
      // Verify using fresh API data rather than assuming a successful HTTP response changed status.
      let verification = '';
      try {
        const fresh = await fetchStudentAnswersApi(examId, true);
        const byId = new Map([...buildAnswerLookup(fresh).values()].map(item => [item.answerId, item.answer]));
        const verified = items.filter(item => {
          const answer = byId.get(item.answerId);
          return answer && answer.pregradingFinishedAt === null && answer.userCanScore === true;
        }).length;
        verification = `\nVerified awaiting grading: ${verified}/${items.length}`;
      } catch (error) {
        verification = '\nCould not verify final status: ' + error.message;
      }
      alert(`${stopRequested ? 'Stopped' : 'Finished'}: ${scope}\n\n` +
        `Eligible answers: ${items.length}\n` +
        `Successful requests: ${succeeded}\n` +
        `Failed requests: ${failures.length}\n` +
        `Not attempted: ${items.length - attempted}\n` +
        `Other answers excluded: ${scoped.length - eligible.length}` + verification +
        '\n\nRefresh the page to update the grading view.');
    } catch (error) {
      console.error('[Abitti] Bulk return failed:', error);
      alert(`Bulk return failed: ${error.message}`);
    } finally {
      clearStudentAnswersCache();
      setButtonsBusy(false);
    }
  }

  function setButtonsBusy(
    isBusy,
    text
  ) {
    buttonsBusy = isBusy;
    for (const id of [REVERT_QUESTION_BTN_ID, REVERT_ALL_BTN_ID, CLEAR_ALL_NOTES_BTN_ID, EXPORT_ALL_BTN_ID, CLEAR_ANNOTATIONS_ID, CLEAR_ALL_ANNOTATIONS_ID]) {
      const button = document.getElementById(id);
      if (button) button.disabled = isBusy;
    }
    const importButton =
      document.getElementById(
        IMPORT_BTN_ID
      );

    const exportButton =
      document.getElementById(
        EXPORT_BTN_ID
      );

    const clearGradesButton =
      document.getElementById(
        CLEAR_GRADES_BTN_ID
      );

    const clearNotesButton =
      document.getElementById(
        CLEAR_NOTES_BTN_ID
      );

    const stopButton =
      document.getElementById(
        STOP_BTN_ID
      );

    if (importButton) {
      importButton.disabled =
        isBusy;

      if (text) {
        importButton.textContent =
          text;
      } else if (!isBusy) {
        importButton.textContent =
          'Import CSV/XLSX';
      }
    }

    if (exportButton) {
      exportButton.disabled =
        isBusy;
    }

    if (clearGradesButton) {
      clearGradesButton.disabled =
        isBusy;
    }

    if (clearNotesButton) {
      clearNotesButton.disabled =
        isBusy;
    }

    if (stopButton) {
      stopButton.disabled =
        !isBusy;

      if (!isBusy) {
        stopButton.textContent =
          'Stop';
      }
    }
  }

  function addButtons() {
    if (
      document.getElementById(
        IMPORT_BTN_ID
      )
    ) {
      return;
    }

    const target =
      document.querySelector(
        '.answer-and-scores .score-margin'
      ) ||
      document.querySelector(
        '.answer-and-scores'
      ) ||
      document.querySelector(
        '#scoreScroller'
      ) ||
      document.querySelector(
        '#grading-view'
      ) ||
      document.body;

    const box =
      document.createElement('div');

    box.style.margin =
      '0 0 10px 0';

    box.style.display =
      'flex';

    box.style.gap =
      '6px';

    box.style.position =
      'sticky';

    box.style.top =
      '0';

    box.style.zIndex =
      '9999';

    box.style.background =
      'white';

    box.style.padding =
      '6px';

    box.style.flexWrap =
      'wrap';

    function makeButton(
      id,
      text,
      flex
    ) {
      const button =
        document.createElement(
          'button'
        );

      button.id = id;
      button.type = 'button';
      button.textContent = text;
      button.style.flex = flex;
      button.style.padding = '8px';
      button.style.fontWeight = '600';

      return button;
    }

    const importButton =
      makeButton(
        IMPORT_BTN_ID,
        'Import CSV/XLSX',
        '1 1 170px'
      );

    const exportButton =
      makeButton(
        EXPORT_BTN_ID,
        'Export CSV',
        '0 0 120px'
      );

    const exportAllButton = makeButton(
      EXPORT_ALL_BTN_ID, 'Export all questions (CSV)', '1 1 200px'
    );
    exportAllButton.disabled = buttonsBusy;
    exportAllButton.addEventListener('click', exportAllQuestionsCsv);

    const clearGradesButton =
      makeButton(
        CLEAR_GRADES_BTN_ID,
        'Clear grades',
        '0 0 120px'
      );

    const clearNotesButton =
      makeButton(
        CLEAR_NOTES_BTN_ID,
        'Clear notes',
        '0 0 120px'
      );

    const stopButton =
      makeButton(
        STOP_BTN_ID,
        'Stop',
        '0 0 80px'
      );

    stopButton.disabled = true;

    const clearAllNotesButton = makeButton(
      CLEAR_ALL_NOTES_BTN_ID, 'Clear all notes – whole exam', '1 1 200px'
    );
    clearAllNotesButton.disabled = buttonsBusy;
    clearAllNotesButton.addEventListener('click', clearAllNotesForExam);

    const revertQuestionButton = makeButton(
      REVERT_QUESTION_BTN_ID, 'Palauta arvosteltavaksi – kysymys', '1 1 220px'
    );
    const revertAllButton = makeButton(
      REVERT_ALL_BTN_ID, 'Palauta arvosteltavaksi – kaikki', '1 1 220px'
    );
    revertQuestionButton.addEventListener('click', () => revertGradingBulk(false));
    revertAllButton.addEventListener('click', () => revertGradingBulk(true));
    revertQuestionButton.disabled = buttonsBusy;
    revertAllButton.disabled = buttonsBusy;

    const input =
      document.createElement(
        'input'
      );

    input.id =
      FILE_INPUT_ID;

    input.type =
      'file';

    input.accept =
      '.csv,.xlsx,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

    input.style.display =
      'none';

    importButton.addEventListener(
      'click',
      () => {
        stopRequested = false;
        input.click();
      }
    );

    exportButton.addEventListener(
      'click',
      exportCurrentQuestionCsv
    );

    clearGradesButton.addEventListener(
      'click',
      clearAllGradesForCurrentQuestion
    );

    clearNotesButton.addEventListener(
      'click',
      clearAllNotesForCurrentQuestion
    );

    stopButton.addEventListener(
      'click',
      () => {
        stopRequested = true;

        stopButton.textContent =
          'Stopping...';

        stopButton.disabled = true;
      }
    );

    input.addEventListener(
      'change',

      async () => {
        const file =
          input.files?.[0];

        if (!file) return;

        try {
          stopRequested = false;

          setButtonsBusy(
            true,
            'Reading file...'
          );

          const records =
            await parseImportFile(
              file
            );

          if (!records.length) {
            alert(
              'No valid CSV/XLSX rows found.\n\n' +
              'Supported formats:\n' +
              'student_id;answer_text;grade;notes\n' +
              'student_id;grade;notes'
            );

            return;
          }

          await importRecords(
            records
          );
        } catch (err) {
          console.error(
            '[Abitti CSV/XLSX] Import failed:',
            err
          );

          alert(
            `Import failed: ${err.message}`
          );
        } finally {
          input.value = '';

          setButtonsBusy(false);
        }
      }
    );

    box.appendChild(
      importButton
    );

    box.appendChild(
      exportButton
    );
    box.appendChild(exportAllButton);

    box.appendChild(
      clearGradesButton
    );

    box.appendChild(
      clearNotesButton
    );

    box.appendChild(clearAllNotesButton);
    for (const [id, label, all] of [[CLEAR_ANNOTATIONS_ID, 'Clear annotations – question', false], [CLEAR_ALL_ANNOTATIONS_ID, 'Clear annotations – whole exam', true]]) {
      const button = makeButton(id, label, '1 1 200px');
      button.disabled = buttonsBusy;
      button.addEventListener('click', () => clearAnnotationsBulk(all));
      box.appendChild(button);
    }
    box.appendChild(revertQuestionButton);
    box.appendChild(revertAllButton);

    box.appendChild(
      stopButton
    );

    box.appendChild(
      input
    );

    target.prepend(box);
  }

  function boot() {
    addButtons();

    const observer =
      new MutationObserver(
        () => {
          if (
            !document.getElementById(
              IMPORT_BTN_ID
            )
          ) {
            addButtons();
          }
        }
      );

    observer.observe(
      document.body,
      {
        childList: true,
        subtree: true
      }
    );
  }

  if (
    document.readyState ===
    'loading'
  ) {
    document.addEventListener(
      'DOMContentLoaded',
      boot,
      {
        once: true
      }
    );
  } else {
    boot();
  }
})();
