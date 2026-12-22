/* 고객 엑셀 대량등록 — 항목 연결 엔진 (브라우저용 테스트 시안)
   원본 서버 코드 app/customer_excel_smart.py 의 analyze / mapping_report / build_preview 를
   사설 서버 없이 브라우저에서 그대로 계산하도록 옮긴 것. (2026-12-22 시안용, 저장 없음)
   · 값은 모두 가상 샘플이며, 실제 고객 데이터베이스에는 아무것도 쓰지 않는다. */
(function () {
  'use strict';
  var D = window.DEMO_DATA;

  var TARGETS = D.TARGETS;                    // [['name','고객명'], ...]
  var LABELS = {}; TARGETS.forEach(function (t) { LABELS[t[0]] = t[1]; });
  var MERGE = D.MERGE, SKIP = D.SKIP;
  LABELS[MERGE] = '비고에 합치기'; LABELS[SKIP] = '사용 안 함';
  var SINGLE = new Set(D.SINGLE);
  var ALIAS = D.ALIAS;
  var INTEREST_TYPES = D.INTEREST_TYPES, TRADE_TYPES = D.TRADE_TYPES;
  var ROLE_TYPES = D.ROLE_TYPES, ROLE_SINGLE = D.ROLE_SINGLE;
  var CARRIER_SET = new Set(D.CARRIER_WORDS);
  var ROLE_SET = new Set(D.ROLE_WORDS);
  var NON_NAME = new Set(D.NON_NAME_KO);
  var SURNAMES = new Set(D.KOREAN_SURNAMES.split(''));
  var NO_WORDS = D.NO_WORDS, YES_WORDS = D.YES_WORDS;
  var BLANK_GROUP = new Set(D.BLANK_GROUP_WORDS);
  var MOBILE_PREFIX = ['010', '011', '016', '017', '018', '019'];
  var CLIP_MARKS = '…(이하 생략)';

  // ── 글자 도구 ────────────────────────────────────────────────
  function normHeader(text) {
    var s = String(text == null ? '' : text).trim().toLowerCase();
    s = s.replace(/\([^)]*\)|\[[^\]]*\]/g, '');
    s = s.replace(/[\s.,:;·•_\-/\\|*'"`~!@#$%^&+=?<>]/g, '');
    return s;
  }
  function digits(s) { return String(s == null ? '' : s).replace(/[^0-9]/g, ''); }
  function clip(text, limit) {
    var s = text == null ? '' : String(text);
    if (s.length <= limit) return s;
    var keep = Math.max(0, limit - CLIP_MARKS.length);
    return s.slice(0, keep) + CLIP_MARKS;
  }
  function colLetter(i) {
    var n = i + 1, out = '';
    while (n > 0) { var m = (n - 1) % 26; out = String.fromCharCode(65 + m) + out; n = Math.floor((n - 1) / 26); }
    return out;
  }

  // ── 휴대전화번호 ─────────────────────────────────────────────
  function phoneDigits(s) {
    var t = String(s == null ? '' : s).replace(/[\s()\-.]/g, '');
    if (!t || !/^\+?\d+$/.test(t)) return null;
    if (t.indexOf('+82') === 0) t = '0' + t.slice(3);
    var d = digits(t);
    if (!d) return null;
    if (d.length === 10 && d.indexOf('10') === 0) d = '0' + d;
    if (d.length !== 10 && d.length !== 11) return null;
    var ok = MOBILE_PREFIX.some(function (p) { return d.indexOf(p) === 0; });
    if (!ok) return null;
    return d;
  }
  function phoneLike(s) { return phoneDigits(s) !== null; }
  function normalizePhone(raw) {
    var d = phoneDigits(raw);
    if (d !== null) {
      var orig = digits(raw);
      var corrected = orig.charAt(0) !== '0' || orig.indexOf('82') === 0;
      return { phone: d, corrected: corrected };
    }
    var dg = digits(raw);
    if (!dg) return { phone: null, corrected: false };
    return { phone: dg, corrected: false };
  }
  function formatPhone(phone) {
    var p = digits(phone);
    if (!p) return '';
    if (p.length === 11 && p.slice(0, 2) === '01') return p.slice(0, 3) + '-' + p.slice(3, 7) + '-' + p.slice(7);
    if (p.length === 10) return p.slice(0, 3) + '-' + p.slice(3, 6) + '-' + p.slice(6);
    return p;
  }

  // ── 날짜 ────────────────────────────────────────────────────
  function pad2(n) { return (n < 10 ? '0' : '') + n; }
  function mkDate(y, mo, d) {
    if (!(mo >= 1 && mo <= 12 && d >= 1 && d <= 31)) return null;
    var maxYear = new Date().getFullYear() + 1;
    if (!(y >= 1980 && y <= maxYear)) return null;
    var dt = new Date(Date.UTC(y, mo - 1, d));
    if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) return null;
    return String(y).padStart(4, '0') + '-' + pad2(mo) + '-' + pad2(d);
  }
  function parseDate(raw) {
    if (raw == null || raw === '') return { value: null, changed: false };
    if (Object.prototype.toString.call(raw) === '[object Date]' && !isNaN(raw.getTime())) {
      return { value: raw.getFullYear() + '-' + pad2(raw.getMonth() + 1) + '-' + pad2(raw.getDate()), changed: false };
    }
    var s = String(raw).trim();
    if (!s) return { value: null, changed: false };
    var orig = s;
    if (/^\d{5}(?:\.0+)?$/.test(s)) {
      var n = parseInt(s, 10);
      if (n >= 20000 && n <= 80000) {
        var dt = new Date(Date.UTC(1899, 11, 30) + n * 86400000);
        return { value: dt.getUTCFullYear() + '-' + pad2(dt.getUTCMonth() + 1) + '-' + pad2(dt.getUTCDate()), changed: true };
      }
    }
    var m = s.match(/^(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})/);
    if (m) {
      var y = parseInt(m[1], 10), mo = parseInt(m[2], 10), d = parseInt(m[3], 10);
      var norm = y + '-' + pad2(mo) + '-' + pad2(d);
      return { value: mkDate(y, mo, d), changed: orig !== norm };
    }
    m = s.match(/^(\d{4})(\d{2})(\d{2})$/);
    if (m) return { value: mkDate(+m[1], +m[2], +m[3]), changed: true };
    m = s.match(/^(\d{2})\s*[-./]\s*(\d{1,2})\s*[-./]\s*(\d{1,2})$/);
    if (m) { var yy = parseInt(m[1], 10); yy = yy < 70 ? 2000 + yy : 1900 + yy; return { value: mkDate(yy, +m[2], +m[3]), changed: true }; }
    m = s.match(/^(\d{1,2})\s*[-./월]\s*(\d{1,2})\s*일?$/);
    if (m) {
      var today = new Date();
      var dd = mkDate(today.getFullYear(), +m[1], +m[2]);
      var lim = new Date(today.getTime() + 86400000);
      var limS = lim.getFullYear() + '-' + pad2(lim.getMonth() + 1) + '-' + pad2(lim.getDate());
      if (dd && dd > limS) dd = mkDate(today.getFullYear() - 1, +m[1], +m[2]);
      return { value: dd, changed: true };
    }
    return { value: null, changed: false };
  }
  function looksLikeDate(s) {
    var t = String(s == null ? '' : s).trim();
    if (/^\d{5}(?:\.0+)?$/.test(t)) return true;
    return [/^(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})\s*일?$/,
            /^(\d{4})(\d{2})(\d{2})$/,
            /^(\d{2})\s*[-./]\s*(\d{1,2})\s*[-./]\s*(\d{1,2})$/,
            /^(\d{1,2})\s*[-./월]\s*(\d{1,2})\s*일?$/].some(function (p) { return p.test(t); });
  }

  function joinMulti(value, allowed) {
    var tokens = String(value == null ? '' : value).split(/[,，/、;|·]+/).map(function (t) { return t.trim(); }).filter(Boolean);
    var out = [], seen = new Set(), unknown = false;
    tokens.forEach(function (t) {
      var canon = t, found = false;
      for (var i = 0; i < allowed.length; i++) { if (normHeader(t) === normHeader(allowed[i])) { canon = allowed[i]; found = true; break; } }
      if (!found) unknown = true;
      if (!seen.has(canon)) { out.push(canon); seen.add(canon); }
    });
    return { value: out.join(', '), unknown: unknown };
  }

  function agreeValue(raw) {
    var s = String(raw == null ? '' : raw).trim();
    if (!s) return { value: false, auto: false };
    var low = s.toLowerCase();
    for (var i = 0; i < NO_WORDS.length; i++) if (low === NO_WORDS[i].toLowerCase()) return { value: false, auto: false };
    for (var j = 0; j < YES_WORDS.length; j++) if (low === YES_WORDS[j].toLowerCase()) return { value: true, auto: false };
    if (/거부|미동의|안함|미수신|아니/.test(low)) return { value: false, auto: true };
    if (/동의|수신|허용/.test(low)) return { value: true, auto: true };
    return { value: false, auto: true };
  }

  function parseRoleText(raw) {
    var s = String(raw == null ? '' : raw).trim();
    if (!s) return { stored: '', err: '' };
    var t = s;
    ['，', '、', '；', ';', '|', '/', '·', '•', '・', 'ㆍ'].forEach(function (ch) { t = t.split(ch).join(','); });
    t = t.replace(/[\n\r\t]+/g, ',');
    var tokens = [];
    t.split(',').forEach(function (chunkRaw) {
      var chunk = chunkRaw.trim();
      if (!chunk) return;
      var whole = chunk.replace(/\s+/g, '');
      if (ROLE_TYPES.indexOf(whole) >= 0) { tokens.push(whole); return; }
      chunk.split(/\s+/).forEach(function (w) { var ww = w.replace(/\s+/g, ''); if (ww) tokens.push(ww); });
    });
    var out = [], unknown = [];
    tokens.forEach(function (tok) {
      if (ROLE_TYPES.indexOf(tok) >= 0) { if (out.indexOf(tok) < 0) out.push(tok); }
      else if (unknown.indexOf(tok) < 0) unknown.push(tok);
    });
    if (unknown.length) return { stored: '', err: '고객 유형에 알 수 없는 값이 있습니다: ' + unknown.slice(0, 4).join(', ') + ' (가능한 값: ' + ROLE_TYPES.join(', ') + ')' };
    var single = out.filter(function (x) { return ROLE_SINGLE.indexOf(x) >= 0; });
    if (single.length && out.length > 1) return { stored: '', err: '잠재고객·기타는 단독으로만 선택할 수 있습니다 (입력값: ' + out.join(' + ') + ')' };
    out.sort(function (a, b) { return ROLE_TYPES.indexOf(a) - ROLE_TYPES.indexOf(b); });
    return { stored: out.join(','), err: '' };
  }

  // ── 값 모양 알아보기 (머리글이 없거나 이름이 낯설 때) ──────────
  function looksLikeRegion(s) {
    var t = String(s == null ? '' : s).trim();
    if (!t || t.length > 40 || /[0-9]/.test(t)) return false;
    var tokens = t.split(/[\s,/]+/).filter(Boolean);
    if (!tokens.length) return false;
    var hits = tokens.filter(function (x) { return /^[가-힣]+(?:동|읍|면|리|가|구|시|군)$/.test(x); }).length;
    return hits >= 1 && hits >= tokens.length * 0.5;
  }
  function looksLikePersonName(s) {
    var t = String(s == null ? '' : s).trim();
    if (!t || t.length > 12 || /[0-9]/.test(t)) return false;
    if (phoneLike(t) || looksLikeDate(t)) return false;
    var n = normHeader(t);
    if (!n || Object.prototype.hasOwnProperty.call(ALIAS, n)) return false;
    if (CARRIER_SET.has(n) || ROLE_SET.has(n) || NON_NAME.has(n)) return false;
    var compact = t.replace(/\s+/g, '');
    if (/^[가-힣]{2,4}$/.test(compact)) {
      if (NON_NAME.has(compact)) return false;
      return SURNAMES.has(compact.charAt(0));
    }
    if (/^[A-Z][a-z]{1,}(?:\s+[A-Z][a-z]{1,})?$/.test(t)) return true;
    return false;
  }
  function carrierWord(s) {
    var t = normHeader(s);
    if (!t) return false;
    return CARRIER_SET.has(t) || CARRIER_SET.has(t.replace(/알뜰폰/g, ''));
  }
  function roleWord(s) {
    var parts = String(s == null ? '' : s).trim().split(/[\s,/·+&]+/).filter(Boolean);
    return parts.length > 0 && parts.every(function (p) { return ROLE_SET.has(p); });
  }
  function headerScore(values) {
    var vals = values.filter(Boolean);
    if (vals.length < 2) return -99;
    var score = 0;
    vals.forEach(function (v) {
      var norm = normHeader(v);
      if (phoneLike(v) || looksLikeDate(v)) score -= 4;
      else if (v.length <= 14) score += 1;
      else score -= 1;
      if (Object.prototype.hasOwnProperty.call(ALIAS, norm)) score += 3;
      else if (ROLE_SET.has(norm) || CARRIER_SET.has(norm)) score -= 2;
    });
    return score;
  }
  function detectHeaderRow(rows, scanRows) {
    scanRows = scanRows || 30;
    var scan = [];
    for (var r = 1; r <= Math.min(scanRows, rows.length); r++) {
      var row = rows[r - 1] || [];
      scan.push({ idx: r, values: row.map(function (v) { return v == null ? '' : String(v).trim(); }) });
    }
    var firstData = null;
    for (var i = 0; i < scan.length; i++) {
      var vals = scan[i].values;
      if (vals.some(function (v) { return v && phoneLike(v); })) { firstData = scan[i].idx; break; }
    }
    function hasBelowRow(br) { var row = rows[br - 1] || []; return row.some(function (v) { return v != null && String(v).trim() !== ''; }); }
    function pickHeader(limit) {
      var best = null;
      for (var k = 0; k < scan.length; k++) {
        var e = scan[k];
        if (e.idx >= limit) break;
        var sc = headerScore(e.values);
        if (sc < 3) continue;
        var hasBelow = false;
        var maxBr = Math.min(e.idx + 3, limit);
        for (var br = e.idx + 1; br <= maxBr; br++) { if (hasBelowRow(br)) { hasBelow = true; break; } }
        var score = sc + (hasBelow ? 2 : 0);
        if (best === null || score >= best.score) best = { score: score, idx: e.idx, values: e.values };
      }
      return best;
    }
    if (firstData !== null) {
      var b = pickHeader(firstData);
      if (b) return { header_row: b.idx, header_values: b.values, data_start_row: b.idx + 1 };
      return { header_row: 0, header_values: [], data_start_row: firstData };
    }
    var b2 = pickHeader(scanRows + 1);
    if (b2) return { header_row: b2.idx, header_values: b2.values, data_start_row: b2.idx + 1 };
    return { header_row: 0, header_values: [], data_start_row: 1 };
  }

  function guessTarget(header, samples, groupSet) {
    var h = normHeader(header);
    if (h && Object.prototype.hasOwnProperty.call(ALIAS, h)) return [ALIAS[h], "머리글 '" + header + "'"];
    var vals = samples.filter(Boolean);
    if (!vals.length) return [MERGE, '빈 열'];

    if (vals.length >= 3 && vals.every(function (v) { return /^\d{1,4}$/.test(v); })) {
      var nums = vals.map(function (v) { return parseInt(v, 10); });
      var seq = nums.every(function (n, i) { return i === 0 || n === nums[i - 1] + 1; });
      if (seq) return [SKIP, '일련번호 열'];
      var uniq = new Set(nums);
      if (uniq.size === nums.length && Math.max.apply(null, nums) <= 9999 && nums.every(function (n) { return n < 100; })) return [SKIP, '일련번호 열'];
    }
    var phones = vals.filter(phoneLike).length;
    if (phones >= Math.max(1, vals.length * 0.5)) return ['phone', '값이 휴대전화번호 모양'];
    var dates = vals.filter(looksLikeDate).length;
    if (dates >= Math.max(1, vals.length * 0.6)) return ['created_at', '값이 날짜 모양'];
    var head6 = vals.slice(0, 6);
    if (head6.every(carrierWord)) return ['carrier', '값이 통신사 이름'];
    if (head6.every(roleWord)) return ['customer_type', '값이 고객 유형'];

    var tokens = [];
    head6.forEach(function (v) { v.split(/[,，/、;|·]+/).forEach(function (t) { if (t.trim()) tokens.push(t); }); });
    if (tokens.length) {
      var normInterest = INTEREST_TYPES.map(normHeader), normTrade = TRADE_TYPES.map(normHeader);
      if (tokens.every(function (t) { return normInterest.indexOf(normHeader(t)) >= 0; })) return ['interest_types', '값이 관심유형 목록과 일치'];
      if (tokens.every(function (t) { return normTrade.indexOf(normHeader(t)) >= 0; })) return ['trade_types', '값이 계약형태 목록과 일치'];
    }
    if (groupSet && groupSet.size) {
      var hits = vals.filter(function (v) { return groupSet.has(normHeader(v)); }).length;
      if (hits >= Math.max(1, vals.length * 0.6)) return ['group', '값이 내 그룹 이름과 일치'];
    }
    if (vals.filter(looksLikeRegion).length >= Math.max(1, vals.length * 0.6)) return ['region', '값이 지역 이름 모양'];
    if (vals.filter(looksLikePersonName).length >= Math.max(1, vals.length * 0.6)) return ['name', '값이 사람 이름 모양'];
    if (vals.filter(function (v) { return v.length >= 10 || (v.indexOf(' ') >= 0 && v.length >= 6); }).length >= Math.max(1, vals.length * 0.5)) return ['memo', '값이 긴 글(특이사항·비고) 모양'];
    return [MERGE, '알아보지 못한 열 — 비고로'];
  }

  function sampleValues(rows, dataStart, index, limit) {
    limit = limit || 6;
    var out = [];
    var startIdx = dataStart - 1;
    var end = Math.min(rows.length, dataStart + 120);
    for (var r = startIdx; r < end; r++) {
      var row = rows[r] || [];
      if (index >= row.length) continue;
      var v = row[index] == null ? '' : String(row[index]).trim();
      if (v) out.push(v);
      if (out.length >= limit) break;
    }
    return out;
  }
  function sampleCount(rows, dataStart, index, scan) {
    scan = scan || 120;
    var n = 0;
    var startIdx = dataStart - 1;
    var end = Math.min(rows.length, dataStart + scan - 1);
    for (var r = startIdx; r < end; r++) {
      var row = rows[r] || [];
      if (index < row.length && row[index] != null && String(row[index]).trim() !== '') n++;
    }
    return n;
  }

  // ── analyze ────────────────────────────────────────────────
  function analyze(sample) {
    var rows = sample.rows || [];
    var groupNames = sample.groupNames || [];
    var hd = detectHeaderRow(rows);
    var headerValues = hd.header_values, dataStart = hd.data_start_row;
    var maxCol = headerValues.length;
    var startIdx = Math.max(1, dataStart) - 1;
    var endIdx = Math.min(rows.length, Math.max(1, dataStart) + 60);
    for (var r = startIdx; r < endIdx; r++) { var row = rows[r] || []; if (row.length > maxCol) maxCol = row.length; }
    maxCol = Math.min(maxCol, 60);

    var groupSet = new Set(groupNames.map(normHeader));
    var columns = [], used = {};
    for (var i = 0; i < maxCol; i++) {
      var header = i < headerValues.length ? headerValues[i] : '';
      var samples = sampleValues(rows, dataStart, i, 6);
      var g = guessTarget(header, samples, groupSet);
      var guess = g[0], why = g[1];
      if (SINGLE.has(guess) && used[guess]) { guess = MERGE; why = "'" + used[guess] + "' 열이 이미 있어 비고로"; }
      else if (SINGLE.has(guess)) { used[guess] = header || (colLetter(i) + '열'); }
      columns.push({
        index: i, letter: colLetter(i), header: header || (colLetter(i) + '열'), header_raw: header,
        samples: samples.slice(0, 4), sample_count: sampleCount(rows, dataStart, i, 120), guess: guess, why: why
      });
    }
    columns = columns.filter(function (c) { return c.header_raw || c.samples.length; });
    var warnings = [];
    if (!columns.some(function (c) { return c.guess === 'phone'; })) warnings.push('휴대전화번호로 쓸 열을 찾지 못했습니다 — 아래에서 직접 골라 주세요.');
    var autoRecognized = columns.filter(function (c) { return Object.prototype.hasOwnProperty.call(LABELS, c.guess) && c.guess !== MERGE && c.guess !== SKIP; }).length;
    return {
      mark: 'CUSTOMER_SMART_EXCEL_V1', sheet_name: sample.sheetName || '', header_row: hd.header_row,
      has_header: hd.header_row > 0, data_start_row: dataStart, auto_recognized: autoRecognized,
      columns: columns, warnings: warnings
    };
  }

  // ── mapping_report ────────────────────────────────────────
  function mappingReport(columns, mapping) {
    var out = {}, used = {}, report = [];
    columns.forEach(function (c) {
      var idx = c.index;
      var auto = c.guess || MERGE;
      var raw = null;
      if (mapping && typeof mapping === 'object') {
        if (Object.prototype.hasOwnProperty.call(mapping, String(idx))) raw = mapping[String(idx)];
        else if (Object.prototype.hasOwnProperty.call(mapping, idx)) raw = mapping[idx];
      }
      if (!raw) raw = null;
      var requested = raw || auto;
      if (!Object.prototype.hasOwnProperty.call(LABELS, requested)) requested = MERGE;
      var target = requested, status = 'ok', message = '';
      if (SINGLE.has(target)) {
        if (used[target]) {
          var prev = used[target];
          target = MERGE; status = 'error';
          message = prev + '열이 이미 \'' + LABELS[requested] + '\' 항목에 연결되어 있어 이 열은 비고로 합쳐집니다.';
        } else {
          used[target] = c.letter;
          message = '\'' + LABELS[target] + '\' 항목으로 연결됩니다.';
        }
      } else if (target === MERGE) {
        status = 'unclear'; message = '저장할 항목이 정해지지 않아 비고에 [열이름: 값]으로 합쳐집니다.';
      } else if (target === SKIP) {
        status = 'unclear'; message = '이 열은 저장하지 않습니다.';
      }
      out[idx] = target;
      report.push({
        index: idx, letter: c.letter, header: c.header, header_raw: c.header_raw || '', samples: c.samples || [],
        auto: auto, auto_label: LABELS[auto] || auto, requested: requested, requested_label: LABELS[requested] || requested,
        target: target, target_label: LABELS[target] || target, status: status, message: message,
        changed: !!raw && raw !== auto
      });
    });
    return { targets: out, report: report };
  }

  // ── build_preview ─────────────────────────────────────────
  function buildPreview(sample, mapping, analysis) {
    var rows = sample.rows || [];
    var groupNames = sample.groupNames || [];
    if (!analysis) analysis = analyze(sample);
    var headerRow = analysis.header_row, columns = analysis.columns;
    var mr = mappingReport(columns, mapping);
    var targets = mr.targets, mapReport = mr.report;
    var headerByIndex = {}; columns.forEach(function (c) { headerByIndex[c.index] = c.header_raw || c.header; });
    var groupSet = new Set(groupNames.map(normHeader));
    var newGroups = {};
    var rowsOut = [], skipped = [];
    var totalRows = 0, maxRows = 5000;
    var phoneMapped = Object.keys(targets).some(function (k) { return targets[k] === 'phone'; });
    var dataStart = analysis.data_start_row || (headerRow + 1);
    var phoneRowsInSheet = 0, phoneRowSeen = new Set();

    for (var rIdx = dataStart; rIdx <= rows.length; rIdx++) {
      var row = rows[rIdx - 1] || [];
      if (!row.some(function (v) { return v != null && String(v).trim() !== ''; })) continue;
      if (row.some(function (v) { return v != null && String(v).trim() !== '' && phoneLike(String(v)); })) { phoneRowsInSheet++; phoneRowSeen.add(rIdx); }
      totalRows++;
      if (totalRows > maxRows) { skipped.push({ row: rIdx, name: '', reason: '한 번에 미리보기할 수 있는 ' + maxRows + '행을 넘었습니다 — 나눠서 올려 주세요.' }); continue; }

      var vals = {}; TARGETS.forEach(function (t) { vals[t[0]] = []; });
      var extras = [];
      Object.keys(targets).forEach(function (idxStr) {
        var idx = Number(idxStr), target = targets[idxStr];
        if (idx >= row.length) return;
        var text = row[idx] == null ? '' : String(row[idx]).trim();
        if (!text) return;
        if (target === SKIP) return;
        if (target === MERGE) {
          var label = headerByIndex[idx] || (colLetter(idx) + '열');
          extras.push('[' + label + ': ' + text + ']');
        } else vals[target].push(text);
      });

      var name_raw = vals.name.length ? vals.name[0] : '';
      var phone_raw = vals.phone.length ? vals.phone[0] : '';
      var memo_raw = vals.memo.length ? vals.memo.join(' / ') : '';
      if (!name_raw && !phone_raw && !extras.length && !memo_raw) continue;

      var statuses = new Set();
      var fields = {};
      fields.name = { value: name_raw ? clip(name_raw.trim(), 50) : '', status: 'normal' };

      var np = normalizePhone(phone_raw);
      var phone = np.phone, phone_corrected = np.corrected;
      if (phone && phone.length < 10) fields.phone = { value: phone_raw || '', status: 'invalid' };
      else fields.phone = { value: phone ? formatPhone(phone) : (phone_raw || ''), status: 'normal' };

      var createdRaw = vals.created_at.length ? vals.created_at[0] : null;
      var pd = parseDate(createdRaw);
      var created_at = pd.value, date_changed = pd.changed;
      var created_status = 'normal';
      if (vals.created_at.length) {
        if (created_at == null) created_status = 'invalid';
        else if (date_changed) created_status = 'corrected';
      }

      var interest_val = '', interest_unknown = false;
      if (vals.interest_types.length) { var im = joinMulti(vals.interest_types[0], INTEREST_TYPES); interest_val = im.value; interest_unknown = im.unknown; }
      var trade_val = '', trade_unknown = false;
      if (vals.trade_types.length) { var tm = joinMulti(vals.trade_types[0], TRADE_TYPES); trade_val = tm.value; trade_unknown = tm.unknown; }

      var carrier_val = vals.carrier.length ? clip(vals.carrier[0].trim(), 20) : '';
      var tel_val = vals.tel.length ? vals.tel[0].trim() : '';
      var role_raw = vals.customer_type.length ? vals.customer_type[0].trim() : '';
      var role_stored = '', role_err = '';
      if (role_raw) { var pr = parseRoleText(role_raw); role_stored = pr.stored; role_err = pr.err; }
      var role_display = role_stored ? role_stored.replace(/,/g, ', ') : role_raw;
      var role_status = role_err ? 'invalid' : 'normal';
      var av = agreeValue(vals.agree.length ? vals.agree[0] : '');
      var agree_val = av.value;

      var memo_parts = [];
      if (memo_raw) memo_parts.push(memo_raw);
      memo_parts = memo_parts.concat(extras);
      var memo_val = clip(memo_parts.join(' / '), 500);

      var group_val = '';
      if (vals.group.length) {
        var g = vals.group[0].trim();
        if (!BLANK_GROUP.has(normHeader(g))) {
          group_val = clip(g, 30);
          if (!groupSet.has(normHeader(g))) newGroups[normHeader(g)] = group_val;
        }
      }
      var region_val = vals.region.length ? vals.region.join(' / ').trim() : '';
      region_val = clip(region_val, 200);

      var reason = '';
      if (!phoneMapped) { statuses.add('invalid'); reason = '휴대전화번호로 쓸 열이 정해지지 않았습니다.'; }
      else if (!phone_raw) { statuses.add('invalid'); reason = '휴대전화번호가 비어 있습니다.'; }
      else if (phone === null) {
        if (phone_raw.length >= 8 || !name_raw) continue;
        statuses.add('invalid'); reason = '휴대전화번호 형식이 올바르지 않습니다 (입력값: ' + phone_raw + ').';
      } else {
        if (phone_corrected) { statuses.add('corrected'); fields.phone = { value: formatPhone(phone), status: 'corrected' }; }
        if (phone.length < 10) { statuses.add('invalid'); reason = '휴대전화번호 형식이 올바르지 않습니다 (입력값: ' + phone_raw + ').'; }
      }
      if (created_status === 'invalid') {
        statuses.add('invalid');
        reason = (reason ? reason + ' ' : '') + '등록일을 날짜로 읽지 못했습니다 (입력값: ' + createdRaw + ') — 등록일을 고치거나 비우면 오늘 날짜로 저장됩니다.';
      } else if (created_status === 'corrected') statuses.add('corrected');
      if (interest_unknown) { statuses.add('invalid'); reason = (reason ? reason + ' ' : '') + '관심유형에 목록에 없는 값이 있습니다(저장은 되지만 수정 화면에 표시되지 않습니다).'; }
      if (trade_unknown) { statuses.add('invalid'); reason = (reason ? reason + ' ' : '') + '계약형태에 목록에 없는 값이 있습니다(저장은 되지만 수정 화면에 표시되지 않습니다).'; }
      if (role_err) { statuses.add('invalid'); reason = (reason ? reason + ' ' : '') + role_err; }

      var row_status = statuses.has('invalid') ? 'invalid' : (statuses.has('corrected') ? 'corrected' : 'normal');

      fields.carrier = { value: carrier_val, status: 'normal' };
      fields.customer_type = { value: role_display, status: role_status };
      fields.tel = { value: tel_val, status: 'normal' };
      fields.interest_types = { value: interest_val, status: interest_unknown ? 'invalid' : 'normal' };
      fields.trade_types = { value: trade_val, status: trade_unknown ? 'invalid' : 'normal' };
      fields.memo = { value: memo_val, status: 'normal' };
      if (role_err) fields.customer_type = { value: role_display, status: 'invalid' };

      rowsOut.push({
        row: rIdx, _phone_row: phoneRowSeen.has(rIdx), status: row_status, reason: reason, fields: fields,
        created_at: { value: created_at || '', raw: createdRaw || '', status: created_status },
        group: { value: group_val, status: 'normal' }, region: { value: region_val, status: 'normal' },
        agree_alimtalk: agree_val, send_welcome: false, _phone: phone || ''
      });
    }

    // 중복 확인 — 이미 등록된 번호(가상 기존고객 1명) / 이번 파일 안 중복
    var dupCount = 0, dupInFile = 0;
    var existingMap = sample.existing || D.EXISTING || {};
    var firstSeen = {};
    rowsOut.forEach(function (x) {
      var ph = x._phone || '';
      var nm = x.fields.name.value;
      if (ph && Object.prototype.hasOwnProperty.call(existingMap, ph)) { x.existing_name = existingMap[ph]; dupCount++; }
      else if (ph && Object.prototype.hasOwnProperty.call(firstSeen, ph)) { x.duplicate_in_file = firstSeen[ph]; dupInFile++; }
      if (ph && !Object.prototype.hasOwnProperty.call(firstSeen, ph)) firstSeen[ph] = nm || ph.slice(-4);
    });

    var keptPhoneRows = 0;
    rowsOut.forEach(function (x) {
      if (x._phone_row) keptPhoneRows++;
      delete x._phone_row; delete x._phone;
      if (x.existing_name === undefined) x.existing_name = null;
      if (x.duplicate_in_file === undefined) x.duplicate_in_file = null;
    });
    var droppedPhoneRows = Math.max(0, phoneRowsInSheet - keptPhoneRows);

    var warnings = [];
    if (!Object.keys(targets).some(function (k) { return targets[k] === 'phone'; })) warnings.push('휴대전화번호로 쓸 열이 정해지지 않았습니다 — 아래에서 직접 골라 주세요.');
    mapReport.forEach(function (rep) { if (rep.status === 'error') warnings.push(rep.message); });
    if (droppedPhoneRows) warnings.push('휴대전화번호가 있는 엑셀 행 ' + droppedPhoneRows + '개가 미리보기에 담기지 않았습니다 — 파일을 확인해 주세요.');

    var hasCreated = Object.keys(targets).some(function (k) { return targets[k] === 'created_at'; });
    var hasGroup = Object.keys(targets).some(function (k) { return targets[k] === 'group'; });
    var hasRegion = Object.keys(targets).some(function (k) { return targets[k] === 'region'; });
    var hasCustomerType = Object.keys(targets).some(function (k) { return targets[k] === 'customer_type'; }) ||
      rowsOut.some(function (x) { return x.fields.customer_type && x.fields.customer_type.value; });
    var mappingOut = {}; Object.keys(targets).forEach(function (k) { mappingOut[String(k)] = targets[k]; });

    return {
      mark: 'CUSTOMER_SMART_EXCEL_V1',
      total: rowsOut.length + skipped.length,
      normal: rowsOut.filter(function (r) { return r.status === 'normal'; }).length,
      corrected: rowsOut.filter(function (r) { return r.status === 'corrected'; }).length,
      invalid: rowsOut.filter(function (r) { return r.status === 'invalid'; }).length,
      duplicate: dupCount, duplicate_in_file: dupInFile,
      rows: rowsOut, skipped: skipped, columns: columns, mapping: mappingOut, mapping_report: mapReport,
      auto_recognized: analysis.auto_recognized,
      group_new: Object.keys(newGroups).map(function (k) { return newGroups[k]; }),
      has_created_at: hasCreated, has_group: hasGroup, has_region: hasRegion, has_customer_type: hasCustomerType,
      warnings: warnings, header_row: headerRow, has_header: analysis.has_header, data_start_row: dataStart,
      phone_rows_in_sheet: phoneRowsInSheet, dropped_phone_rows: droppedPhoneRows
    };
  }

  window.DemoEngine = {
    analyze: analyze, buildPreview: buildPreview, mappingReport: mappingReport,
    normalizePhone: normalizePhone, formatPhone: formatPhone, parseDate: parseDate,
    normHeader: normHeader, clip: clip
  };
})();
