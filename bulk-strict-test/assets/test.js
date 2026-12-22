/* ══════════════════════════════════════════════════════════════════════
   중개톡 · 전용 양식 대량등록 테스트 링크 (가상 샘플만 · 실제 등록 없음)

   · 실제 중개톡 서버의 전용 양식 검사·검증 규칙을 브라우저용으로 옮긴 것
       고객 : app/customer_excel_strict.py + app/excel_export.py (CUSTOMER_EXCEL_STRICT_V1)
       물건 : app/property_bulk_strict.py + app/property_bulk_ai.py (PROPERTY_BULK_STRICT_V1)
   · 엑셀 파일은 SheetJS 로 브라우저 안에서만 읽는다 — 서버로 보내지 않는다.
   · 가상의 '이미 등록된 고객' 한 명(010-1111-2222 · 기존고객)만 미리 들어 있다.
   ══════════════════════════════════════════════════════════════════════ */
'use strict';

/* ── 공통 상태 ─────────────────────────────────────────────────────── */
var state = { mode: 'customer', pbRows: [], pbMeta: null, pbFile: null };

var TEMPLATE_MSG = {
  customer: '중개톡 전용 고객 대량등록 양식을 다운로드하여 작성해 주세요.',
  property: '중개톡 전용 물건 대량등록 양식을 다운로드하여 작성해 주세요.'
};
var TPL_URL = { customer: 'assets/templates/customer_template.xlsx', property: 'assets/templates/property_template.xlsx' };
var SAMPLE_URL = { customer: 'assets/templates/customer_sample.xlsx', property: 'assets/templates/property_sample.xlsx' };
var TPL_NAME = { customer: '중개톡_고객_대량등록_전용양식.xlsx', property: '중개톡_물건_대량등록_전용양식.xlsx' };

function $(id) { return document.getElementById(id); }
function esc(v) {
  return String(v === null || v === undefined ? '' : v)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}
var _toastTimer = null;
function toast(msg) {
  var el = $('bst_toast');
  if (!el) return;
  el.textContent = msg;
  el.classList.add('show');
  clearTimeout(_toastTimer);
  _toastTimer = setTimeout(function () { el.classList.remove('show'); }, 2600);
}

/* ── 안내 창 (실제 showNotice 모달과 같은 모양) ─────────────────────── */
function bstNotice(text) {
  $('bst_notice_text').textContent = text;
  var m = $('bst_notice_modal');
  m.style.display = 'flex';
  m.classList.add('show');
}
function bstNoticeClose() {
  var m = $('bst_notice_modal');
  if (!m) return;
  m.classList.remove('show');
  m.style.display = 'none';
}

/* ── 머리글 정규화 (bulk_excel_common.py 와 같은 규칙) ─────────────── */
function normHeaderText(v) {
  if (v === null || v === undefined) return '';
  var s = String(v).replace(/\ufeff/g, '').replace(/\u00a0/g, ' ').replace(/\u3000/g, ' ');
  if (s.normalize) s = s.normalize('NFC');
  return s.replace(/\s+/g, ' ').trim();
}
function normHeaderRow(values) {
  var out = (values || []).map(normHeaderText);
  while (out.length && out[out.length - 1] === '') out.pop();
  return out;
}
function headersMatch(actual, expected) {
  var got = normHeaderRow(actual), want = normHeaderRow(expected);
  if (!want.length || got.length !== want.length) return false;
  for (var i = 0; i < want.length; i++) if (got[i] !== want[i]) return false;
  return true;
}
function cellText(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'number') return (Math.floor(v) === v) ? String(v) : String(v);
  return String(v).replace(/\u00a0/g, ' ').replace(/\u3000/g, ' ').trim();
}
function textOf(v) { return cellText(v); }

/* ── SheetJS — CDN 우선, 안 되면 저장소에 함께 둔 파일 ─────────────── */
var _sheetJsPromise = null;
function _loadScript(src) {
  return new Promise(function (resolve, reject) {
    var sc = document.createElement('script');
    sc.src = src; sc.async = true;
    sc.onload = function () { resolve(); };
    sc.onerror = function () { reject(new Error('script load fail: ' + src)); };
    document.head.appendChild(sc);
  });
}
function loadSheetJs() {
  if (window.XLSX) return Promise.resolve(window.XLSX);
  if (_sheetJsPromise) return _sheetJsPromise;
  _sheetJsPromise = (async function () {
    try {
      await _loadScript('https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js');
    } catch (e) {
      await _loadScript('assets/xlsx.full.min.js');
    }
    if (!window.XLSX) throw new Error('no XLSX');
    return window.XLSX;
  })().catch(function () {
    _sheetJsPromise = null;
    var err = new Error('엑셀 읽기 도구(SheetJS)를 불러오지 못했습니다 — 인터넷 연결을 확인해 주세요.');
    err.kind = 'tool';
    throw err;
  });
  return _sheetJsPromise;
}
async function readAoA(arrayBuffer) {
  var XLSX = await loadSheetJs();
  var wb;
  try {
    wb = XLSX.read(new Uint8Array(arrayBuffer), { type: 'array', cellDates: false });
  } catch (e) {
    throw { kind: 'template' };
  }
  var name = wb.SheetNames && wb.SheetNames[0];
  var ws = name ? wb.Sheets[name] : null;
  if (!ws) throw { kind: 'template' };
  var aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', blankrows: true });
  return aoa;
}

/* ══════════════════════════════════════════════════════════════════
   1) 고객 대량등록 — 전용 5열 양식 (CUSTOMER_EXCEL_STRICT_V1)
   ══════════════════════════════════════════════════════════════════ */
var CUST_HEADERS = ['고객명', '휴대전화번호', '통신사', '고객 유형', '특이사항·현재 상태'];
var CUST_CARRIERS = ['SKT', 'LGU+', 'KT', 'SKT알뜰폰', 'LGU+알뜰폰', 'KT알뜰폰'];
var CUST_ROLE_TYPES = ['매수인', '매도인', '임차인', '임대인', '잠재고객', '기타'];
var CUST_ROLE_SINGLE = ['잠재고객', '기타'];
var CUST_GUIDE_ROW = [
  '고객 이름 (예: 홍길동). 비우면 전화 끝 4자리로 자동 지정됩니다',
  '필수 입력. 하이픈 있어도 됩니다 (자동 정리)',
  '선택. ▾ 목록에서 고르거나 직접 입력: SKT / LGU+ / KT / SKT알뜰폰 / LGU+알뜰폰 / KT알뜰폰 (비워도 됨)',
  '선택. 매수인·매도인·임차인·임대인은 쉼표로 여러 개 가능 (예: 매수인, 임차인). 잠재고객·기타는 단독만',
  '선택. 특이사항·현재 상태를 자유롭게 적는 칸 (500자 이내)'
];
/* 가상: 이미 등록된 고객 1명 (테스트용) */
var EXISTING_CUSTOMERS = { '01011112222': '기존고객' };

function normDigits(s) { return String(s === null || s === undefined ? '' : s).replace(/\D/g, ''); }
function formatPhone(p) {
  var d = normDigits(p);
  if (!d) return '';
  if (d.length === 11) return d.slice(0, 3) + '-' + d.slice(3, 7) + '-' + d.slice(7);
  if (d.length === 10) return d.slice(0, 3) + '-' + d.slice(3, 6) + '-' + d.slice(6);
  return d;
}
function validateCustomerPhone(raw) {
  var s = String(raw === null || raw === undefined ? '' : raw).trim();
  if (!s) return { phone: null, restored: false, err: '' };
  var digits = normDigits(s);
  if (!digits) return { phone: null, restored: false, err: '' };
  var restored = false;
  if (digits.length === 10 && digits.indexOf('10') === 0) { digits = '0' + digits; restored = true; }
  if (digits.indexOf('01') === 0 && (digits.length === 10 || digits.length === 11)) {
    return { phone: digits, restored: restored, err: '' };
  }
  return { phone: null, restored: false, err: '휴대전화번호 형식이 올바르지 않습니다 (입력값: ' + s.slice(0, 20) + ').' };
}
function validateCarrier(raw) {
  var s = String(raw === null || raw === undefined ? '' : raw).replace(/\s+/g, ' ').trim();
  if (!s) return { value: '', err: '' };
  var key = s.replace(/ /g, '').toUpperCase().replace(/LG유플러스/g, 'LGU+').replace(/엘지유플러스/g, 'LGU+');
  var table = {};
  CUST_CARRIERS.forEach(function (c) { table[c.replace(/ /g, '').toUpperCase()] = c; });
  if (table[key]) return { value: table[key], err: '' };
  return { value: '', err: '통신사는 ' + CUST_CARRIERS.join(' · ') + ' 중 하나여야 합니다 (입력값: ' + s.slice(0, 20) + '). 비워도 됩니다.' };
}
function parseCustomerRoleText(raw) {
  var s = String(raw === null || raw === undefined ? '' : raw).trim();
  if (!s) return { value: '', err: '' };
  var t = s;
  ['，', '、', '；', ';', '|', '/', '·', '•', '・', 'ㆍ'].forEach(function (ch) { t = t.split(ch).join(','); });
  t = t.replace(/[\n\r\t]+/g, ',');
  var tokens = [];
  t.split(',').forEach(function (chunk) {
    chunk = chunk.trim();
    if (!chunk) return;
    var whole = chunk.replace(/\s+/g, '');
    if (CUST_ROLE_TYPES.indexOf(whole) >= 0) { tokens.push(whole); return; }
    chunk.split(/\s+/).forEach(function (w) { w = w.replace(/\s+/g, ''); if (w) tokens.push(w); });
  });
  var out = [], unknown = [];
  tokens.forEach(function (token) {
    if (CUST_ROLE_TYPES.indexOf(token) >= 0) { if (out.indexOf(token) < 0) out.push(token); }
    else if (unknown.indexOf(token) < 0) unknown.push(token);
  });
  if (unknown.length) {
    return { value: '', err: '고객 유형에 알 수 없는 값이 있습니다: ' + unknown.slice(0, 4).join(', ') + ' (가능한 값: ' + CUST_ROLE_TYPES.join(', ') + ')' };
  }
  var single = out.filter(function (x) { return CUST_ROLE_SINGLE.indexOf(x) >= 0; });
  if (single.length && out.length > 1) {
    return { value: '', err: '잠재고객·기타는 단독으로만 선택할 수 있습니다 (입력값: ' + out.join(' + ') + ')' };
  }
  out.sort(function (a, b) { return CUST_ROLE_TYPES.indexOf(a) - CUST_ROLE_TYPES.indexOf(b); });
  return { value: out.join(','), err: '' };
}
function validateName(raw) {
  var s = String(raw === null || raw === undefined ? '' : raw).trim();
  if (s.length > 50) return { value: s, err: '고객명은 50자 이하여야 합니다 (현재 ' + s.length + '자).' };
  return { value: s, err: '' };
}
function validateMemo(raw) {
  var s = String(raw === null || raw === undefined ? '' : raw).trim();
  if (s.length > 500) return { value: s, err: '특이사항·현재 상태는 500자 이하여야 합니다 (현재 ' + s.length + '자).' };
  return { value: s, err: '' };
}
function isCustomerGuideRow(texts) {
  var got = texts.slice(0, 5).map(normHeaderText), want = CUST_GUIDE_ROW.map(normHeaderText);
  var same = got.length === want.length && got.every(function (v, i) { return v === want[i]; });
  if (same) return true;
  if (texts.length < 2) return false;
  var phoneCell = String(texts[1] || '');
  if (/\d/.test(phoneCell)) return false;
  var first = String(texts[0] || '');
  return ((first.indexOf('고객 이름') >= 0 || first.indexOf('예: 홍길동') >= 0) && phoneCell.indexOf('필수 입력') >= 0);
}

async function parseCustomerFile(arrayBuffer) {
  var aoa = await readAoA(arrayBuffer);
  var header = aoa.length ? aoa[0] : [];
  if (!headersMatch(header, CUST_HEADERS)) return { mismatch: true };

  var items = [];
  for (var r = 1; r < aoa.length; r++) {
    var cells = aoa[r] || [];
    var texts = [0, 1, 2, 3, 4].map(function (c) { return cellText(cells[c]).trim(); });
    if (r === 1 && isCustomerGuideRow(texts)) continue;
    if (!texts.some(function (t) { return t; })) continue;
    items.push({ row: r + 1, values: { name: texts[0], phone: texts[1], carrier: texts[2], customer_type: texts[3], memo: texts[4] },
                 phoneNaive: cellText(cells[1]) });
    if (items.length >= 5000) break;
  }

  var rows = [], skipped = [];
  items.forEach(function (item) {
    var v = item.values, rowNo = item.row;
    var nm = validateName(v.name);
    var label = nm.value || (rowNo + '행');
    var car = validateCarrier(v.carrier);
    var carDisplay = car.value || v.carrier;
    var role = parseCustomerRoleText(v.customer_type);
    var roleDisplay = role.value ? role.value.replace(/,/g, ', ') : v.customer_type;
    var memo = validateMemo(v.memo);
    var base = { name: nm.value, carrier: carDisplay, customer_type: roleDisplay, memo: memo.value, phone_raw: v.phone };

    if (!v.phone) {
      skipped.push(Object.assign({ row: rowNo, name: label, reason: '휴대전화번호가 비어 있습니다.' }, base));
      return;
    }
    var ph = validateCustomerPhone(v.phone);
    if (ph.phone === null) {
      skipped.push(Object.assign({ row: rowNo, name: label,
        reason: ph.err || ('휴대전화번호 형식이 올바르지 않습니다 (입력값: ' + v.phone.slice(0, 20) + ').') }, base));
      return;
    }
    var naiveDigits = normDigits(item.phoneNaive);
    var phoneCorrected = !!ph.restored || !!(naiveDigits && naiveDigits !== ph.phone);
    rows.push({
      _excel_row: rowNo,
      _field_status: {
        name: nm.err ? 'invalid' : 'normal',
        phone: phoneCorrected ? 'corrected' : 'normal',
        carrier: car.err ? 'invalid' : ((car.value && car.value !== v.carrier) ? 'corrected' : 'normal'),
        customer_type: role.err ? 'invalid' : 'normal',
        memo: memo.err ? 'invalid' : 'normal'
      },
      name: nm.value, phone: ph.phone, carrier: carDisplay, carrier_raw: v.carrier, carrier_error: car.err,
      customer_type: roleDisplay, customer_type_raw: v.customer_type, customer_type_error: role.err,
      customer_type_stored: role.value, memo: memo.value, name_error: nm.err, memo_error: memo.err
    });
  });

  function field(val, status) { return { value: val || '', status: status }; }
  var previewRows = rows.map(function (r) {
    var fs = r._field_status;
    var sts = Object.keys(fs).map(function (k) { return fs[k]; });
    var rowStatus = sts.indexOf('invalid') >= 0 ? 'invalid' : (sts.indexOf('corrected') >= 0 ? 'corrected' : 'normal');
    var reasons = [r.name_error, r.carrier_error, r.customer_type_error, r.memo_error].filter(function (x) { return x; });
    return {
      row: r._excel_row, status: rowStatus, reason: reasons.join(' '),
      fields: {
        name: field(r.name, fs.name),
        phone: field(formatPhone(r.phone), fs.phone),
        carrier: field(r.carrier, fs.carrier),
        customer_type: field(r.customer_type, fs.customer_type),
        memo: field(r.memo, fs.memo)
      },
      existing_name: null, duplicate_in_file: null, _phone: r.phone
    };
  });
  skipped.forEach(function (s) {
    previewRows.push({
      row: s.row, status: 'invalid', reason: s.reason,
      fields: {
        name: field(s.name, 'normal'), phone: field(s.phone_raw, 'invalid'),
        carrier: field(s.carrier, 'normal'), customer_type: field(s.customer_type, 'normal'),
        memo: field(s.memo, 'normal')
      },
      existing_name: null, duplicate_in_file: null, _phone: ''
    });
  });
  previewRows.sort(function (a, b) { return a.row - b.row; });

  /* 중복 확인 — 이미 등록된 번호(가상 1명) / 같은 파일 안 중복 */
  var dupCount = 0, dupInFile = 0, firstSeen = {};
  previewRows.forEach(function (r) {
    var ph = r._phone || '';
    if (ph && Object.prototype.hasOwnProperty.call(EXISTING_CUSTOMERS, ph)) {
      r.existing_name = EXISTING_CUSTOMERS[ph]; dupCount++;
    } else if (ph && Object.prototype.hasOwnProperty.call(firstSeen, ph)) {
      r.duplicate_in_file = firstSeen[ph]; dupInFile++;
    }
    if (ph && !Object.prototype.hasOwnProperty.call(firstSeen, ph)) firstSeen[ph] = r.row;
  });
  previewRows.forEach(function (r) { delete r._phone; });

  var corrected = previewRows.filter(function (r) { return r.status === 'corrected'; }).length;
  var invalid = previewRows.filter(function (r) { return r.status === 'invalid'; }).length;
  return {
    total: previewRows.length, normal: previewRows.length - corrected - invalid,
    corrected: corrected, invalid: invalid, duplicate: dupCount, duplicate_in_file: dupInFile,
    rows: previewRows
  };
}

var _BULK_FIELD_KEYS = ['name', 'phone', 'carrier', 'customer_type', 'memo'];
var _BULK_FIELD_WIDTHS = { name: 100, phone: 130, carrier: 100, customer_type: 140, memo: 190 };

function showBulkPreview(r) {
  var sum = '전체 <b>' + r.total + '</b>건 · '
    + '정상 <b style="color:#2c8843;">' + r.normal + '</b>건 · '
    + '자동보정 <b style="color:#1b6b3a;">' + r.corrected + '</b>건 · '
    + '오류 <b style="color:#b3382c;">' + r.invalid + '</b>건';
  if (r.duplicate) sum += ' · 이미 등록된 번호 <b style="color:#b26a00;">' + r.duplicate + '</b>건';
  if (r.duplicate_in_file) sum += ' · 파일 안 중복 <b style="color:#b26a00;">' + r.duplicate_in_file + '</b>건';
  $('bulk_preview_summary').innerHTML = sum;

  $('bulk_preview_body').innerHTML = r.rows.map(function (row) {
    var flds = row.fields || {};
    var tds = _BULK_FIELD_KEYS.map(function (k) {
      var f = flds[k] || { value: '', status: 'normal' };
      var style = 'width:' + (_BULK_FIELD_WIDTHS[k] || 100) + 'px;';
      var cls = 'bulk-field-input';
      if (f.status === 'corrected') { style += 'color:#1b6b3a; font-weight:700; background:#eaf7ee;'; }
      else if (f.status === 'invalid') { style += 'color:#b3382c; font-weight:700; background:#fdedec;'; cls += ' bulk-invalid-field'; }
      return '<td><input type="text" class="' + cls + '" data-field="' + k + '" style="' + style + '" value="' + esc(f.value) + '"></td>';
    }).join('');
    var note = row.reason || '';
    if (row.existing_name) note = '이미 등록된 번호 (기존 고객: ' + row.existing_name + ')' + (note ? ' · ' + note : '');
    if (row.duplicate_in_file) note = '같은 파일 안 중복 (먼저 나온 행: ' + row.duplicate_in_file + ')' + (note ? ' · ' + note : '');
    return '<tr data-row="' + esc(row.row) + '" data-agree="0">'
      + '<td>' + esc(row.row) + '</td>' + tds
      + '<td style="color:#b3382c; white-space:normal;">' + esc(note) + '</td></tr>';
  }).join('');

  var modal = $('bulk_preview_modal');
  modal.style.display = '';
  modal.classList.add('show');
}

function cancelBulkPreview() {
  var m = $('bulk_preview_modal');
  m.classList.remove('show');
  m.style.display = 'none';
}
function clearInvalidBulkValues() {
  var targets = document.querySelectorAll('#bulk_preview_body .bulk-invalid-field');
  if (!targets.length) { bstNotice('삭제할 불량값이 없습니다.'); return; }
  Array.prototype.forEach.call(targets, function (el) {
    el.value = '';
    el.classList.remove('bulk-invalid-field');
    el.style.color = ''; el.style.fontWeight = ''; el.style.background = '';
  });
  toast('불량값 ' + targets.length + '건을 삭제했습니다. (테스트 링크 · 화면에서만)');
}
function confirmBulkUpload() {
  bstNotice('테스트 링크입니다 — 실제 등록은 되지 않습니다.\n실제 중개톡에서는 [이대로 등록 진행]을 누르면 표의 값 그대로 고객이 등록됩니다.\n(환영인사·고객등록 알림톡 0건 · 자동발송 예약 0건 · 수신동의 기본 미동의)');
}

/* 고객 안내 창 · 다운로드 · 파일 선택 */
function openCustomerGuide() {
  var m = $('bulk_guide_modal');
  m.style.display = '';
  m.classList.add('show');
}
function closeBulkGuideModal() {
  var m = $('bulk_guide_modal');
  if (!m) return;
  m.classList.remove('show');
  m.style.display = 'none';
}
async function downloadTemplateFile(mode) {
  var url = TPL_URL[mode], fname = TPL_NAME[mode];
  try {
    var res = await fetch(url, { cache: 'no-store' });
    if (!res.ok) throw new Error('HTTP ' + res.status);
    var blob = await res.blob();
    var dataUrl = await new Promise(function (resolve, reject) {
      var fr = new FileReader();
      fr.onload = function () { resolve(fr.result); };
      fr.onerror = function () { reject(new Error('파일을 읽지 못했습니다.')); };
      fr.readAsDataURL(blob);
    });
    var a = document.createElement('a');
    a.href = dataUrl; a.download = fname;
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    return true;
  } catch (e) {
    bstNotice('양식을 내려받지 못했습니다: ' + e.message);
    return false;
  }
}
async function customerTemplateDownload() {
  var ok = await downloadTemplateFile('customer');
  if (ok) toast('전용 양식(' + TPL_NAME.customer + ')을 내려받았습니다.');
}
async function bulkGuideDownload() {
  var ok = await downloadTemplateFile('customer');
  if (ok) toast('전용 양식을 내려받았습니다. 작성한 뒤 [작성한 파일 올리기]로 올려 주세요.');
}
function bulkGuidePickFile() {
  closeBulkGuideModal();
  var inp = $('bulk_file');
  inp.value = '';
  inp.click();
}
async function bulkUpload(ev) {
  var file = ev.target.files && ev.target.files[0];
  ev.target.value = '';
  if (!file) return;
  await handleCustomerFile(file);
}
async function handleCustomerFile(file) {
  var out;
  try {
    var buf = await file.arrayBuffer();
    out = await parseCustomerFile(buf);
  } catch (e) {
    if (e && e.kind === 'tool') { bstNotice(e.message); return; }
    bstNotice(TEMPLATE_MSG.customer);
    return;
  }
  if (out.mismatch) { bstNotice(TEMPLATE_MSG.customer); return; }
  if (!out.rows.length) {
    bstNotice('양식은 확인했지만 등록할 고객이 없습니다. 3행부터 고객을 적어 주세요.');
    return;
  }
  closeBulkGuideModal();
  showBulkPreview(out);
}

/* ══════════════════════════════════════════════════════════════════
   2) 물건 대량등록 — 전용 13열 양식 (물건 목록 제목줄 기준 · 2026-12-22 개편)
      상태 · 유형 · 주소 · 동 · 호수 · 면적(㎡) · 특이사항 ·
      매도/임대인 전화번호 · 매수/임차인 전화번호 · 계약방식 · 매매가 · 보증금 · 월세
   ══════════════════════════════════════════════════════════════════ */
var PROP_HEADERS = ['상태', '유형', '주소', '동', '호수', '면적(㎡)', '특이사항',
  '매도/임대인 전화번호', '매수/임차인 전화번호', '계약방식', '매매가', '보증금', '월세'];
var PROP_KEYS = ['status', 'property_type', 'address', 'dong', 'ho', 'area_sqm', 'memo',
  'owner_phone', 'buyer_phone', 'trade_type', 'sale_price', 'deposit', 'rent_price'];
var PROPERTY_TYPES = ['아파트', '빌라', '원룸/투룸', '다가구주택', '단독주택', '상가주택', '오피스텔', '상가', '사무실', '지식산업센터',
  '공장', '창고', '건물', '토지', '분양권', '입주권', '전원주택', '도시형생활주택', '고시원', '기타'];
var TYPE_ALIASES = {
  '아파트': '아파트', 'apt': '아파트', '공동주택': '아파트',
  '빌라': '빌라', '연립': '빌라', '다세대': '빌라', '연립주택': '빌라', '빌라트': '빌라',
  '원룸/투룸': '원룸/투룸', '원룸': '원룸/투룸', '투룸': '원룸/투룸', '원룸투룸': '원룸/투룸', '원투룸': '원룸/투룸',
  '다가구주택': '다가구주택', '다가구': '다가구주택', '단독/다가구': '다가구주택',
  '단독주택': '단독주택', '단독': '단독주택', '주택': '단독주택',
  '상가주택': '상가주택', '오피스텔': '오피스텔', '오피스': '오피스텔',
  '상가': '상가', '근린상가': '상가', '상점': '상가', '점포': '상가',
  '사무실': '사무실', '사무소': '사무실', '지식산업센터': '지식산업센터',
  '공장': '공장', '공장창고': '공장', '창고': '창고', '물류창고': '창고',
  '건물': '건물', '빌딩': '건물', '상업용건물': '건물',
  '토지': '토지', '대지': '토지', '임야': '토지', '농지': '토지', '잡종지': '토지',
  '분양권': '분양권', '입주권': '입주권', '재건축·재개발': '입주권', '재건축재개발': '입주권',
  '전원주택': '전원주택', '도시형생활주택': '도시형생활주택', '고시원': '고시원', '기타': '기타'
};
var TRADE_TOKEN_MAP = { '매매': '매매', '매도': '매매', '전세': '전세', '월세': '월세', '반전세': '월세', '임대': '월세', '보증부월세': '월세' };
var TRADE_ORDER = ['매매', '전세', '월세'];
var ALLOWED_STATUSES = ['진행 중', '보류', '계약 완료'];
var PHONE_LABELS = { owner_phone: '매도/임대인 전화번호', buyer_phone: '매수/임차인 전화번호' };
var PHONE_RE = /(?:01[016789]|02|0[3-6][1-5]|070)[\s.\-]*\d{3,4}[\s.\-]*\d{4}/;
var TYPE_DONG_HO_REQUIRED = { '아파트': ['동', '호수'], '빌라': ['동', '호수'], '상가주택': ['동', '호수'] };
var TYPE_HO_REQUIRED = { '원룸/투룸': ['호수'], '오피스텔': ['호수'], '상가': ['호수'], '사무실': ['호수'], '지식산업센터': ['호수'] };
var TYPE_AREA_ANY_REQUIRED = { '토지': '면적(㎡)', '공장': '면적(㎡)', '창고': '면적(㎡)', '건물': '면적(㎡)', '전원주택': '면적(㎡)' };

/* 테스트 링크용 가상 배치도 단지 — 실제 단지 정보 아님 */
var FAKE_COMPLEXES = [
  { name: '더샵부평센트럴시티', kind: '단지', address: '인천광역시 부평구 십정동 630 더샵부평센트럴시티', keys: ['부평센트럴시티', '더샵부평'] },
  { name: '부평아이파크', kind: '단지', address: '인천광역시 부평구 부평동 456 부평아이파크', keys: ['부평아이파크', '부평동 456'] },
  { name: '십정동 힐스테이트', kind: '단지', address: '인천광역시 부평구 십정동 500 십정동힐스테이트', keys: ['십정힐스테이트', '십정동 500'] },
  { name: '부평동 래미안', kind: '단지', address: '인천광역시 부평구 부평동 777 부평래미안', keys: ['부평래미안', '부평동 777'] }
];
/* 테스트 링크용 가상 일반 주소 — 주소·단지 검색에서 함께 보여 준다 */
var FAKE_ADDRESSES = [
  { name: '부평동 123-4 (가상 주소)', kind: '주소', address: '인천광역시 부평구 부평동 123-4', keys: ['부평동 123-4', '123-4'] },
  { name: '부평동 555 (가상 주소)', kind: '주소', address: '인천광역시 부평구 부평동 555', keys: ['부평동 555'] },
  { name: '십정동 777 (가상 주소)', kind: '주소', address: '인천광역시 부평구 십정동 777', keys: ['십정동 777'] },
  { name: '십정동 778 (가상 주소)', kind: '주소', address: '인천광역시 부평구 십정동 778', keys: ['십정동 778'] }
];
var FAKE_PLACES = FAKE_COMPLEXES.concat(FAKE_ADDRESSES);

function normKey(v) {
  return normHeaderText(v).replace(/\s+/g, '').toLowerCase().replace(/\//g, '').replace(/·/g, '').replace(/-/g, '');
}
function _canonicalExactMap() {
  var m = {};
  Object.keys(TYPE_ALIASES).forEach(function (a) { m[normKey(a)] = TYPE_ALIASES[a]; });
  return m;
}
var _TYPE_EXACT = _canonicalExactMap();
function canonicalType(raw) {
  var key = normKey(raw);
  if (!key) return null;
  if (_TYPE_EXACT[key]) return _TYPE_EXACT[key];
  var best = null;
  Object.keys(TYPE_ALIASES).forEach(function (alias) {
    var k = normKey(alias);
    if (k.length < 2) return;
    if (key.indexOf(k) >= 0 && (best === null || k.length > best[0].length)) best = [k, TYPE_ALIASES[alias]];
  });
  return best ? best[1] : null;
}
function parseTradeStrict(raw) {
  var text = textOf(raw);
  if (!text) return { value: null, err: '계약방식을 입력해 주세요 (매매·전세·월세).' };
  var tokens = text.split(/[,/·\s]+/).filter(Boolean);
  var out = [], unknown = [];
  tokens.forEach(function (t) {
    var hit = TRADE_TOKEN_MAP[t];
    if (hit) { if (out.indexOf(hit) < 0) out.push(hit); }
    else if (unknown.indexOf(t) < 0) unknown.push(t);
  });
  if (unknown.length) return { value: null, err: '계약방식을 알 수 없습니다: ' + unknown.slice(0, 4).join(', ') + ' (가능한 값: 매매, 전세, 월세)' };
  if (!out.length) return { value: null, err: '계약방식을 입력해 주세요 (매매·전세·월세).' };
  out.sort(function (a, b) { return TRADE_ORDER.indexOf(a) - TRADE_ORDER.indexOf(b); });
  return { value: out.join(','), err: '' };
}
function toFloat(v) {
  if (v === null || v === undefined || v === '' || typeof v === 'boolean') return null;
  if (typeof v === 'number') return isNaN(v) ? null : v;
  var m = String(v).replace(/,/g, '').match(/-?\d+(?:\.\d+)?/);
  if (!m) return null;
  var n = parseFloat(m[0]);
  return isNaN(n) ? null : n;
}
function parseMoney(v) {
  if (v === null || v === undefined || v === '' || typeof v === 'boolean') return null;
  if (typeof v === 'number') {
    var n0 = v;
    if (n0 >= 10000000) n0 = n0 / 10000;
    return n0 > 0 ? Math.round(n0) : null;
  }
  var raw = textOf(v);
  if (!raw) return null;
  raw = raw.normalize ? raw.normalize('NFKC') : raw;
  raw = raw.split(/[~～]|\s-\s|부터/)[0];
  raw = raw.replace(/\/\s*\d+(?:\.\d+)?\s*(?:평|㎡|m2|m²)/ig, '');
  var s = raw.replace(/,/g, '').replace(/ /g, '').replace(/원/g, '');
  if (!s || !/\d/.test(s)) return null;
  var total = 0, matched = false, m;
  m = s.match(/(\d+(?:\.\d+)?)억/);
  if (m) { total += parseFloat(m[1]) * 10000; matched = true; s = s.slice(0, m.index) + s.slice(m.index + m[0].length); }
  m = s.match(/(\d+(?:\.\d+)?)천만/);
  if (m) { total += parseFloat(m[1]) * 1000; matched = true; s = s.slice(0, m.index) + s.slice(m.index + m[0].length); }
  m = s.match(/(\d+(?:\.\d+)?)만/);
  if (m) { total += parseFloat(m[1]); matched = true; s = s.slice(0, m.index) + s.slice(m.index + m[0].length); }
  m = s.match(/(\d+(?:\.\d+)?)천/);
  if (m && matched) { total += parseFloat(m[1]) * 1000; s = s.slice(0, m.index) + s.slice(m.index + m[0].length); }
  if (!matched) {
    m = s.match(/(\d+(?:\.\d+)?)/);
    if (!m) return null;
    var n = parseFloat(m[1]);
    if (n >= 10000000) n = n / 10000;
    return n > 0 ? Math.round(n) : null;
  }
  var rest = s.replace(/[^0-9.]/g, '');
  if (rest) { var rn = parseFloat(rest); if (rn) total += (rn < 1000 ? rn * 1000 : rn); }
  var val = Math.round(total);
  return val > 0 ? val : null;
}
function parseArea(v) {
  var s = textOf(v);
  if (!s) return { sqm: null, pyeong: null };
  var sqm = null, pyeong = null, m;
  m = s.match(/(\d+(?:\.\d+)?)\s*(?:㎡|m2|m²|제곱미터)/i);
  if (m) sqm = parseFloat(m[1]);
  m = s.match(/(\d+(?:\.\d+)?)\s*평/);
  if (m) pyeong = parseFloat(m[1]);
  if (sqm === null && pyeong === null) {
    var n = toFloat(s);
    if (n === null) return { sqm: null, pyeong: null };
    sqm = n;
  }
  if (sqm !== null) sqm = Math.round(sqm * 100) / 100;
  if (pyeong === null && sqm !== null) pyeong = Math.round((sqm / 3.305785) * 100) / 100;
  if (sqm === null && pyeong !== null) sqm = Math.round(pyeong * 3.305785 * 100) / 100;
  if (pyeong !== null) pyeong = Math.round(pyeong * 100) / 100;
  return { sqm: sqm, pyeong: pyeong };
}
function normalizeUnit(raw, suffix) {
  var s = textOf(raw).replace(/\s+/g, '');
  if (!s) return '';
  if (s.slice(-1) === suffix && s.length > 1) s = s.slice(0, -1);
  s = s.replace(/[^0-9A-Za-z가-힣]/g, '').toUpperCase();
  return s;
}
function cleanText(v, limit) {
  var s = textOf(v).replace(/\s+/g, ' ').trim();
  if (!s) return '';
  return limit ? s.slice(0, limit) : s;
}
function extractDongHo(text) {
  var s = textOf(text);
  var m = s.match(/(\d{1,3}|[A-Za-z]\d?)\s*동\s*(?:제\s*)?(\d{1,4})\s*호/);
  if (m) return { dong: m[1].toUpperCase(), ho: m[2] };
  return { dong: '', ho: '' };
}
function stripUnitFromAddress(address, dong, ho) {
  var s = address || '';
  s = s.replace(/\s+(?:제?\s*\d{1,3}\s*동\s*)?(?:제?\s*\d{1,4}\s*호)\s*$/, '').trim();
  return s;
}
function autoName(address, dong, ho, ptype) {
  var base = (address || '').replace(/\s+(?:제?\s*\d{1,3}\s*동\s*)?(?:제?\s*\d{1,4}\s*호)\s*$/, '').trim();
  var parts = [];
  if (base) parts.push(base);
  if (dong) parts.push(dong + '동');
  if (ho) parts.push(ho + '호');
  var name = parts.join(' ').trim();
  if (!name && ptype) name = ptype + ' 물건';
  if (!name && ho) name = ho + '호 물건';
  return name.slice(0, 100);
}
function josa(word, withBatchim, withoutBatchim) {
  word = (word || '').trim();
  if (!word) return withoutBatchim;
  var code = word.charCodeAt(word.length - 1);
  if (code >= 0xAC00 && code <= 0xD7A3) return ((code - 0xAC00) % 28 !== 0) ? withBatchim : withoutBatchim;
  return withoutBatchim;
}
function amountError(label, raw, parsed, required, allowZero) {
  var rawText = textOf(raw);
  if (!rawText) return required ? (label + '를 입력해 주세요.') : '';
  if (/^\s*[-−﹣]/.test(rawText)) return label + '는 0보다 큰 금액이어야 합니다 (입력값: ' + rawText.slice(0, 30) + ').';
  if (parsed === null || parsed === undefined) {
    var digits = rawText.replace(/[^\d.\-]/g, '');
    if (digits) {
      var n = parseFloat(digits);
      if (!isNaN(n) && n <= 0) {
        if (allowZero && n === 0) return '';
        return label + '는 0보다 큰 금액이어야 합니다 (입력값: ' + rawText.slice(0, 30) + ').';
      }
    }
    return label + ' 금액을 읽을 수 없습니다 (입력값: ' + rawText.slice(0, 30) + ').';
  }
  if (parsed < 0 || (parsed === 0 && !allowZero)) return label + '는 0보다 큰 금액이어야 합니다 (입력값: ' + rawText.slice(0, 30) + ').';
  return '';
}
function amountReasons(values, rec, trade) {
  var reasons = [];
  var checks = [['매매가', values.sale_price, rec.sale_price, false],
                ['보증금', values.deposit, rec.deposit, true],
                ['월세', values.rent_price, rec.rent_price, false]];
  checks.forEach(function (c) {
    if (textOf(c[1])) {
      var err = amountError(c[0], c[1], c[2], false, c[3]);
      if (err && reasons.indexOf(err) < 0) reasons.push(err);
    }
  });
  var parts = (trade || '').split(',').filter(Boolean);
  function need(part, amount, raw) {
    if (parts.indexOf(part) < 0) return;
    if (amount !== null && amount !== undefined && amount > 0) return;
    if (!textOf(raw)) {
      var msg = { '매매': '매매 거래는 매매가를 입력해 주세요.', '전세': '전세 거래는 보증금을 입력해 주세요.', '월세': '월세 거래는 월세를 입력해 주세요.' }[part];
      if (reasons.indexOf(msg) < 0) reasons.push(msg);
    }
  }
  need('매매', rec.sale_price, values.sale_price);
  need('전세', rec.deposit, values.deposit);
  need('월세', rec.rent_price, values.rent_price);
  return reasons;
}

function buildPropertyRecord(values) {
  var prepared = {};
  PROP_KEYS.forEach(function (k) { prepared[k] = values[k] || ''; });
  prepared.dong = normalizeUnit(values.dong, '동');
  prepared.ho = normalizeUnit(values.ho, '호');
  var tr = parseTradeStrict(values.trade_type);
  if (tr.value) prepared.trade_type = tr.value;
  if ((tr.value === '전세' || tr.value === '월세') && !textOf(prepared.deposit) && textOf(prepared.sale_price)
      && (tr.value === '전세' || textOf(prepared.rent_price))) {
    prepared.deposit = prepared.sale_price; prepared.sale_price = '';
  }
  var canonical = canonicalType(values.property_type);
  if (canonical) prepared.property_type = canonical;

  var address = cleanText(prepared.address, 200);
  var dong = cleanText(prepared.dong, 10) || '';
  var ho = cleanText(prepared.ho, 10) || '';
  if (!dong || !ho) {
    var ex = extractDongHo(address || '');
    dong = dong || ex.dong; ho = ho || ex.ho;
  }
  var sale = parseMoney(prepared.sale_price);
  var deposit = parseMoney(prepared.deposit);
  var rent = parseMoney(prepared.rent_price);
  var trade = tr.value || '';
  var area = parseArea(prepared.area_sqm);

  address = stripUnitFromAddress(address, dong, ho);
  var auto = autoName(address, dong, ho, canonical);

  /* 전화번호 — 매도/임대인 · 매수/임차인 (형식이 맞으면 010-0000-0000 으로 정리) */
  function cleanPhone(raw) {
    var s = textOf(raw).trim();
    if (!s || !PHONE_RE.test(s)) return '';
    var m = s.match(PHONE_RE);
    return m ? formatPhone(normDigits(m[0])) : s;
  }
  var ownerPhone = cleanPhone(prepared.owner_phone);
  var buyerPhone = cleanPhone(prepared.buyer_phone);
  var propStatus = textOf(prepared.status).trim() || '진행 중';

  return {
    name: auto || '', auto_name: auto || '', property_type: canonical || '', address: address || '',
    dong: dong || '', ho: ho || '', trade_type: trade,
    sale_price: sale, deposit: deposit, rent_price: rent,
    area_sqm: area.sqm, area_pyeong: area.pyeong,
    memo: cleanText(prepared.memo, 1000) || '',
    owner_phone: ownerPhone, buyer_phone: buyerPhone, prop_status: propStatus,
    _source: '중개톡 전용 물건 대량등록 양식'
  };
}

function validatePropertyRow(values, rec, extraFilled) {
  var reasons = [];
  if (extraFilled) reasons.push('양식에 없는 열(' + (PROP_KEYS.length + 1) + '열 이후)에 값이 있습니다.');
  var ptype = canonicalType(values.property_type);
  if (!textOf(values.property_type)) reasons.push('유형을 입력해 주세요 (예: 아파트, 빌라, 상가, 토지).');
  else if (!ptype) reasons.push('유형을 알 수 없습니다: ' + textOf(values.property_type).slice(0, 30) + ' (가능한 값: ' + PROPERTY_TYPES.join(', ') + ')');

  var tr = parseTradeStrict(values.trade_type);
  if (tr.err) reasons.push(tr.err);
  if (tr.value) reasons = reasons.concat(amountReasons(values, rec, tr.value));

  var address = (rec.address || '').trim();
  if (!address && !textOf(values.address)) reasons.push('주소를 입력해 주세요.');
  if (address.length > 200) reasons.push('주소는 200자 이하로 입력해 주세요.');
  if (textOf(values.dong).length > 10) reasons.push('동은 10자 이하로 입력해 주세요.');
  if (textOf(values.ho).length > 10) reasons.push('호수는 10자 이하로 입력해 주세요.');
  if (textOf(values.memo).length > 1000) reasons.push('특이사항은 1,000자 이하로 입력해 주세요 (현재 ' + textOf(values.memo).length + '자).');

  if (ptype) {
    var dong = (rec.dong || '').trim(), ho = (rec.ho || '').trim();
    (TYPE_DONG_HO_REQUIRED[ptype] || []).forEach(function (field) {
      if (field === '동' && !dong) reasons.push(ptype + josa(ptype, '은', '는') + ' 동을 입력해 주세요.');
      else if (field === '호수' && !ho) reasons.push(ptype + josa(ptype, '은', '는') + ' 호수를 입력해 주세요.');
    });
    (TYPE_HO_REQUIRED[ptype] || []).forEach(function (field) {
      if (field === '호수' && !ho) reasons.push(ptype + josa(ptype, '은', '는') + ' 호수를 입력해 주세요.');
    });
  }

  if (textOf(values.area_sqm)) {
    if (rec.area_sqm === null || rec.area_sqm <= 0) reasons.push('면적(㎡)은 0보다 큰 숫자로 입력해 주세요 (입력값: ' + textOf(values.area_sqm).slice(0, 30) + ').');
  }
  if (ptype && TYPE_AREA_ANY_REQUIRED[ptype]) {
    var hasArea = rec.area_sqm !== null && rec.area_sqm !== undefined && rec.area_sqm > 0;
    if (!hasArea) reasons.push(ptype + josa(ptype, '은', '는') + ' ' + TYPE_AREA_ANY_REQUIRED[ptype] + '을 입력해 주세요.');
  }

  Object.keys(PHONE_LABELS).forEach(function (key) {
    var raw = textOf(values[key]);
    if (raw && !PHONE_RE.test(raw)) reasons.push(PHONE_LABELS[key] + ' 형식이 올바르지 않습니다 (입력값: ' + raw.slice(0, 30) + ').');
  });
  var st = textOf(values.status).trim();
  if (st && ALLOWED_STATUSES.indexOf(st) < 0) {
    reasons.push("상태는 '진행 중'·'보류'·'계약 완료' 중 하나로 입력해 주세요 (입력값: " + st.slice(0, 20) + ').');
  }
  return reasons;
}

function normAddrForDup(v) { return textOf(v).normalize ? textOf(v).normalize('NFKC').replace(/[\s,·]+/g, '') : textOf(v).replace(/[\s,·]+/g, ''); }

function matchComplex(rec) {
  var hay = normKey((rec.name || '') + ' ' + (rec.address || ''));
  var hits = FAKE_COMPLEXES.filter(function (c) {
    return c.keys.some(function (k) { return hay.indexOf(normKey(k)) >= 0; });
  });
  if (hits.length === 1) return { status: 'confirmed', chosen: hits[0], keyword: hits[0].name, candidates: [] };
  if (hits.length > 1) return { status: 'ambiguous', keyword: rec.address || rec.name, candidates: hits };
  var kw = rec.address || rec.name || '';
  return { status: 'none', keyword: kw, candidates: [] };
}

async function parsePropertyFile(arrayBuffer) {
  var aoa = await readAoA(arrayBuffer);
  var header = aoa.length ? aoa[0] : [];
  if (!headersMatch(header, PROP_HEADERS)) return { mismatch: true };

  var rows = [], seen = {};
  for (var r = 1; r < aoa.length; r++) {
    var line = aoa[r] || [];
    var values = {}, anyVal = false;
    for (var c = 0; c < PROP_KEYS.length; c++) {
      var t = textOf(line[c]);
      values[PROP_KEYS[c]] = t;
      if (t) anyVal = true;
    }
    var extra = false;
    for (var x = PROP_KEYS.length; x < line.length; x++) if (textOf(line[x])) { extra = true; break; }
    if (!anyVal && !extra) continue;

    var rec = buildPropertyRecord(values);
    var validateReasons = validatePropertyRow(values, rec, extra);

    var cx = matchComplex(rec);
    var addressMatched = false;
    var address = rec.address || '';
    if (cx.status === 'confirmed') { address = cx.chosen.address || address; addressMatched = true; }

    var name = rec.name || autoName(address, rec.dong, rec.ho, rec.property_type);
    var status = 'normal';
    var warnReasons = [];
    if (!name) { status = 'invalid'; if (validateReasons.indexOf('물건명을 만들 수 없습니다. 이름을 입력해 주세요.') < 0) validateReasons.push('물건명을 만들 수 없습니다. 이름을 입력해 주세요.'); }
    if (!address && !rec.ho) { if (status !== 'invalid') status = 'warning'; warnReasons.push('주소·동·호가 없습니다. 확인해 주세요.'); }

    var complexWarnOnly = false;
    if (cx.status === 'ambiguous') {
      if (status === 'normal') { status = 'warning'; complexWarnOnly = true; }
      warnReasons.push('비슷한 이름의 단지가 ' + cx.candidates.length + '곳입니다 — 이 아파트가 맞나요?');
    } else if (cx.status === 'none' && cx.keyword) {
      if (status === 'normal') { status = 'warning'; complexWarnOnly = true; }
      warnReasons.push("배치도에 '" + cx.keyword + "' 단지가 없습니다 — 주소를 눌러 주소·단지 검색으로 골라 주세요.");
    }

    /* 같은 파일 안 중복 — 주소·동·호 */
    var key = normAddrForDup(address) + '|' + (rec.dong || '').toUpperCase() + '|' + (rec.ho || '').toUpperCase();
    var inBatch = !!(rec.ho && Object.prototype.hasOwnProperty.call(seen, key));
    if (rec.ho) seen[key] = true;
    if (inBatch) { status = 'duplicate'; warnReasons.push('입력 안에서 같은 주소·동·호가 두 번 나옵니다.'); }

    var errors = validateReasons.slice();
    var reason;
    if (errors.length) {
      status = 'invalid';
      var extraWarn = warnReasons.filter(function (w) { return w.indexOf('배치도에') !== 0; });
      reason = errors.concat(extraWarn).join(' ');
      complexWarnOnly = false;
    } else {
      reason = warnReasons.join(' ');
    }
    var selected = !(status === 'invalid' || status === 'duplicate');
    rows.push({
      row: r + 1, selected: selected, status: status, reason: reason, errors: errors,
      source: rec._source, name: name, auto_name: rec.auto_name, property_type: rec.property_type, address: address,
      address_matched: addressMatched, dong: rec.dong, ho: rec.ho, trade_type: rec.trade_type,
      sale_price: rec.sale_price, deposit: rec.deposit, rent_price: rec.rent_price,
      area_sqm: rec.area_sqm, area_pyeong: rec.area_pyeong,
      memo: rec.memo, owner_phone: rec.owner_phone, buyer_phone: rec.buyer_phone,
      prop_status: rec.prop_status,
      complex: cx, _complexWarnOnly: complexWarnOnly
    });
    if (rows.length >= 500) break;
  }
  return { mismatch: false, rows: rows };
}

/* 물건 미리보기 렌더링 (실제 properties.html 의 pbulkRenderPreview 모양 그대로) */
function pbulkEsc(v) { return esc(v); }

function pbulkTypeOptions(cur) {
  var types = ['', '아파트', '빌라', '원룸/투룸', '단독/다가구', '상가주택', '다가구주택', '단독주택', '오피스텔', '상가', '사무실',
    '지식산업센터', '공장', '창고', '건물', '토지', '분양권', '입주권', '전원주택', '도시형생활주택', '고시원', '기타'];
  if (cur && types.indexOf(cur) < 0) types.push(cur);
  return types.map(function (t) {
    return '<option value="' + esc(t) + '"' + (t === (cur || '') ? ' selected' : '') + '>' + (t ? esc(t) : '선택') + '</option>';
  }).join('');
}
function pbulkTradeOptions(cur) {
  var trades = ['', '매매', '전세', '월세', '매매,전세', '전세,월세'];
  if (cur && trades.indexOf(cur) < 0) trades.push(cur);
  return trades.map(function (t) {
    return '<option value="' + esc(t) + '"' + (t === (cur || '') ? ' selected' : '') + '>' + (t ? esc(t) : '선택') + '</option>';
  }).join('');
}
function pbulkStatusLabel(r) {
  if (r.status === 'duplicate') return '<span class="pbulk-status pbulk-st-dup">중복</span>';
  if (r.status === 'invalid') return '<span class="pbulk-status pbulk-st-bad">확인 필요</span>';
  if (r.status === 'warning') return '<span class="pbulk-status pbulk-st-warn">확인</span>';
  return '';
}
function pbulkNumVal(v) { return (v === null || v === undefined) ? '' : v; }

function cxBoxHtml(i, r) {
  var cx = r.complex;
  if (!cx || cx.status === 'confirmed') return '';
  /* 값이 잘못된 행(확인 필요)·중복 행에는 단지 확인 상자를 띄우지 않는다 (실제 미리보기와 같음) */
  if (r.status === 'invalid' || r.status === 'duplicate') return '';
  if (cx.status === 'none') {
    return '<div class="pbulk-cx"><div class="pbulk-cx-q">🏢 배치도에서 이 단지를 찾지 못했습니다</div>'
      + '<div class="pbulk-cx-note">주소를 눌러 <b>주소·단지 검색</b>으로 찾아 주세요.</div></div>';
  }
  var cands = cx.candidates || [];
  var opts = '<option value="">— 단지를 골라 주세요 —</option>';
  cands.forEach(function (c, ci) {
    opts += '<option value="' + ci + '"' + (r._cxPick === ci ? ' selected' : '') + '>' + esc(c.name + ' · ' + c.address.slice(0, 26) + ' [배치도]') + '</option>';
  });
  opts += '<option value="none"' + (r._cxPick === 'none' ? ' selected' : '') + '>목록에 없음 — 주소 직접 입력</option>';
  return '<div class="pbulk-cx"><div class="pbulk-cx-q">🏢 이 아파트가 맞나요? <span class="pbulk-cx-warn">(' + cands.length + '곳)</span></div>'
    + '<select onchange="pbulkPickComplex(' + i + ', this.value)">' + opts + '</select>'
    + '<div class="pbulk-cx-note">내 배치도 단지를 먼저 보여 줍니다. 고르면 주소·동·호가 그 단지 기준으로 저장됩니다. '
    + '<a href="javascript:void(0)" onclick="pbulkSearchComplex(' + i + ')">🔎 다시 검색</a></div></div>';
}

/* 주소 칸 — 누르면 바로 주소·단지 검색 창이 열린다 (2026-12-22 대표님 지시) */
function pbulkAddrCell(i, r) {
  var addr = (r.address || '').trim();
  return '<button type="button" class="pbulk-addr' + (addr ? '' : ' is-empty') + '" id="pbulk_addr_' + i + '"'
    + ' onclick="pbulkSearchComplex(' + i + ')" title="눌러서 주소·단지 검색">'
    + '<span class="pbulk-addr-text">' + (addr ? esc(addr) : '주소 검색') + '</span>'
    + '<span class="pbulk-addr-ico" aria-hidden="true">🔎</span></button>'
    + cxBoxHtml(i, r);
}

/* 상태 드롭다운 — 진행 중 · 보류 · 계약 완료 */
function pbulkPropStatusOptions(cur) {
  var sts = ['진행 중', '보류', '계약 완료'];
  var c = cur || '진행 중';
  if (sts.indexOf(c) < 0) sts.push(c);
  return sts.map(function (t) {
    return '<option value="' + esc(t) + '"' + (t === c ? ' selected' : '') + '>' + esc(t) + '</option>';
  }).join('');
}

function renderPropertyPreview() {
  var rows = state.pbRows || [];
  var html = [];
  rows.forEach(function (r, i) {
    var cls = 'pbulk-row' + (r.status === 'duplicate' ? ' is-dup' : '') + (r.status === 'invalid' ? ' is-bad' : '') + (r.selected ? '' : ' is-off');
    var reasonCls = r.status === 'duplicate' ? ' is-dup' : (r.status === 'invalid' ? ' is-bad' : '');
    var note = r.reason || '';
    html.push('<tr class="' + cls + '" id="pbulk_row_' + i + '">'
      + '<td style="text-align:center;"><input type="checkbox" ' + (r.selected ? 'checked' : '') + ' onchange="pbulkToggle(' + i + ', this.checked)"></td>'
      + '<td><select class="pbulk-select" title="상태" onchange="pbulkSet(' + i + ',\'prop_status\',this.value)">' + pbulkPropStatusOptions(r.prop_status) + '</select></td>'
      + '<td><select class="pbulk-select" onchange="pbulkSet(' + i + ',\'property_type\',this.value)">' + pbulkTypeOptions(r.property_type) + '</select></td>'
      + '<td>' + pbulkAddrCell(i, r) + '</td>'
      + '<td><div class="pbulk-dha">'
      + '<input class="pbulk-cell pbulk-short" placeholder="동" title="동" value="' + esc(r.dong) + '" maxlength="10" oninput="pbulkSet(' + i + ',\'dong\',this.value)">'
      + '<input class="pbulk-cell pbulk-short" placeholder="호" title="호수" value="' + esc(r.ho) + '" maxlength="10" oninput="pbulkSet(' + i + ',\'ho\',this.value)">'
      + '<input class="pbulk-cell pbulk-num" placeholder="㎡" title="면적(㎡)" inputmode="decimal" value="' + esc(pbulkNumVal(r.area_sqm)) + '" oninput="pbulkSet(' + i + ',\'area_sqm\',this.value)"></div></td>'
      + '<td><input class="pbulk-cell" placeholder="특이사항" value="' + esc(r.memo) + '" maxlength="1000" oninput="pbulkSet(' + i + ',\'memo\',this.value)"></td>'
      + '<td><input class="pbulk-cell" inputmode="tel" placeholder="010-0000-0000" value="' + esc(r.owner_phone) + '" maxlength="20" oninput="pbulkSet(' + i + ',\'owner_phone\',this.value)"></td>'
      + '<td><input class="pbulk-cell" inputmode="tel" placeholder="010-0000-0000" value="' + esc(r.buyer_phone) + '" maxlength="20" oninput="pbulkSet(' + i + ',\'buyer_phone\',this.value)"></td>'
      + '<td><select class="pbulk-select" onchange="pbulkSet(' + i + ',\'trade_type\',this.value)">' + pbulkTradeOptions(r.trade_type) + '</select></td>'
      + '<td><input class="pbulk-cell pbulk-num" inputmode="numeric" value="' + esc(pbulkNumVal(r.sale_price)) + '" oninput="pbulkSet(' + i + ',\'sale_price\',this.value)"></td>'
      + '<td><div class="pbulk-rent"><input class="pbulk-cell pbulk-num" inputmode="numeric" placeholder="보증금" title="보증금(만원)" value="' + esc(pbulkNumVal(r.deposit)) + '" oninput="pbulkSet(' + i + ',\'deposit\',this.value)">'
      + '<span class="pbulk-rent-sep">/</span>'
      + '<input class="pbulk-cell pbulk-num" inputmode="numeric" placeholder="월세" title="월세(만원)" value="' + esc(pbulkNumVal(r.rent_price)) + '" oninput="pbulkSet(' + i + ',\'rent_price\',this.value)"></div></td>'
      + '</tr>');
    if (note) {
      html.push('<tr class="pbulk-msg' + reasonCls + '" id="pbulk_msg_' + i + '"><td colspan="11">'
        + pbulkStatusLabel(r) + '<span class="pbulk-reason' + reasonCls + '">' + esc(note) + '</span></td></tr>');
    }
  });
  $('pbulk_preview_body').innerHTML = html.join('');

  var total = rows.length;
  var ready = rows.filter(function (r) { return r.selected; }).length;
  var dup = rows.filter(function (r) { return r.status === 'duplicate'; }).length;
  var bad = rows.filter(function (r) { return r.status === 'invalid'; }).length;
  var warn = rows.filter(function (r) { return r.status === 'warning'; }).length;
  var matched = rows.filter(function (r) { return r.address_matched; }).length;
  var ownerPhone = rows.filter(function (r) { return r.owner_phone; }).length;
  var buyerPhone = rows.filter(function (r) { return r.buyer_phone; }).length;

  var sum = '<b>총 ' + total + '건</b>'
    + '<span class="pbulk-chip pbulk-chip-ok">등록 가능 ' + ready + '건</span>'
    + (dup ? '<span class="pbulk-chip pbulk-chip-dup">중복 ' + dup + '건</span>' : '')
    + (bad ? '<span class="pbulk-chip pbulk-chip-bad">확인 필요 ' + bad + '건</span>' : '')
    + ' <span style="color:#6a7480;font-size:12.5px;">주소관리 연결 ' + matched + '건'
    + (ownerPhone ? ' · 매도/임대인 전화번호 ' + ownerPhone + '건(기존 고객 0건)' : '')
    + (buyerPhone ? ' · 매수/임차인 전화번호 ' + buyerPhone + '건(기존 고객 0건)' : '')
    + (warn ? ' · 확인 ' + warn + '건' : '') + '</span>';
  $('pbulk_summary').innerHTML = sum;
  $('pbulk_warn').textContent = '';
  pbulkUpdateCount();
}

function pbulkSet(i, key, val) {
  if (!state.pbRows[i]) return;
  state.pbRows[i][key] = val;
}
function pbulkToggle(i, on) {
  if (!state.pbRows[i]) return;
  state.pbRows[i].selected = !!on;
  var tr = $('pbulk_row_' + i);
  if (tr) tr.classList.toggle('is-off', !on);
  var msg = $('pbulk_msg_' + i);
  if (msg) msg.classList.toggle('is-off', !on);
  pbulkUpdateCount();
}
function pbulkSelectAll(on) {
  (state.pbRows || []).forEach(function (r, i) {
    r.selected = !!on;
    var cb = document.querySelector('#pbulk_row_' + i + ' input[type=checkbox]');
    if (cb) cb.checked = !!on;
    var tr = $('pbulk_row_' + i);
    if (tr) tr.classList.toggle('is-off', !on);
    var msg = $('pbulk_msg_' + i);
    if (msg) msg.classList.toggle('is-off', !on);
  });
  var all = $('pbulk_check_all');
  if (all) all.checked = !!on;
  pbulkUpdateCount();
}
function pbulkUpdateCount() {
  var n = (state.pbRows || []).filter(function (r) { return r.selected; }).length;
  var c = $('pbulk_count'), b = $('pbulk_commit_btn');
  if (c) c.textContent = n + '건 선택';
  if (b) { b.textContent = '선택한 ' + n + '건 일괄 등록'; b.disabled = n === 0; }
}
function pbulkCommit() {
  var n = (state.pbRows || []).filter(function (r) { return r.selected; }).length;
  bstNotice('테스트 링크입니다 — 실제 등록은 되지 않습니다.\n실제 중개톡에서는 [선택한 ' + n + '건 일괄 등록]을 누르면 표의 값 그대로 물건이 등록됩니다.\n(공동중개 게시판 자동 공개 없음 · 알림톡·자동발송 예약 0건)');
}

/* 주소·단지 검색 (가상 주소·단지 목록) — 주소 칸을 누르면 바로 열린다 */
var _cxIndex = null;
var _cxHits = [];
function pbulkSearchComplex(i) {
  _cxIndex = i;
  var r = state.pbRows[i];
  if (!r) return;
  var input = $('cx_search_input');
  input.value = r.address || (r.complex && r.complex.keyword) || r.name || '';
  $('cx_search_result').innerHTML = '';
  var m = $('cx_search_modal');
  m.style.display = 'flex';
  m.classList.add('show');
  cxSearchRun();
  setTimeout(function () { try { input.focus(); input.select(); } catch (e) {} }, 30);
}
function cxSearchRun() {
  var q = $('cx_search_input').value.trim();
  var box = $('cx_search_result');
  var nq = normKey(q);
  if (nq.length < 2) { box.innerHTML = '<div style="color:#6a7480;">주소나 단지 이름을 두 글자 이상 넣어 주세요.</div>'; return; }
  _cxHits = FAKE_PLACES.filter(function (c) {
    return normKey(c.name).indexOf(nq) >= 0 || normKey(c.address).indexOf(nq) >= 0
      || c.keys.some(function (k) { return normKey(k).indexOf(nq) >= 0 || nq.indexOf(normKey(k)) >= 0; });
  });
  if (!_cxHits.length) {
    box.innerHTML = '<div style="color:#b3382c; font-weight:600; word-break:keep-all;">"' + esc(q) + '" 로 주소·단지를 찾지 못했습니다. 다른 주소나 단지 이름으로 찾아 보세요.</div>';
    return;
  }
  box.innerHTML = _cxHits.map(function (c, idx) {
    return '<button type="button" class="cx-result-item" onclick="cxPick(' + idx + ')">'
      + '<span class="cx-result-name">'
      + '<span class="cx-kind' + (c.kind === '단지' ? ' is-complex' : '') + '">' + (c.kind === '단지' ? '단지' : '주소') + '</span>'
      + (c.kind === '단지' ? '🏢 ' : '📍 ') + esc(c.name) + '</span>'
      + '<span class="cx-result-addr">' + esc(c.address) + '</span></button>';
  }).join('');
}
function cxPick(idx) {
  var r = state.pbRows[_cxIndex];
  var c = _cxHits[idx];
  if (!r || !c) return;
  r.complex = { status: 'confirmed', chosen: c, keyword: c.name, candidates: [] };
  r.address = c.address;
  r.address_matched = true;
  r._cxPick = undefined;
  if (!r.name || r.name === r.auto_name) {
    r.name = (c.name + (r.dong ? ' ' + r.dong + '동' : '') + (r.ho ? ' ' + r.ho + '호' : '')).slice(0, 100);
  }
  if (r.status === 'warning' && r._complexWarnOnly) { r.status = 'normal'; r.reason = ''; r._complexWarnOnly = false; }
  cxSearchClose();
  renderPropertyPreview();
  toast((c.kind === '단지' ? '🏢 ' : '📍 ') + c.name + ' 주소로 연결했습니다. (테스트 링크 · 화면에서만)');
}
function cxSearchClose() {
  var m = $('cx_search_modal');
  if (!m) return;
  m.classList.remove('show');
  m.style.display = 'none';
}
function pbulkPickComplex(i, val) {
  var r = state.pbRows[i];
  if (!r) return;
  if (val === '') { r._cxPick = undefined; renderPropertyPreview(); return; }
  if (val === 'none') { r._cxPick = 'none'; r.complex = { status: 'confirmed', chosen: { name: '(주소 직접 입력)', address: r.address } }; renderPropertyPreview(); return; }
  var cand = (r.complex.candidates || [])[Number(val)];
  if (!cand) return;
  r._cxPick = Number(val);
  r.complex = { status: 'confirmed', chosen: cand, keyword: cand.name, candidates: [] };
  r.address = cand.address; r.address_matched = true;
  if (r.status === 'warning' && r._complexWarnOnly) { r.status = 'normal'; r.reason = ''; r._complexWarnOnly = false; }
  renderPropertyPreview();
}

/* 물건 안내 창 · 다운로드 · 파일 */
function pbulkOpen() {
  state.pbRows = []; state.pbMeta = null; state.pbFile = null;
  $('pbulk_file').value = '';
  $('pbulk_error').style.display = 'none';
  $('pbulk_file_list').innerHTML = '';
  var done = $('pbulk_tpl_done'); if (done) done.style.display = 'none';
  pbulkShow('pbulk_input_modal');
}
function pbulkShow(id) { var m = $(id); if (m) { m.classList.add('show'); m.style.display = 'flex'; } }
function pbulkHide(id) { var m = $(id); if (m) { m.classList.remove('show'); m.style.display = 'none'; } }
function pbulkCloseInput() { pbulkHide('pbulk_input_modal'); }
async function pbulkDownloadTemplate() {
  var ok = await downloadTemplateFile('property');
  if (ok) { var done = $('pbulk_tpl_done'); if (done) done.style.display = 'block'; }
}
function pbulkFmtSize(n) {
  if (n >= 1024 * 1024) return (n / 1024 / 1024).toFixed(1) + 'MB';
  if (n >= 1024) return Math.round(n / 1024) + 'KB';
  return n + 'B';
}
function pbulkRenderFiles(list) {
  var box = $('pbulk_file_list');
  box.innerHTML = '';
  if (!list || !list.length) return;
  var f = list[0];
  var row = document.createElement('div');
  row.className = 'pbulk-file';
  row.innerHTML = '<span style="font-size:15px;">📄</span>'
    + '<span class="pbulk-file-name" title="' + esc(f.name) + '">' + esc(f.name) + '</span>'
    + '<span class="pbulk-file-size">' + pbulkFmtSize(f.size) + '</span>'
    + '<button type="button" class="pbulk-file-x" title="빼기" onclick="pbulkRemoveFile()">&times;</button>';
  box.appendChild(row);
}
function pbulkRemoveFile() {
  state.pbFile = null;
  $('pbulk_file_list').innerHTML = '';
  $('pbulk_error').style.display = 'none';
}
function pbulkShowError(msg) {
  var e = $('pbulk_error');
  e.textContent = msg;
  e.style.display = 'block';
}
async function pbulkPickFiles(files) {
  var f = files && files[0];
  $('pbulk_file').value = '';
  if (!f) return;
  state.pbFile = f;
  pbulkRenderFiles([f]);
  await pbulkReadFile(f);
}
async function pbulkReadFile(file) {
  $('pbulk_error').style.display = 'none';
  var out;
  try {
    var buf = await file.arrayBuffer();
    out = await parsePropertyFile(buf);
  } catch (e) {
    if (e && e.kind === 'tool') { bstNotice(e.message); return; }
    pbulkShowError(TEMPLATE_MSG.property);
    return;
  }
  if (out.mismatch) { pbulkShowError(TEMPLATE_MSG.property); return; }
  if (!out.rows.length) {
    pbulkShowError('양식은 확인했지만 등록할 물건이 없습니다. 2행부터 물건을 적어 주세요.');
    return;
  }
  state.pbRows = out.rows;
  pbulkHide('pbulk_input_modal');
  renderPropertyPreview();
  pbulkShow('pbulk_preview_modal');
}
function pbulkCancelPreview() {
  pbulkHide('pbulk_preview_modal');
  state.pbRows = [];
}
async function handlePropertyFile(file, openInput) {
  if (openInput) { pbulkOpen(); }
  else { $('pbulk_error').style.display = 'none'; }
  state.pbFile = file;
  pbulkRenderFiles([file]);
  await pbulkReadFile(file);
}

/* ══════════════════════════════════════════════════════════════════
   3) 화면 전환 · 상단 체험 버튼 · 공통
   ══════════════════════════════════════════════════════════════════ */
function setMode(mode) {
  state.mode = mode;
  Array.prototype.forEach.call(document.querySelectorAll('.bst-switch-btn'), function (b) {
    var on = b.getAttribute('data-mode') === mode;
    b.classList.toggle('is-active', on);
    b.setAttribute('aria-selected', on ? 'true' : 'false');
  });
  $('screen_customer').style.display = (mode === 'customer') ? '' : 'none';
  $('screen_property').style.display = (mode === 'property') ? '' : 'none';
  closeBulkGuideModal(); cancelBulkPreview();
  pbulkHide('pbulk_input_modal'); pbulkHide('pbulk_preview_modal');
  bstNoticeClose(); cxSearchClose();
}

async function uploadSampleForCurrentMode() {
  var mode = state.mode;
  try {
    var res = await fetch(SAMPLE_URL[mode], { cache: 'no-store' });
    if (!res.ok) throw new Error('HTTP ' + res.status);
    var buf = await res.arrayBuffer();
    var fname = mode === 'customer' ? '중개톡_고객_대량등록_전용양식_샘플.xlsx' : '중개톡_물건_대량등록_전용양식_샘플.xlsx';
    var file = new File([buf], fname, { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    if (mode === 'customer') { closeBulkGuideModal(); await handleCustomerFile(file); }
    else { await handlePropertyFile(file, true); }
  } catch (e) {
    bstNotice('샘플 파일을 불러오지 못했습니다: ' + e.message);
  }
}

async function uploadRandomForCurrentMode() {
  var mode = state.mode;
  var XLSX;
  try { XLSX = await loadSheetJs(); }
  catch (e) { bstNotice(e.message); return; }
  var rows = (mode === 'customer')
    ? [['이름', '전화번호', '메모'], ['가상이름', '010-0000-0000', '임의 양식 (차단 체험)'], ['가상둘', '010-0000-0001', '']]
    : [['매물명', '위치', '가격'], ['가상 물건', '인천 부평구 어딘가', '3억'], ['가상 물건2', '인천 부평구 다른 곳', '5억']];
  var ws = XLSX.utils.aoa_to_sheet(rows);
  var wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
  var out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  var file = new File([out], '임의양식_시험.xlsx', { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  if (mode === 'customer') { closeBulkGuideModal(); await handleCustomerFile(file); }
  else { await handlePropertyFile(file, true); }
}

async function uploadOwnFile(file) {
  if (!file) return;
  if (!/\.(xlsx|xlsm)$/i.test(file.name)) {
    if (state.mode === 'customer') bstNotice(TEMPLATE_MSG.customer);
    else { pbulkOpen(); pbulkRenderFiles([file]); pbulkShowError(TEMPLATE_MSG.property); }
    return;
  }
  if (state.mode === 'customer') { closeBulkGuideModal(); await handleCustomerFile(file); }
  else { await handlePropertyFile(file, true); }
}

document.addEventListener('DOMContentLoaded', function () {
  /* 화면 전환 */
  Array.prototype.forEach.call(document.querySelectorAll('.bst-switch-btn'), function (b) {
    b.addEventListener('click', function () { setMode(b.getAttribute('data-mode')); });
  });
  /* 상단 체험 버튼 */
  $('btn_sample').addEventListener('click', uploadSampleForCurrentMode);
  $('btn_random').addEventListener('click', uploadRandomForCurrentMode);
  $('bst_file').addEventListener('change', function (ev) {
    var f = ev.target.files && ev.target.files[0];
    ev.target.value = '';
    if (f) uploadOwnFile(f);
  });
  /* 바깥 클릭 · ESC 로 닫기 */
  var overlayClosers = {
    bulk_guide_modal: closeBulkGuideModal,
    bulk_preview_modal: cancelBulkPreview,
    pbulk_input_modal: pbulkCloseInput,
    pbulk_preview_modal: pbulkCancelPreview,
    cx_search_modal: cxSearchClose,
    bst_notice_modal: bstNoticeClose
  };
  Object.keys(overlayClosers).forEach(function (id) {
    var el = $(id);
    if (el) el.addEventListener('click', function (e) { if (e.target === el) overlayClosers[id](); });
  });
  document.addEventListener('keydown', function (e) {
    if (e.key !== 'Escape') return;
    if ($('cx_search_modal').classList.contains('show')) { cxSearchClose(); return; }
    if ($('bst_notice_modal').classList.contains('show')) { bstNoticeClose(); return; }
    if ($('pbulk_input_modal').classList.contains('show')) { pbulkCloseInput(); return; }
    if ($('pbulk_preview_modal').classList.contains('show')) { pbulkCancelPreview(); return; }
    if ($('bulk_guide_modal').classList.contains('show')) { closeBulkGuideModal(); return; }
    if ($('bulk_preview_modal').classList.contains('show')) { cancelBulkPreview(); return; }
  });
  /* 안내 문구 확인용 — 첫 진입은 고객 화면 */
  setMode('customer');
});
