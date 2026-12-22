/* 고객 엑셀 대량등록 · 항목 연결 미리보기 — GitHub Pages 테스트 시안용 화면 스크립트
   2026-12-22 · 중개톡 customers.html 의 csx 패널 코드(디자인·문구·DOM)를 그대로 살리고,
   서버 호출 자리만 브라우저 안 계산(DemoEngine)으로 바꾼 것. 실제 서버·DB·개인정보 없음. */
(function () {
  'use strict';
  if (window.__CSX_READY) return;
  window.__CSX_READY = true;

  var E = window.DemoEngine, D = window.DEMO_DATA;
  /* 저장 위치 — 서버 app/customer_excel_smart.py 의 FIELD_TARGETS 와 같은 순서·같은 키 */
  var TARGETS = D.TARGETS;
  var MERGE = D.MERGE, SKIP = D.SKIP;

  var _sample = null;      // 지금 보고 있는 엑셀 자료 (가상 샘플 또는 브라우저에서 읽은 파일)
  var _analysis = null;
  var _mapping = null;     // {열번호: 저장위치} — null 이면 자동 연결
  var _preview = null;
  var _timer = null;
  var _baseSummary = '';

  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  function modalEl() { return document.getElementById('bulk_preview_modal'); }

  var _toastTimer = null;
  function toast(msg) {
    var el = document.getElementById('demo_toast');
    if (!el) return;
    el.textContent = msg;
    el.classList.add('show');
    clearTimeout(_toastTimer);
    _toastTimer = setTimeout(function () { el.classList.remove('show'); }, 2600);
  }
  window.showNotice = function (msg) { toast(msg); };

  /* ── '엑셀 항목 확인 및 연결' 판 만들기 ───────────────────────────── */
  function ensurePanel() {
    var panel = document.getElementById('csx_panel');
    if (panel) return panel;
    var body = modalEl() && modalEl().querySelector('.modal-body');
    if (!body) return null;
    panel = document.createElement('div');
    panel.id = 'csx_panel';
    panel.innerHTML =
      '<div class="csx-head">'
      + '<div class="csx-head-main">'
      + '<b class="csx-title">엑셀 항목 확인 및 연결</b>'
      + '<span class="csx-desc">자동으로 연결된 항목이 맞는지 확인해 주세요. 다른 항목으로 변경할 수 있습니다.</span>'
      + '</div>'
      + '<span class="csx-badge" id="csx_auto_badge"></span>'
      + '<button type="button" class="csx-auto" id="csx_auto">↻ 자동으로 다시 맞추기</button>'
      + '</div>'
      + '<div class="csx-cards" id="csx_cards"></div>'
      + '<div id="csx_note"></div>';
    var first = body.firstChild;
    if (first) body.insertBefore(panel, first); else body.appendChild(panel);
    document.getElementById('csx_auto').addEventListener('click', function () {
      _mapping = null;                 // 자동값으로 되돌린다
      reloadPreview();
    });
    return panel;
  }

  function selectHtml(idx, current) {
    var h = '<select class="csx-sel" data-idx="' + idx + '" aria-label="' + esc(idx) + '열 저장 항목">';
    h += '<option value="">항목 선택</option>';
    TARGETS.forEach(function (t) {
      h += '<option value="' + t[0] + '"' + (current === t[0] ? ' selected' : '') + '>' + t[1] + '</option>';
    });
    h += '<option value="' + MERGE + '"' + (current === MERGE ? ' selected' : '') + '>비고에 합치기</option>';
    h += '<option value="' + SKIP + '"' + (current === SKIP ? ' selected' : '') + '>사용 안 함</option>';
    return h + '</select>';
  }

  /* 카드 뼈대 — 열 구성이 바뀔 때만 새로 그린다(드롭다운 조작 중 화면이 튀지 않게) */
  function buildCards(analysis, byIdx) {
    var wrap = document.getElementById('csx_cards');
    if (!wrap) return;
    var cols = (analysis && analysis.columns) || [];
    var sig = cols.map(function (c) {
      return c.index + ':' + (c.header_raw || '') + ':' + (c.samples || []).join('|') + ':' + (c.sample_count || '');
    }).join('~');
    if (wrap.getAttribute('data-sig') === sig) return;
    wrap.innerHTML = cols.map(function (c) {
      var rep = byIdx[String(c.index)] || {};
      var samples = c.samples || [];
      var first = samples.length ? samples[0] : '';
      var cnt = (c.sample_count != null) ? c.sample_count : samples.length;
      var head = c.header_raw ? '<span class="csx-orig" title="엑셀 원래 제목줄">' + esc(c.header_raw) + '</span>' : '';
      return '<div class="csx-card" data-idx="' + c.index + '">'
        + '<div class="csx-src">'
        +   '<div class="csx-cap"><span class="csx-col">' + esc(c.letter) + '열</span> · 엑셀 원본 ' + head + '</div>'
        +   '<div class="csx-sample-row">'
        +     '<div class="csx-sample">' + (first ? esc(first) : '<span class="csx-empty">(빈 열)</span>') + '</div>'
        +     (cnt > 1 ? '<span class="csx-count">외 ' + (cnt - 1) + '건</span>' : '')
        +   '</div>'
        + '</div>'
        + '<div class="csx-arrow" aria-hidden="true">→</div>'
        + '<div class="csx-dst">'
        +   '<div class="csx-cap">중개톡 저장 항목<span class="csx-stat"></span></div>'
        +   selectHtml(c.index, rep.requested || rep.target || '')
        + '</div>'
        + '<div class="csx-msg"></div>'
        + '</div>';
    }).join('');
    wrap.setAttribute('data-sig', sig);
    wrap.querySelectorAll('select.csx-sel').forEach(function (sel) {
      sel.addEventListener('change', function () {
        if (!_mapping) _mapping = {};
        _mapping[sel.getAttribute('data-idx')] = sel.value;
        scheduleReload();
      });
    });
  }

  function renderPanel(analysis, preview) {
    var panel = ensurePanel();
    if (!panel || !analysis) return;
    var cols = analysis.columns || [];
    var report = (preview && preview.mapping_report) || [];
    var byIdx = {};
    report.forEach(function (r) { byIdx[String(r.index)] = r; });
    buildCards(analysis, byIdx);

    // 배지 — 자동으로 고객 항목에 연결된 열 수
    var autoCnt = (preview && typeof preview.auto_recognized === 'number')
      ? preview.auto_recognized
      : cols.filter(function (c) { return c.guess && String(c.guess).indexOf('__') !== 0; }).length;
    var badge = document.getElementById('csx_auto_badge');
    if (badge) badge.textContent = '✓ ' + autoCnt + '개 항목 자동 인식 완료';

    cols.forEach(function (c) {
      var card = panel.querySelector('.csx-card[data-idx="' + c.index + '"]');
      if (!card) return;
      var rep = byIdx[String(c.index)] || { status: 'unclear', requested: c.guess || MERGE, target: c.guess || MERGE, message: '' };
      var st = rep.status || 'unclear';
      card.className = 'csx-card csx-st-' + st;
      card.setAttribute('data-status', st);
      var stat = card.querySelector('.csx-stat');
      if (stat) {
        if (st === 'ok') stat.textContent = '✓ 정상 연결';
        else if (st === 'error') stat.textContent = '✕ 중복 연결';
        else stat.textContent = (rep.target === SKIP) ? '! 사용 안 함' : '! 미연결';
      }
      var sel = card.querySelector('select.csx-sel');
      if (sel && document.activeElement !== sel) {
        sel.value = rep.requested || rep.target || '';
      }
      var msg = card.querySelector('.csx-msg');
      // 카드 안 설명줄은 오류(중복 연결)일 때만 — 미연결 안내는 아래 안내줄에 모아 적는다
      if (msg) msg.textContent = (st === 'error') ? (rep.message || '') : '';
    });

    renderNote(analysis, preview);
  }

  function renderNote(analysis, preview) {
    var note = document.getElementById('csx_note');
    if (!note) return;
    var parts = [];
    var cols = (analysis && analysis.columns) || [];
    var eff = (preview && preview.mapping) || {};
    var mergeCols = [], skipCols = [];
    cols.forEach(function (c) {
      var t = eff[String(c.index)];
      if (t === MERGE) mergeCols.push(c.header_raw || (c.letter + '열'));
      else if (t === SKIP) skipCols.push(c.header_raw || (c.letter + '열'));
    });
    if (analysis && analysis.has_header === false) {
      parts.push('제목줄이 없는 엑셀이라 <b>' + (analysis.data_start_row || 1) + '행부터 고객 데이터로</b> 읽었습니다.');
    }
    if (preview && typeof preview.phone_rows_in_sheet === 'number' && !preview.dropped_phone_rows) {
      parts.push('<span class="csx-ok">✓ 휴대전화번호가 있는 엑셀 행 ' + preview.phone_rows_in_sheet + '개를 모두 읽었습니다.</span>');
    }
    if (mergeCols.length) {
      parts.push('연결하지 않은 열 ' + mergeCols.length + '개(' + esc(mergeCols.slice(0, 6).join(', '))
        + (mergeCols.length > 6 ? ' 외' : '') + ')는 비고에 <b>[열이름: 값]</b>으로 합쳐 저장됩니다.');
    }
    if (skipCols.length) {
      parts.push('저장하지 않는 열: ' + esc(skipCols.slice(0, 6).join(', ')) + (skipCols.length > 6 ? ' 외' : ''));
    }
    if (preview && preview.group_new && preview.group_new.length) {
      parts.push('<span class="csx-newgroup">새 그룹 ' + preview.group_new.length + '개가 만들어집니다: '
        + esc(preview.group_new.slice(0, 8).join(', ')) + (preview.group_new.length > 8 ? ' 외' : '') + '</span>');
    }
    var warns = (preview && preview.warnings) || [];
    if (warns.length) {
      parts.push('<span class="csx-warn">⚠ ' + esc(warns.join(' ')) + '</span>');
    }
    note.innerHTML = parts.join('<br>');
  }

  /* ── 미리보기 표 — 자료가 있는 열만 보여 준다 (고객 유형·통신사·특이사항 포함) ── */
  function previewFields(preview) {
    var base = [['name', 92], ['phone', 122], ['carrier', 96], ['customer_type', 116],
                ['tel', 106], ['interest_types', 150], ['trade_types', 100], ['memo', 205]];
    var extra = [];
    if (preview.has_created_at) extra.push(['created_at', 100]);
    if (preview.has_group) extra.push(['group', 90]);
    if (preview.has_region) extra.push(['region', 160]);
    return { lead: extra, base: base };
  }

  function previewColumns(preview) {
    var f = previewFields(preview);
    var cols = f.lead.slice();
    var m = preview.mapping || {};
    var present = {};
    Object.keys(m).forEach(function (k) {
      var v = m[k];
      if (v && String(v).indexOf('__') !== 0) present[v] = true;
    });
    var filtered = Object.keys(present).length
      ? f.base.filter(function (c) { return present[c[0]]; })
      : f.base.slice();
    if (!filtered.some(function (c) { return c[0] === 'name'; })) filtered.unshift(f.base[0]);
    if (!filtered.some(function (c) { return c[0] === 'phone'; })) filtered.splice(1, 0, f.base[1]);
    if (preview.has_customer_type && !filtered.some(function (c) { return c[0] === 'customer_type'; })) {
      filtered.push(f.base[3]);
    }
    return cols.concat(filtered);
  }

  function previewHeadHtml(preview) {
    var head = '<th style="width:52px;">엑셀행</th>';
    previewColumns(preview).forEach(function (c) {
      var label = { name: '이름', phone: '휴대전화번호', carrier: '통신사', customer_type: '고객 유형',
                    tel: '비상연락처', interest_types: '관심유형', trade_types: '계약형태',
                    memo: '특이사항·현재 상태', created_at: '등록일', group: '그룹', region: '관심지역' }[c[0]] || c[0];
      head += '<th>' + label + '</th>';
    });
    return head + '<th>비고(사유)</th>';
  }

  function fieldInput(key, val, status, width) {
    var style = 'width:' + (width || 100) + 'px;';
    var cls = 'bulk-field-input';
    if (status === 'corrected') { style += 'color:#146c3c; font-weight:700; background:#e7f4ec;'; }
    else if (status === 'invalid') { style += 'color:#b3382c; font-weight:700; background:#fdecea;'; cls += ' bulk-invalid-field'; }
    return '<td><input type="text" class="' + cls + '" data-field="' + key + '" style="' + style
      + '" value="' + esc(val) + '"></td>';
  }

  function renderRows(preview) {
    var body = document.getElementById('bulk_preview_body');
    var table = body.closest('table');
    var trHead = table && table.querySelector('thead tr');
    if (trHead) trHead.innerHTML = previewHeadHtml(preview);
    var cols = previewColumns(preview);
    body.innerHTML = (preview.rows || []).map(function (row) {
      var f = row.fields || {};
      var tds = '';
      cols.forEach(function (c) {
        var key = c[0], width = c[1] || 100;
        if (key === 'created_at') {
          tds += fieldInput('created_at', (row.created_at && row.created_at.value) || '', (row.created_at && row.created_at.status) || 'normal', width);
        } else if (key === 'group') {
          tds += fieldInput('group', (row.group && row.group.value) || '', 'normal', width);
        } else if (key === 'region') {
          tds += fieldInput('region', (row.region && row.region.value) || '', 'normal', width);
        } else {
          var x = f[key] || { value: '', status: 'normal' };
          tds += fieldInput(key, x.value, x.status, width);
        }
      });
      var note = row.reason || '';
      if (row.existing_name) note = '이미 등록된 번호 (기존 고객: ' + row.existing_name + ')' + (note ? ' · ' + note : '');
      if (row.duplicate_in_file) note = '같은 파일 안 중복 (먼저 나온 행: ' + row.duplicate_in_file + ')' + (note ? ' · ' + note : '');
      var tags = '';
      if (row.existing_name) tags += '<span class="bulk-tag bulk-tag-dup">이미 등록</span>';
      if (row.duplicate_in_file) tags += '<span class="bulk-tag bulk-tag-dup">파일 내 중복</span>';
      if (row.status === 'invalid') tags += '<span class="bulk-tag bulk-tag-err">오류</span>';
      else if (row.status === 'corrected') tags += '<span class="bulk-tag bulk-tag-fix">자동보정</span>';
      var rcls = (row.existing_name || row.duplicate_in_file) ? 'bulk-row-dup' : (row.status === 'invalid' ? 'bulk-row-invalid' : '');
      return '<tr data-row="' + esc(row.row) + '" data-agree="' + (row.agree_alimtalk ? '1' : '0') + '"' + (rcls ? ' class="' + rcls + '"' : '') + '>'
        + '<td>' + esc(row.row) + '</td>' + tds
        + '<td style="white-space:normal;">' + tags + '<span style="color:#b3382c;">' + esc(note) + '</span></td></tr>';
    }).join('');
  }

  function summaryHtml(preview) {
    var out = '전체 <b>' + preview.total + '</b>건 · '
      + '정상 <b style="color:#146c3c;">' + preview.normal + '</b>건 · '
      + '자동보정 <b style="color:#146c3c;">' + preview.corrected + '</b>건 · '
      + '오류 <b style="color:#b3382c;">' + preview.invalid + '</b>건';
    if (preview.duplicate) out += ' · 이미 등록된 번호 <b style="color:#9a5709;">' + preview.duplicate + '</b>건';
    if (preview.duplicate_in_file) out += ' · 파일 안 중복 <b style="color:#9a5709;">' + preview.duplicate_in_file + '</b>건';
    return out;
  }

  function fillGroupSelect(keep) {
    var sel = document.getElementById('bulk_preview_group');
    if (!sel) return;
    sel.innerHTML = '<option value="">미분류</option>' +
      (D.GROUP_NAMES || []).map(function (g, i) { return '<option value="' + (i + 1) + '">' + esc(g) + '</option>'; }).join('') +
      '<option value="__manage__">⚙️ 그룹관리</option>';
    sel.value = keep || '';
    if (sel.value !== (keep || '')) sel.value = '';
  }

  function showPreview(preview, keepScroll) {
    _preview = preview;
    _baseSummary = summaryHtml(preview);
    document.getElementById('bulk_preview_summary').innerHTML = _baseSummary;
    renderRows(preview);

    // 그룹 열이 있으면 '엑셀 그룹 열이 우선'이라고 알려 준다
    var lab = document.querySelector('#bulk_preview_modal label[for="bulk_preview_group"]');
    if (lab) {
      lab.textContent = preview.has_group
        ? '저장할 그룹선택 (엑셀 그룹 열 값이 있는 행은 그 그룹으로)'
        : '저장할 그룹선택';
    }
    var selNow = document.getElementById('bulk_preview_group');
    var keep = selNow && selNow.value && selNow.value !== '__manage__' ? selNow.value : '';
    fillGroupSelect(keep);

    var modal = modalEl();
    modal.style.display = '';
    modal.classList.add('show');
    var rp = document.getElementById('reopen_panel');
    if (rp) rp.style.display = 'none';
    if (!keepScroll) {
      var body = modal.querySelector('.modal-body');
      if (body) body.scrollTop = 0;
      var wrap = document.getElementById('bulk_preview_table_wrap');
      if (wrap) wrap.scrollTop = 0;
    }
  }

  /* ── 연결이 바뀌면 브라우저 안에서 바로 다시 계산 ───────────────── */
  function scheduleReload() {
    clearTimeout(_timer);
    _timer = setTimeout(reloadPreview, 120);
  }
  function reloadPreview() {
    if (!_sample || !_analysis) return;
    var preview = E.buildPreview(_sample, _mapping, _analysis);
    renderPanel(_analysis, preview);
    showPreview(preview, true);
  }

  /* ── 샘플 불러오기 / 파일 읽기 ─────────────────────────────────── */
  function makeSample(src) {
    return {
      key: src.key || '', label: src.label || '', rows: src.rows || [], sheetName: src.sheetName || '',
      groupNames: D.GROUP_NAMES, existing: D.EXISTING
    };
  }

  function setActiveSampleButton(key) {
    document.querySelectorAll('.demo-sample-btn').forEach(function (b) {
      var on = b.getAttribute('data-sample') === key;
      b.classList.toggle('is-active', on);
      b.setAttribute('aria-selected', on ? 'true' : 'false');
    });
  }

  function loadSampleData(sample, keepMapping) {
    _sample = sample;
    _analysis = E.analyze(_sample);
    if (!keepMapping) _mapping = null;
    _preview = E.buildPreview(_sample, _mapping, _analysis);
    var panel = ensurePanel();
    if (panel) panel.style.display = '';
    renderPanel(_analysis, _preview);
    showPreview(_preview, false);
  }

  function loadSample(key) {
    var s = D.SAMPLES[key];
    if (!s) return;
    setActiveSampleButton(key);
    loadSampleData(makeSample({ key: key, label: s.label, rows: s.rows, sheetName: s.sheetName }));
  }

  /* ── 내 엑셀(.xlsx) — SheetJS 를 필요할 때만 불러와 브라우저 안에서만 읽는다 ── */
  var _sheetJsPromise = null;
  function ensureSheetJs() {
    if (window.XLSX) return Promise.resolve();
    if (_sheetJsPromise) return _sheetJsPromise;
    _sheetJsPromise = new Promise(function (resolve, reject) {
      var sc = document.createElement('script');
      sc.src = 'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js';
      sc.onload = function () { resolve(); };
      sc.onerror = function () { _sheetJsPromise = null; reject(new Error('엑셀 읽기 도구(SheetJS)를 불러오지 못했습니다 — 인터넷 연결을 확인해 주세요.')); };
      document.head.appendChild(sc);
    });
    return _sheetJsPromise;
  }

  function readWorkbook(file) {
    return file.arrayBuffer().then(function (buf) {
      var wb = window.XLSX.read(buf, { type: 'array', cellDates: true });
      var sheetName = wb.SheetNames[0];
      var ws = wb.Sheets[sheetName];
      var aoa = window.XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '', blankrows: true, dateNF: 'yyyy-mm-dd' });
      var rows = aoa.map(function (r) {
        return r.map(function (v) { return v == null ? '' : String(v).replace(/\u00a0/g, ' ').trim(); });
      });
      var w = 0;
      rows.forEach(function (r) { if (r.length > w) w = r.length; });
      rows = rows.map(function (r) { while (r.length < w) r.push(''); return r; });
      while (rows.length && rows[rows.length - 1].every(function (v) { return v === ''; })) rows.pop();
      return { sheetName: sheetName, rows: rows };
    });
  }

  var fileInput = document.getElementById('demo_file');
  if (fileInput) {
    fileInput.addEventListener('change', function (ev) {
      var file = ev.target.files && ev.target.files[0];
      if (!file) return;
      if (!/\.xlsx$/i.test(file.name)) {
        toast('.xlsx 엑셀 파일만 열 수 있습니다. (.xls, CSV 는 지원하지 않습니다)');
        ev.target.value = '';
        return;
      }
      toast('엑셀을 읽는 중입니다…');
      ensureSheetJs()
        .then(function () { return readWorkbook(file); })
        .then(function (res) {
          if (!res.rows.length) { toast('엑셀에 읽을 내용이 없습니다.'); return; }
          if (res.rows.length > 1500) { res.rows = res.rows.slice(0, 1500); toast('테스트 시안에서는 앞 1,500행까지만 읽습니다.'); }
          setActiveSampleButton('__none__');
          loadSampleData(makeSample({ key: 'upload', label: file.name, rows: res.rows, sheetName: res.sheetName }));
          toast('내 엑셀 「' + file.name + '」 을 브라우저에서만 읽었습니다 (서버로 보내지 않음)');
        })
        .catch(function (err) {
          toast('엑셀을 읽지 못했습니다: ' + (err && err.message ? err.message : err));
        })
        .then(function () { ev.target.value = ''; });
    });
  }

  document.querySelectorAll('.demo-sample-btn').forEach(function (btn) {
    btn.addEventListener('click', function () { loadSample(btn.getAttribute('data-sample')); });
  });

  /* ── 화면 아래 버튼들(마크업의 onclick) ─────────────────────── */
  window.cancelBulkPreview = function () {
    modalEl().classList.remove('show');
    var rp = document.getElementById('reopen_panel');
    if (rp) rp.style.display = 'flex';
  };
  window.__demoReopen = function () {
    if (!_preview) return;
    showPreview(_preview, true);
  };
  window.confirmBulkUpload = function () {
    toast('테스트 시안 페이지입니다 — 실제 고객 등록은 되지 않습니다.');
  };
  window.clearInvalidBulkValues = function () {
    var targets = document.querySelectorAll('#bulk_preview_body .bulk-invalid-field');
    if (!targets.length) { toast('삭제할 불량값이 없습니다.'); return; }
    if (!window.confirm('진빨강으로 표시된 불량값 ' + targets.length + '건을 전부 지웁니다.\n계속할까요?')) return;
    targets.forEach(function (el) {
      el.value = '';
      el.classList.remove('bulk-invalid-field');
      el.style.color = ''; el.style.fontWeight = ''; el.style.background = '';
    });
    toast('불량값 ' + targets.length + '건을 삭제했습니다.');
  };
  window.onBulkPreviewGroupChange = function (sel) {
    if (sel.value !== '__manage__') { sel.dataset.prev = sel.value; return; }
    sel.value = sel.dataset.prev || '';
    toast('테스트 시안에서는 그룹 관리가 열리지 않습니다.');
  };

  modalEl().addEventListener('click', function (e) { if (e.target === this) window.cancelBulkPreview(); });
  document.addEventListener('keydown', function (e) {
    if (e.key === 'Escape' && modalEl().classList.contains('show')) window.cancelBulkPreview();
  });

  // 첫 화면 — 샘플 1(머리글 있는 임의 엑셀)을 바로 열어 둔다
  loadSample('pc');
})();
