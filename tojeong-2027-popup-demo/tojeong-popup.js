/* 2027 정미년 토정비결 — 레터 팝업 (TOJEONG_POPUP_20261231)
   · 레터 홈(/), 중개사 레터(/r/{code}), 고객 레터(/l/{token})에서만 불러옵니다 (_base.html).
   · 처음엔 부드러운 새해 팝업 카드 하나 — 누르면 /tojeong-2027/ 이 모달(iframe)로 열립니다.
   · [× 닫기] / 닫기 — 오늘 하루 안 보지 않음(레터는 그대로).  DB·외부요청 없음.
   · 팝업을 닫은 뒤에 다시 여는 자리 두 가지 — data-entry="float"(우측 하단 작은 버튼) 또는
     data-entry="banner"(header.top 바로 아래 얇은 1줄 띠) · "both" · "none".
   · '오늘 하루 안 보기' 는 localStorage 에 오늘 자정까지 저장합니다(팝업만 숨김 — 다시 여는 버튼은 남음). */
(function () {
  'use strict';
  var script = document.currentScript;
  var baseUrl = (script && script.getAttribute('data-tojeong')) || '/tojeong-2027/';
  var entry = ((script && script.getAttribute('data-entry')) || 'float').toLowerCase(); // float | banner | both | none
  var STORE_KEY = 'jgt_tojeong_2027_hide_until';
  var BANNER_KEY = 'jgt_tojeong_2027_banner_off';
  var VER = '20261231';
  var shown = false;

  function hiddenToday() {
    try { var v = parseInt(localStorage.getItem(STORE_KEY) || '0', 10); return !!v && Date.now() < v; }
    catch (e) { return false; }
  }
  function hideToday() {
    try { var d = new Date(); d.setHours(24, 0, 0, 0); localStorage.setItem(STORE_KEY, String(d.getTime())); }
    catch (e) {}
  }
  function bannerOffToday() {
    try { var v = parseInt(localStorage.getItem(BANNER_KEY) || '0', 10); return !!v && Date.now() < v; }
    catch (e) { return false; }
  }
  function hideBannerToday() {
    try { var d = new Date(); d.setHours(24, 0, 0, 0); localStorage.setItem(BANNER_KEY, String(d.getTime())); }
    catch (e) {}
  }

  var ILL =
    '<svg class="tj-pop-art" viewBox="0 0 378 150" role="img" aria-label="2027 정미년, 붉은 양의 해 일출" preserveAspectRatio="xMidYMid slice">' +
      '<circle cx="284" cy="62" r="46" fill="#FFE7D6"/>' +
      '<circle cx="284" cy="62" r="30" fill="#FFD3B8"/>' +
      '<g stroke="#F97352" stroke-width="2.4" stroke-linecap="round" opacity=".8">' +
        '<line x1="262.9" y1="16.7" x2="259.5" y2="9.4"/>' +
        '<line x1="305.1" y1="16.7" x2="308.5" y2="9.4"/>' +
        '<line x1="331" y1="44.9" x2="338.5" y2="42.2"/>' +
        '<line x1="329.3" y1="83.1" x2="336.6" y2="86.5"/>' +
        '<line x1="301.1" y1="109" x2="303.8" y2="116.5"/>' +
      '</g>' +
      '<g fill="none" stroke="#E6A13C" stroke-width="2.2" stroke-linecap="round" opacity=".9">' +
        '<path d="M46 46 q8 -6 16 0 q8 -6 16 0"/>' +
        '<path d="M66 31 q6 -4 12 0 q6 -4 12 0"/>' +
      '</g>' +
      '<path d="M0 122 Q92 100 190 118 T378 110 V150 H0 Z" fill="#FFEFE2"/>' +
      '<path d="M0 136 Q110 122 226 134 T378 130 V150 H0 Z" fill="#FFE3D2"/>' +
      '<circle cx="60" cy="100" r="2.2" fill="#F97352" opacity=".5"/>' +
      '<circle cx="342" cy="108" r="2" fill="#E6A13C" opacity=".7"/>' +
      '<g transform="translate(34,-96) scale(0.84)">' +
        '<path d="M118 242 c-24 0 -40 -14 -40 -32 c0 -15 13 -28 31 -30 c5 -19 25 -32 47 -32 c20 0 38 11 45 28 c19 2 34 15 34 32 c0 19 -16 34 -38 34 z" fill="#FFFFFF" stroke="#1F242D" stroke-width="4" stroke-linejoin="round"/>' +
        '<path d="M130 210 q10 -10 20 0 M168 200 q10 -10 20 0 M150 224 q9 -9 18 0" fill="none" stroke="#F3D3BF" stroke-width="4" stroke-linecap="round"/>' +
        '<path d="M136 242 v26 M158 242 v26 M186 242 v26 M208 242 v26" stroke="#1F242D" stroke-width="5" stroke-linecap="round"/>' +
        '<ellipse cx="102" cy="196" rx="24" ry="22" fill="#1F242D"/>' +
        '<ellipse cx="79" cy="186" rx="11" ry="6.5" transform="rotate(-28 79 186)" fill="#F97352"/>' +
        '<ellipse cx="125" cy="186" rx="11" ry="6.5" transform="rotate(28 125 186)" fill="#F97352"/>' +
        '<circle cx="94" cy="194" r="3.6" fill="#fff"/>' +
        '<circle cx="110" cy="194" r="3.6" fill="#fff"/>' +
        '<path d="M98 206 q4 4 8 0" fill="none" stroke="#F97352" stroke-width="3" stroke-linecap="round"/>' +
      '</g>' +
    '</svg>';

  function hasBroker() {
    if (document.body.classList.contains('customer-letter')) return true;   // 중개사 레터(/r/{code}) · 고객 레터(/l/{token})
    if (document.querySelector('#request-card, #demo-broker-contact')) return true;
    return (location.pathname || '').indexOf('/l/') === 0;
  }

  function goBrokerContact() {
    var t = document.querySelector('#request-card') || document.querySelector('#demo-broker-contact') ||
            document.querySelector('.letter-cta') || document.querySelector('.sender-card');
    if (!t) return;
    var y = t.getBoundingClientRect().top + (window.pageYOffset || 0) - 72;
    try { window.scrollTo({ top: Math.max(0, y), behavior: 'smooth' }); } catch (e) { window.scrollTo(0, Math.max(0, y)); }
    t.classList.add('tj-flash');
    setTimeout(function () { t.classList.remove('tj-flash'); }, 1900);
  }

  /* ── 다시 여는 자리 (플로팅 버튼 · 상단 띠 배너) ───────────── */
  var entryEl = null;

  function syncEntries() {
    if (!entryEl) return;
    var busy = !!document.getElementById('tj-pop') || !!document.getElementById('tj-modal');
    entryEl.classList.toggle('tj-show', !busy);
  }

  function buildEntries() {
    if (entry === 'none' || entryEl) return;
    if (entry === 'float' || entry === 'both') {
      var fl = document.createElement('button');
      fl.type = 'button';
      fl.className = 'tj-float';
      fl.setAttribute('aria-label', '2027 신년운세 토정비결 보기');
      fl.innerHTML = '<span class="tj-float-mark" aria-hidden="true">未</span><span>2027 신년운세</span>';
      fl.addEventListener('click', openModal);
      document.body.appendChild(fl);
      entryEl = fl;
    }
    if (entry === 'banner' || entry === 'both') {
      if (!bannerOffToday()) {
        var top = document.querySelector('header.top');
        var bn = document.createElement('div');
        bn.className = 'tj-banner';
        bn.id = 'tj-banner';
        bn.setAttribute('role', 'region');
        bn.setAttribute('aria-label', '2027 정미년 토정비결');
        bn.innerHTML =
          '<button type="button" class="tj-banner-go"><span class="tj-banner-mark" aria-hidden="true">未</span>' +
          '<span class="tj-banner-txt">2027 정미년 토정비결 <b>무료로 보기</b></span><span class="tj-banner-arw" aria-hidden="true">→</span></button>' +
          '<button type="button" class="tj-banner-x" aria-label="배너 닫기">×</button>';
        if (top && top.parentNode) top.insertAdjacentElement('afterend', bn);
        else document.body.insertBefore(bn, document.body.firstChild);
        bn.querySelector('.tj-banner-go').addEventListener('click', openModal);
        bn.querySelector('.tj-banner-x').addEventListener('click', function () {
          hideBannerToday();
          bn.parentNode && bn.parentNode.removeChild(bn);
        });
        entryEl = bn;
      }
    }
  }

  function fitFloat() {
    if (!entryEl || !entryEl.classList.contains('tj-float')) return;
    var bottom = 18;
    try {
      var st = document.querySelector('.sticky-cta');
      if (st && !st.classList.contains('hide') && document.defaultView.getComputedStyle(st).display !== 'none' && st.offsetHeight > 0) bottom = st.offsetHeight + 12;
    } catch (e) {}
    entryEl.style.bottom = bottom + 'px';
  }

  function removePopup() {
    var p = document.getElementById('tj-pop');
    if (!p) return;
    p.classList.remove('tj-on');
    setTimeout(function () { if (p.parentNode) p.parentNode.removeChild(p); syncEntries(); }, 240);
  }

  function openModal() {
    if (document.getElementById('tj-modal')) return;
    removePopup();
    var src = baseUrl + (baseUrl.indexOf('?') >= 0 ? '&' : '?') + 'v=' + VER;
    var broker = hasBroker();
    var wrap = document.createElement('div');
    wrap.className = 'tj-modal';
    wrap.id = 'tj-modal';
    wrap.setAttribute('role', 'dialog');
    wrap.setAttribute('aria-modal', 'true');
    wrap.setAttribute('aria-label', '2027 정미년 토정비결');
    wrap.innerHTML =
      '<div class="tj-modal-box">' +
        '<div class="tj-modal-bar">' +
          '<div class="tj-modal-name"><span class="tj-modal-mark" aria-hidden="true">未</span>2027 정미년 토정비결</div>' +
          '<button type="button" class="tj-modal-x" aria-label="닫기"><i aria-hidden="true">✕</i>닫기</button>' +
        '</div>' +
        '<iframe class="tj-modal-frame" title="2027 정미년 토정비결" src="' + src + '" allow="clipboard-write"></iframe>' +
        (broker ? '<div class="tj-modal-foot"><span>궁금한 점은 담당 중개사에게 편하게 물어보세요.</span>' +
          '<button type="button" class="tj-modal-contact">담당 중개사 문의하기 →</button></div>' : '') +
      '</div>';
    document.body.appendChild(wrap);
    syncEntries();
    var prevHtmlOverflow = document.documentElement.style.overflow;
    var prevBodyOverflow = document.body.style.overflow;
    document.documentElement.style.overflow = 'hidden';
    document.body.style.overflow = 'hidden';
    var xBtn = wrap.querySelector('.tj-modal-x');
    var frame = wrap.querySelector('.tj-modal-frame');
    var contact = wrap.querySelector('.tj-modal-contact');

    function onKey(e) { if (e.key === 'Escape') { e.preventDefault(); close(); } }
    function close() {
      document.removeEventListener('keydown', onKey);
      wrap.classList.remove('tj-on');
      document.documentElement.style.overflow = prevHtmlOverflow;
      document.body.style.overflow = prevBodyOverflow;
      setTimeout(function () { if (wrap.parentNode) wrap.parentNode.removeChild(wrap); syncEntries(); }, 190);
    }
    function contactAndClose() { close(); setTimeout(goBrokerContact, 60); }

    xBtn.addEventListener('click', close);
    wrap.addEventListener('click', function (e) { if (e.target === wrap) close(); });
    document.addEventListener('keydown', onKey);
    if (contact) contact.addEventListener('click', contactAndClose);

    // 같은 출처 iframe — 모달 안에서는 안쪽 상단바를 숨기고(모달 바와 겹침), [담당 중개사 문의하기]를 레터로 연결
    frame.addEventListener('load', function () {
      try {
        var doc = frame.contentDocument;
        if (!doc) return;
        var st = doc.createElement('style');
        st.textContent = '.topbar{display:none!important}.jump{top:0!important}';
        doc.head && doc.head.appendChild(st);
        doc.addEventListener('click', function (e) {
          var t = e.target;
          while (t && t !== doc) {
            if (t.id === 'btn-contact') { contactAndClose(); return; }
            t = t.parentNode;
          }
        });
      } catch (err) { /* 다른 출처면 그냥 둡니다 */ }
    });

    requestAnimationFrame(function () { requestAnimationFrame(function () { wrap.classList.add('tj-on'); }); });
    try { xBtn.focus({ preventScroll: true }); } catch (e) {}
  }

  function showPopup() {
    if (shown || document.getElementById('tj-pop') || document.getElementById('tj-modal')) return;
    if (hiddenToday()) { syncEntries(); return; }
    shown = true;
    var el = document.createElement('div');
    el.className = 'tj-pop-back';
    el.id = 'tj-pop';
    el.setAttribute('role', 'dialog');
    el.setAttribute('aria-modal', 'false');
    el.setAttribute('aria-labelledby', 'tj-pop-title');
    el.innerHTML =
      '<div class="tj-pop-card">' +
        '<button type="button" class="tj-pop-x" aria-label="닫기">×</button>' +
        ILL +
        '<div class="tj-pop-body">' +
          '<p class="tj-pop-eyebrow">2027 정미년(丁未年) · 붉은 양의 해</p>' +
          '<h2 class="tj-pop-title" id="tj-pop-title"><small>내 고객님을 위한</small><strong>2027 신년 운세 토정비결</strong></h2>' +
          '<p class="tj-pop-sub">생년월일만 넣으면 144괘로 풀어 보는 한 해 운세 · 무료</p>' +
          '<button type="button" class="tj-pop-cta">2027 토정비결 보기 <span class="tj-arw" aria-hidden="true">→</span></button>' +
        '</div>' +
        '<div class="tj-pop-foot">' +
          '<button type="button" class="tj-pop-later">오늘 하루 안 보기</button>' +
          '<button type="button" class="tj-pop-close">닫기</button>' +
        '</div>' +
      '</div>';
    document.body.appendChild(el);
    syncEntries();

    function closePopup(remember) {
      if (remember) hideToday();
      document.removeEventListener('keydown', onKey);
      removePopup();
    }
    function onKey(e) { if (e.key === 'Escape') { e.preventDefault(); closePopup(false); } }

    el.querySelector('.tj-pop-x').addEventListener('click', function () { closePopup(false); });
    el.querySelector('.tj-pop-close').addEventListener('click', function () { closePopup(false); });
    el.querySelector('.tj-pop-later').addEventListener('click', function () { closePopup(true); });
    el.addEventListener('click', function (e) { if (e.target === el) closePopup(false); });
    el.querySelector('.tj-pop-cta').addEventListener('click', openModal);
    document.addEventListener('keydown', onKey);
    requestAnimationFrame(function () { requestAnimationFrame(function () { el.classList.add('tj-on'); }); });
  }

  function schedule() {
    if (hiddenToday()) { syncEntries(); return; }
    var hp = document.getElementById('home-popup');   // 홈의 운영자 안내 팝업이 떠 있으면 그게 닫힌 뒤에
    if (hp) {
      var mo = new MutationObserver(function () {
        if (!document.getElementById('home-popup')) { mo.disconnect(); setTimeout(showPopup, 450); }
      });
      mo.observe(document.body, { childList: true });
      return;
    }
    showPopup();
  }

  function boot() {
    buildEntries();
    fitFloat();
    syncEntries();
    window.addEventListener('resize', fitFloat);
    try {
      var stc = document.querySelector('.sticky-cta');
      if (stc && window.MutationObserver) new MutationObserver(fitFloat).observe(stc, { attributes: true, attributeFilter: ['class'] });
    } catch (e) {}
    setTimeout(schedule, 650);
  }
  if (document.readyState === 'complete') boot();
  else window.addEventListener('load', boot, { once: true });
})();
