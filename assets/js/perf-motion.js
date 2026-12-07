/* =====================================================================
   perf-motion.js  (dimuat defer, setelah skrip halaman)
   1. Urutan masuk: Welcome -> animasi tambahan (monogram + kerai) -> Home
   2. Semua gambar tampil: lazy -> eager bertahap, cadangan CDN, tanpa "hilang"
   3. Animasi ringan: jeda saat tab/section tidak terlihat, mode hemat otomatis,
      kursor cincin hemat (rAF hanya saat bergerak), batas FPS kanvas
   ===================================================================== */
(function () {
  'use strict';
  var D = document, R = D.documentElement;
  var reduce = matchMedia('(prefers-reduced-motion: reduce)').matches;
  var fine = matchMedia('(hover:hover) and (pointer:fine)').matches;
  var nav = navigator, conn = nav.connection || {};
  var PM = window.PM = window.PM || {};

  /* ---------- Mode hemat: perangkat lemah / hemat data ---------- */
  var lite = !!(conn.saveData ||
    (nav.deviceMemory && nav.deviceMemory <= 2) ||
    (nav.hardwareConcurrency && nav.hardwareConcurrency <= 2));
  try {
    var pref = localStorage.getItem('pm-lite');
    if (pref === '1') lite = true; else if (pref === '0') lite = false;
  } catch (e) {}
  if (lite) R.classList.add('pm-lite');

  /* batas ~30 FPS untuk kanvas partikel hero */
  var last30 = 0;
  PM.tick30 = function (ts) {
    ts = ts || performance.now();
    if (ts - last30 < 30) return false;
    last30 = ts; return true;
  };

  /* Ukur kelancaran saat welcome; jika < 38 FPS aktifkan mode hemat otomatis */
  function probeFps() {
    if (reduce || R.classList.contains('pm-lite')) return;
    setTimeout(function () {
      if (D.hidden) return;
      var n = 0, t0 = 0;
      (function f(t) {
        if (!t0) t0 = t;
        n++;
        if (t - t0 < 600) return requestAnimationFrame(f);
        var fps = n / ((t - t0) / 1000);
        if (fps < 38 && !D.hidden) R.classList.add('pm-lite');
      })(performance.now());
    }, 900);
  }

  /* ---------- Jeda animasi: tab tersembunyi & section di luar layar ---------- */
  D.addEventListener('visibilitychange', function () {
    R.classList.toggle('pm-hidden', D.hidden);
  });
  function watchOffscreen() {
    if (!('IntersectionObserver' in window)) return;
    var io = new IntersectionObserver(function (es) {
      es.forEach(function (e) { e.target.classList.toggle('pm-off', !e.isIntersecting); });
    }, { rootMargin: '120px 0px' });
    D.querySelectorAll('main>section,footer').forEach(function (el) { io.observe(el); });
  }

  /* =====================================================================
     GAMBAR — semua visual harus tampil
     ===================================================================== */
  var origImgFail = window.imgFail;

  function altSrc(src, tries) {
    try {
      var u = new URL(src, location.href), h = u.hostname;
      if (/(^|\.)cdn\.jsdelivr\.net$/.test(h)) {
        u.hostname = tries === 0 ? 'fastly.jsdelivr.net' : 'gcore.jsdelivr.net'; return u.href;
      }
      if (h === 'i.ibb.co.com') { u.hostname = 'i.ibb.co'; return tries === 0 ? u.href : null; }
      if (h === 'i.ibb.co') { u.hostname = 'i.ibb.co.com'; return tries === 0 ? u.href : null; }
      if (/^i\.ibb\.co[^.]+\.com$/.test(h)) { u.hostname = 'i.ibb.co.com'; return u.href; }  // domain rusak
    } catch (e) {}
    return null;
  }
  function chip(el) {
    var c = D.createElement('span');
    c.className = 'pm-img-fallback';
    c.textContent = (el.alt || '?').trim().charAt(0) || '?';
    c.setAttribute('role', 'img');
    c.setAttribute('aria-label', el.alt || 'gambar');
    c.title = el.alt || '';
    el.replaceWith(c);
  }
  /* Menggantikan imgFail lama: coba host cadangan dulu, baru tampilkan pengganti */
  window.imgFail = PM.imgFail = function (el) {
    if (!el || el.tagName !== 'IMG') return;
    if (el.dataset && el.dataset.alt) {                       // perilaku lama: data-alt
      if (origImgFail) return origImgFail(el);
    }
    var tries = +(el.dataset.pmTry || 0), src = el.currentSrc || el.src;
    var next = tries < 2 ? altSrc(src, tries) : null;
    if (next && next !== src) {
      el.dataset.pmTry = String(tries + 1);
      setTimeout(function () { el.loading = 'eager'; el.src = next; }, 180 * (tries + 1));
      return;
    }
    el.classList.remove('pm-img-loading');
    if (/devicon|\.svg(\?|$)/i.test(src) && el.closest('span,li,div')) return chip(el);
    if (origImgFail) return origImgFail(el);
    el.classList.add('img-failed'); el.remove();
  };

  function prepImg(img) {
    if (img.dataset.pmSeen) return; img.dataset.pmSeen = '1';
    if (!img.hasAttribute('decoding')) img.decoding = 'async';
    // sudah gagal sebelum skrip ini jalan (dari cache)
    if (img.complete && img.naturalWidth === 0 && img.getAttribute('src') && img.getAttribute('src').indexOf('data:') !== 0) {
      return window.imgFail(img);
    }
    if (!img.complete) {
      img.classList.add('pm-img-loading');
      img.addEventListener('load', function () {
        img.classList.add('pm-img-ready'); img.classList.remove('pm-img-loading');
        setTimeout(function () { img.classList.remove('pm-img-ready'); }, 650);
      }, { once: true });
    }
  }
  var idle = window.requestIdleCallback
    ? function (f) { requestIdleCallback(f, { timeout: 500 }); }
    : function (f) { setTimeout(f, 120); };
  function eagerAll() {
    var list = [].slice.call(D.querySelectorAll('img[loading="lazy"]'));
    (function batch() {
      list.splice(0, 4).forEach(function (i) { i.loading = 'eager'; prepImg(i); });
      if (list.length) idle(batch);
    })();
  }
  function initImages() {
    // hero lebih dulu, tanpa lazy
    D.querySelectorAll('.hero img').forEach(function (i) { i.loading = 'eager'; i.decoding = 'async'; });
    D.querySelectorAll('img').forEach(prepImg);
    // gambar buatan JS (poster, modal) tanpa onerror inline
    D.addEventListener('error', function (e) {
      var t = e.target;
      if (t && t.tagName === 'IMG' && !t.hasAttribute('onerror') && !t.onerror) window.imgFail(t);
    }, true);
  }

  /* =====================================================================
     KURSOR CINCIN HEMAT — rAF hanya jalan saat kursor bergerak
     ===================================================================== */
  function initCursorRing() {
    // hanya di halaman yang memang punya kursor cincin (skrip v10-interactions)
    if (!fine || reduce || !D.getElementById('v10-interactions')) return;
    var ring = D.createElement('div');
    ring.className = 'cur-ring'; ring.setAttribute('aria-hidden', 'true');
    D.body.appendChild(ring);
    var x = 0, y = 0, tx = 0, ty = 0, raf = 0, first = true;
    function loop() {
      x += (tx - x) * .22; y += (ty - y) * .22;
      ring.style.transform = 'translate3d(' + x.toFixed(1) + 'px,' + y.toFixed(1) + 'px,0)';
      raf = (Math.abs(tx - x) > .3 || Math.abs(ty - y) > .3) ? requestAnimationFrame(loop) : 0;
    }
    addEventListener('pointermove', function (e) {
      if (e.pointerType && e.pointerType !== 'mouse') return;
      tx = e.clientX; ty = e.clientY;
      if (first) { x = tx; y = ty; first = false; }
      ring.classList.add('on');
      if (!raf && !D.hidden) raf = requestAnimationFrame(loop);
    }, { passive: true });
    D.addEventListener('pointerover', function (e) {
      ring.classList.toggle('big', !!(e.target.closest && e.target.closest('a,button,[role=button],.portrait-card,.focus-chips span')));
    }, { passive: true });
    D.addEventListener('pointerleave', function () { ring.classList.remove('on'); });
  }

  /* =====================================================================
     WELCOME  ->  ANIMASI TAMBAHAN  ->  HOME
     ===================================================================== */
  function finishInstant(intro) {
    if (intro && intro.parentNode) intro.remove();
    D.body.classList.remove('intro-active');
    R.classList.remove('intro-lock', 'pm-pre', 'pm-enter');
    dispatchEvent(new Event('scroll'));
    afterEntry();
  }
  function afterEntry() {
    if (PM._after) return; PM._after = true;
    var go = function () { eagerAll(); initCursorRing(); watchOffscreen(); };
    (window.requestIdleCallback ? requestIdleCallback(go, { timeout: 900 }) : setTimeout(go, 300));
  }

  PM.intro = function (intro, direct) {
    if (direct || !intro) { R.classList.remove('pm-pre'); if (intro) intro.remove(); afterEntry(); return; }
    var body = D.body;
    body.classList.add('intro-active'); R.classList.add('intro-lock');

    /* --- bangun isi welcome --- */
    var h1 = intro.querySelector('.intro-name');
    var text = h1 ? h1.textContent.trim() : 'Muhammad Fawwaz';
    if (!h1) { h1 = D.createElement('h1'); h1.className = 'intro-name'; }
    h1.textContent = ''; h1.setAttribute('aria-label', text);
    var idx = 0, words = text.split(/\s+/);
    words.forEach(function (w, wi) {
      var ws = D.createElement('span'); ws.className = 'pm-w'; ws.setAttribute('aria-hidden', 'true');
      Array.prototype.forEach.call(w, function (ch) {
        var s = D.createElement('span'); s.className = 'pm-ch';
        s.style.setProperty('--i', idx++); s.textContent = ch; ws.appendChild(s);
      });
      h1.appendChild(ws);
      if (wi < words.length - 1) h1.appendChild(D.createTextNode(' '));
    });

    var panels = D.createElement('div'); panels.className = 'pm-panels'; panels.setAttribute('aria-hidden', 'true');
    for (var i = 0; i < 5; i++) { var p = D.createElement('i'); p.className = 'pm-panel'; p.style.setProperty('--i', i); panels.appendChild(p); }
    var center = D.createElement('div'); center.className = 'pm-center';
    var bar = D.createElement('div'); bar.className = 'pm-bar'; bar.setAttribute('aria-hidden', 'true');
    bar.innerHTML = '<i></i>';
    center.appendChild(h1); center.appendChild(bar);
    var mark = D.createElement('div'); mark.className = 'pm-mark'; mark.setAttribute('aria-hidden', 'true');
    mark.innerHTML = '<svg viewBox="0 0 120 120"><circle cx="60" cy="60" r="54"/></svg><b>M<span>.</span></b>';
    var skip = D.createElement('button'); skip.type = 'button'; skip.className = 'pm-skip';
    skip.textContent = 'Lewati'; skip.setAttribute('aria-label', 'Lewati animasi pembuka');
    intro.textContent = '';
    intro.appendChild(panels); intro.appendChild(center); intro.appendChild(mark); intro.appendChild(skip);
    R.classList.add('pm-ready');

    function setBar(v) { intro.style.setProperty('--p', Math.max(.08, Math.min(1, v)).toFixed(2)); }
    setBar(.2);

    /* --- mode reduce-motion: tampil singkat lalu pudar --- */
    if (reduce) {
      intro.classList.add('pm-in');
      setTimeout(function () {
        intro.classList.add('pm-fade');
        setTimeout(function () { finishInstant(intro); }, 260);
      }, 900);
      return;
    }

    requestAnimationFrame(function () { requestAnimationFrame(function () { intro.classList.add('pm-in'); }); });
    probeFps();

    /* --- siapkan sumber daya (font + gambar hero) sambil welcome tampil --- */
    var heroImgs = [].slice.call(D.querySelectorAll('.hero img'));
    var total = 1 + heroImgs.length, done = 0;
    function tick() { done++; setBar(.2 + .7 * done / total); }
    var fontsP = (D.fonts && D.fonts.ready ? D.fonts.ready : Promise.resolve()).then(tick, tick);
    var imgsP = heroImgs.map(function (im) {
      im.loading = 'eager';
      var p = im.decode ? im.decode() : Promise.resolve();
      return p.then(tick, tick);
    });
    var ready = Promise.all([fontsP].concat(imgsP));
    var minWait = new Promise(function (r) { setTimeout(r, 1900); });
    var maxWait = new Promise(function (r) { setTimeout(r, 4200); });

    var started = false, timers = [];
    function later(fn, ms) { timers.push(setTimeout(fn, ms)); }
    function sequence(fast) {
      if (started) return; started = true;
      setBar(1);
      var tOut = 0, tMark = fast ? 0 : 560, tOpen = fast ? 120 : 560 + 950;
      intro.classList.add('pm-out');
      later(function () { intro.classList.add('pm-mark-on'); }, tMark);
      later(function () { openHome(fast); }, tOpen);
    }
    function openHome(fast) {
      // 1) kerai terbuka  2) Home tersusun bertahap  3) bersih-bersih
      intro.classList.add('pm-open');
      body.classList.remove('intro-active');                // animasi hero boleh jalan lagi
      R.style.setProperty('--pm-base', fast ? '60ms' : '340ms');
      requestAnimationFrame(function () { requestAnimationFrame(function () { R.classList.add('pm-enter'); }); });
      later(function () {                                    // kerai selesai
        intro.remove(); R.classList.remove('intro-lock');
        dispatchEvent(new Event('scroll'));
        afterEntry();
      }, fast ? 900 : 1450);
      later(function () {                                    // entrance Home selesai
        R.classList.remove('pm-pre', 'pm-enter'); R.style.removeProperty('--pm-base');
      }, fast ? 2200 : 2700);
    }

    Promise.all([minWait, Promise.race([ready, maxWait])]).then(function () { sequence(false); });

    /* lewati: tombol, Escape, atau ketuk layar welcome */
    skip.addEventListener('click', function (e) { e.stopPropagation(); sequence(true); });
    addEventListener('keydown', function (e) { if (e.key === 'Escape') sequence(true); });
    var t0 = performance.now();
    intro.addEventListener('click', function () { if (performance.now() - t0 > 800) sequence(true); });
  };

  /* ---------- init umum ---------- */
  function init() {
    initImages();
    if (!D.getElementById('introScreen')) afterEntry();      // tidak ada welcome (mis. dipanggil langsung)
    // cadangan: bila PM.intro tidak pernah dipanggil, jangan biarkan Home tersembunyi
    setTimeout(function () {
      if (!PM._called && R.classList.contains('pm-pre')) finishInstant(D.getElementById('introScreen'));
    }, 1200);
  }
  var _intro = PM.intro;
  PM.intro = function () { PM._called = true; return _intro.apply(this, arguments); };

  if (D.readyState === 'loading') D.addEventListener('DOMContentLoaded', init); else init();
})();
