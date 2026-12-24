/* ykt-grading GitHub Pages · interactions */
(function () {
  'use strict';

  var reduceMotion = window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;

  // ---------- nav shadow ----------
  var nav = document.getElementById('nav');
  function onScroll() {
    if (!nav) return;
    nav.classList.toggle('scrolled', window.scrollY > 8);
  }
  window.addEventListener('scroll', onScroll, { passive: true });
  onScroll();

  // ---------- mobile nav ----------
  var toggle = document.getElementById('navToggle');
  var links = document.getElementById('navLinks');
  if (toggle && links) {
    toggle.addEventListener('click', function () {
      var open = links.classList.toggle('open');
      toggle.setAttribute('aria-expanded', open ? 'true' : 'false');
    });
    links.addEventListener('click', function (e) {
      if (e.target.tagName === 'A') {
        links.classList.remove('open');
        toggle.setAttribute('aria-expanded', 'false');
      }
    });
  }

  // ---------- reveal on scroll ----------
  var revealEls = Array.prototype.slice.call(document.querySelectorAll('.reveal'));
  if ('IntersectionObserver' in window && !reduceMotion) {
    var revealObs = new IntersectionObserver(function (entries) {
      entries.forEach(function (en) {
        if (en.isIntersecting) {
          en.target.classList.add('in');
          revealObs.unobserve(en.target);
        }
      });
    }, { threshold: 0.12, rootMargin: '0px 0px -40px 0px' });
    revealEls.forEach(function (el) { revealObs.observe(el); });
  } else {
    revealEls.forEach(function (el) { el.classList.add('in'); });
  }

  // ---------- number count-up ----------
  function animateCount(el) {
    var target = parseFloat(el.getAttribute('data-count'));
    if (isNaN(target)) return;
    var decimals = parseInt(el.getAttribute('data-decimals') || '0', 10);
    if (reduceMotion || target === 0) { el.textContent = target.toFixed(decimals); return; }
    var dur = 1300;
    var t0 = null;
    function step(ts) {
      if (t0 === null) t0 = ts;
      var p = Math.min(1, (ts - t0) / dur);
      var eased = 1 - Math.pow(1 - p, 3);
      el.textContent = (target * eased).toFixed(decimals);
      if (p < 1) requestAnimationFrame(step);
      else el.textContent = target.toFixed(decimals);
    }
    requestAnimationFrame(step);
  }
  var counters = Array.prototype.slice.call(document.querySelectorAll('[data-count]'));
  if ('IntersectionObserver' in window) {
    var countObs = new IntersectionObserver(function (entries) {
      entries.forEach(function (en) {
        if (en.isIntersecting) { animateCount(en.target); countObs.unobserve(en.target); }
      });
    }, { threshold: 0.5 });
    counters.forEach(function (el) { countObs.observe(el); });
  } else {
    counters.forEach(animateCount);
  }

  // ---------- chart animations ----------
  var chartCards = Array.prototype.slice.call(document.querySelectorAll('.chart-card'));
  if ('IntersectionObserver' in window) {
    var chartObs = new IntersectionObserver(function (entries) {
      entries.forEach(function (en) {
        if (en.isIntersecting) { en.target.classList.add('go'); chartObs.unobserve(en.target); }
      });
    }, { threshold: 0.25 });
    chartCards.forEach(function (el) { chartObs.observe(el); });
  } else {
    chartCards.forEach(function (el) { el.classList.add('go'); });
  }

  // ---------- full-score comment rotator ----------
  var qText = document.getElementById('qText');
  if (qText && !reduceMotion) {
    var qPool = ['作答很好，再接再厉！', '完成得很棒，继续保持！', '思路清晰，完成出色！',
                 '掌握扎实，继续加油！', '回答完整，做得不错！', '理解到位，值得肯定！',
                 '答得不错，再接再厉！', '完成度很高，继续保持！', '思路正确，继续保持！',
                 '基础扎实，做得不错！', '回答准确，继续加油！', '表现很好，继续加油！'];
    var qi = 0;
    var swap = function () {
      qText.style.opacity = '0';
      setTimeout(function () {
        qi = (qi + 1) % qPool.length;
        qText.textContent = qPool[qi];
        qText.style.opacity = '1';
      }, 280);
    };
    setInterval(swap, 3200);
  }

  // ---------- lightbox ----------
  var lb = document.getElementById('lightbox');
  var lbImg = document.getElementById('lightboxImg');
  var lbClose = document.getElementById('lightboxClose');
  function openLb(src, alt) {
    if (!lb || !lbImg) return;
    lbImg.src = src; lbImg.alt = alt || '表格预览';
    lb.classList.add('open');
    document.body.style.overflow = 'hidden';
  }
  function closeLb() {
    if (!lb) return;
    lb.classList.remove('open');
    document.body.style.overflow = '';
  }
  Array.prototype.forEach.call(document.querySelectorAll('.shot'), function (shot) {
    var img = shot.querySelector('img');
    if (!img) return;
    shot.addEventListener('click', function () { openLb(img.getAttribute('src'), img.getAttribute('alt')); });
  });
  if (lb) {
    lb.addEventListener('click', function (e) { if (e.target === lb) closeLb(); });
    if (lbClose) lbClose.addEventListener('click', closeLb);
    document.addEventListener('keydown', function (e) { if (e.key === 'Escape') closeLb(); });
  }

  // ---------- terminal tabs ----------
  var tabs = Array.prototype.slice.call(document.querySelectorAll('.term-tab'));
  tabs.forEach(function (tab) {
    tab.addEventListener('click', function () {
      tabs.forEach(function (t) { t.classList.remove('active'); t.setAttribute('aria-selected', 'false'); });
      tab.classList.add('active'); tab.setAttribute('aria-selected', 'true');
      Array.prototype.forEach.call(document.querySelectorAll('.tab-pane'), function (p) { p.classList.remove('active'); });
      var pane = document.getElementById(tab.getAttribute('data-tab'));
      if (pane) pane.classList.add('active');
    });
  });

  // ---------- copy button ----------
  var copyBtn = document.querySelector('[data-copy]');
  if (copyBtn) {
    copyBtn.addEventListener('click', function () {
      var pane = document.querySelector('.tab-pane.active pre');
      if (!pane) return;
      var text = pane.innerText;
      function done() {
        copyBtn.textContent = '已复制 ✓';
        setTimeout(function () { copyBtn.textContent = '复制'; }, 1600);
      }
      if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(text).then(done, function () { fallback(text, done); });
      } else { fallback(text, done); }
    });
  }
  function fallback(text, done) {
    var ta = document.createElement('textarea');
    ta.value = text; ta.style.position = 'fixed'; ta.style.opacity = '0';
    document.body.appendChild(ta); ta.select();
    try { document.execCommand('copy'); } catch (e) {}
    document.body.removeChild(ta); done();
  }
})();
