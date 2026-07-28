/* ===== Hucha — site behavior (light header, i18n, reveal, contact form) ===== */
(function () {
  'use strict';

  function initHeader(root) {
    var header = root.querySelector('[data-site-header]');

    // Active nav link
    var active = document.body.getAttribute('data-active') || '';
    if (active && active !== 'contact') {
      var link = root.querySelector('[data-nav="' + active + '"]');
      if (link) link.classList.add('is-active');
    }

    // Language buttons (desktop + mobile)
    var btns = root.querySelectorAll('[data-lang-btn]');
    function paintBtns() {
      var cur = window.HuchaI18n ? window.HuchaI18n.getLang() : 'ja';
      btns.forEach(function (b) {
        b.classList.toggle('is-on', b.getAttribute('data-lang-btn') === cur);
      });
    }
    btns.forEach(function (b) {
      b.addEventListener('click', function () {
        if (window.HuchaI18n) window.HuchaI18n.setLang(b.getAttribute('data-lang-btn'));
      });
    });
    window.addEventListener('hucha-lang', paintBtns);
    paintBtns();

    // Mobile burger menu
    var burger = root.querySelector('[data-burger]');
    var menu = root.querySelector('[data-mobile-menu]');
    var lines = burger ? burger.querySelectorAll('span') : [];
    var open = false;
    function setBurger(o) {
      if (lines.length === 3) {
        lines[0].style.transform = o ? 'translateY(7px) rotate(45deg)' : 'none';
        lines[1].style.opacity = o ? '0' : '1';
        lines[2].style.transform = o ? 'translateY(-7px) rotate(-45deg)' : 'none';
      }
    }
    function setOpen(o) {
      open = o;
      if (menu) menu.classList.toggle('is-open', o);
      try { document.body.style.overflow = o ? 'hidden' : ''; } catch (e) {}
      setBurger(o);
    }
    if (burger) burger.addEventListener('click', function () { setOpen(!open); });
    if (menu) menu.querySelectorAll('[data-mlink]').forEach(function (a) {
      a.addEventListener('click', function () { setOpen(false); });
    });

    // Scroll: add shadow
    function onScroll() {
      if (!header) return;
      header.classList.toggle('is-scrolled', window.scrollY > 8);
    }
    window.addEventListener('scroll', onScroll, { passive: true });
    onScroll();
  }

  function initReveal(root) {
    var els = root.querySelectorAll('.reveal, [data-reveal]');
    if (!els.length) return;
    if (!('IntersectionObserver' in window)) {
      els.forEach(function (el) { el.classList.add('is-in'); });
      return;
    }
    var io = new IntersectionObserver(function (entries) {
      entries.forEach(function (e) {
        if (e.isIntersecting) { e.target.classList.add('is-in'); io.unobserve(e.target); }
      });
    }, { threshold: 0.12 });
    els.forEach(function (el) { el.classList.add('reveal'); io.observe(el); });
  }

  function initContactForm(root) {
    var form = root.querySelector('[data-contact-form]');
    if (!form) return;
    form.addEventListener('submit', function (e) {
      e.preventDefault();
      var f = e.currentTarget || e.target;
      if (f.checkValidity && !f.checkValidity()) { if (f.reportValidity) f.reportValidity(); return; }
      function get(n) { return (f.elements && f.elements[n]) ? String(f.elements[n].value || '').trim() : ''; }
      var name = get('name'), company = get('company'), email = get('email'),
          phone = get('phone'), type = get('type'), message = get('message');
      var subject = '【お問い合わせ】' + name + '様' + (type ? ' / ' + type : '');
      var body = [
        'お名前: ' + name,
        '会社名: ' + company,
        'メールアドレス: ' + email,
        '電話番号: ' + phone,
        'ご相談の種類: ' + type,
        '',
        '【お問い合わせ内容】',
        message,
        '',
        '------',
        '※ 株式会社Hucha 公式サイトのお問い合わせフォームより送信',
      ].join('\n');
      var url = 'mailto:info@hucha.co.jp?subject=' + encodeURIComponent(subject) + '&body=' + encodeURIComponent(body);
      window.location.href = url;
    });
  }

  function init() {
    var root = document;
    if (window.HuchaI18n) window.HuchaI18n.bind(root);
    initHeader(root);
    initReveal(root);
    initContactForm(root);
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
