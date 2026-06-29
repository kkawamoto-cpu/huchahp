(function () {
  function getLang() {
    try { return localStorage.getItem('hucha_lang') === 'en' ? 'en' : 'ja'; }
    catch (e) { return 'ja'; }
  }
  function apply(root, lang) {
    if (!root || !root.querySelectorAll) return;
    var nodes = root.querySelectorAll('[data-lang]');
    for (var i = 0; i < nodes.length; i++) {
      var el = nodes[i];
      el.style.display = (el.getAttribute('data-lang') === lang) ? '' : 'none';
    }
  }
  function setLang(lang) {
    try { localStorage.setItem('hucha_lang', lang); } catch (e) {}
    try { document.documentElement.setAttribute('lang', lang); } catch (e) {}
    window.dispatchEvent(new CustomEvent('hucha-lang', { detail: lang }));
  }
  function bind(root) {
    var lang = getLang();
    apply(root, lang);
    var handler = function (e) { apply(root, (e && e.detail) ? e.detail : getLang()); };
    window.addEventListener('hucha-lang', handler);
    return function () { window.removeEventListener('hucha-lang', handler); };
  }
  window.HuchaI18n = { getLang: getLang, setLang: setLang, apply: apply, bind: bind };
})();
