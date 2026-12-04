/* KSP Web Apps — Shared Dark/Light Theme Toggle, Crisp SVG Country Flags & Mobile Drawer */
(function () {
  var THEME_KEY = 'ksp_theme_v1';

  var FLAG_SVGS = {
    th: '<svg class="ksp-flag" viewBox="0 0 24 16" width="18" height="12" aria-hidden="true"><rect width="24" height="16" rx="2" fill="#A51931"/><rect y="2.67" width="24" height="10.66" fill="#F4F5F8"/><rect y="5.33" width="24" height="5.34" fill="#2D2A4A"/></svg>',
    en: '<svg class="ksp-flag" viewBox="0 0 24 16" width="18" height="12" aria-hidden="true"><clipPath id="gbC"><rect width="24" height="16" rx="2"/></clipPath><g clip-path="url(#gbC)"><rect width="24" height="16" fill="#012169"/><path d="M0,0 L24,16 M24,0 L0,16" stroke="#fff" stroke-width="3"/><path d="M0,0 L24,16 M24,0 L0,16" stroke="#C8102E" stroke-width="1.5"/><path d="M12,0 V16 M0,8 H24" stroke="#fff" stroke-width="5"/><path d="M12,0 V16 M0,8 H24" stroke="#C8102E" stroke-width="3"/></g></svg>',
    vi: '<svg class="ksp-flag" viewBox="0 0 24 16" width="18" height="12" aria-hidden="true"><rect width="24" height="16" rx="2" fill="#DA251D"/><polygon points="12,3.2 13.3,7.1 17.4,7.1 14.1,9.5 15.3,13.4 12,11 8.7,13.4 9.9,9.5 6.6,7.1 10.7,7.1" fill="#FFFF00"/></svg>',
    zh: '<svg class="ksp-flag" viewBox="0 0 24 16" width="18" height="12" aria-hidden="true"><rect width="24" height="16" rx="2" fill="#DE2910"/><polygon points="5.2,2.2 6.0,4.7 8.6,4.7 6.5,6.2 7.3,8.7 5.2,7.2 3.1,8.7 3.9,6.2 1.8,4.7 4.4,4.7" fill="#FFDE00"/><circle cx="10.2" cy="2.6" r="0.8" fill="#FFDE00"/><circle cx="11.6" cy="4.4" r="0.8" fill="#FFDE00"/><circle cx="11.6" cy="6.8" r="0.8" fill="#FFDE00"/><circle cx="10.2" cy="8.5" r="0.8" fill="#FFDE00"/></svg>',
    vn: '<svg class="ksp-flag" viewBox="0 0 24 16" width="18" height="12" aria-hidden="true"><rect width="24" height="16" rx="2" fill="#DA251D"/><polygon points="12,3.2 13.3,7.1 17.4,7.1 14.1,9.5 15.3,13.4 12,11 8.7,13.4 9.9,9.5 6.6,7.1 10.7,7.1" fill="#FFFF00"/></svg>'
  };

  function getTheme() {
    try { return localStorage.getItem(THEME_KEY) === 'light' ? 'light' : 'dark'; }
    catch (e) { return 'dark'; }
  }

  function applyTheme(theme) {
    var t = theme === 'light' ? 'light' : 'dark';
    document.documentElement.setAttribute('data-theme', t);
    try { localStorage.setItem(THEME_KEY, t); } catch (e) {}
    document.querySelectorAll('.ksp-theme-btn').forEach(function (btn) {
      btn.textContent = t === 'light' ? '🌙 Dark' : '☀️ Light';
      btn.title = t === 'light' ? 'Switch to Dark Mode' : 'Switch to Light Mode';
    });
  }

  // Apply immediately before paint to prevent flash
  applyTheme(getTheme());

  function isMobile() {
    return window.innerWidth <= 900;
  }

  function upgradeCountryFlags() {
    var langLabels = { th: 'ไทย', en: 'EN', vi: 'VI', zh: '中文' };
    document.querySelectorAll('.lang-btn[data-lang]').forEach(function (btn) {
      var code = String(btn.dataset.lang || '').toLowerCase();
      if (FLAG_SVGS[code] && !btn.querySelector('.ksp-flag')) {
        btn.innerHTML = FLAG_SVGS[code] + '<span>' + (langLabels[code] || code.toUpperCase()) + '</span>';
      }
    });
    document.querySelectorAll('[data-company]').forEach(function (btn) {
      var code = String(btn.dataset.company || '').toLowerCase();
      if (FLAG_SVGS[code] && !btn.querySelector('.ksp-flag')) {
        var cleanText = btn.textContent.replace(/[\uD83C][\uDDE6-\uDDFF][\uD83C][\uDDE6-\uDDFF]/g, '').trim();
        btn.innerHTML = '<span style="display:inline-flex;align-items:center;justify-content:center;gap:6px;">' +
          FLAG_SVGS[code] + '<span>' + cleanText + '</span></span>';
      }
    });
  }

  function initThemeButton() {
    if (document.querySelector('.ksp-theme-btn')) return;
    var btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'ksp-theme-btn';
    btn.addEventListener('click', function () {
      applyTheme(getTheme() === 'light' ? 'dark' : 'light');
    });

    // Prefer top-right of .toolbar next to Refresh button, or #kspTopRightSlot on Portal
    var topSlot = document.getElementById('kspTopRightSlot');
    var toolbar = document.querySelector('.toolbar');
    var refreshBtn = document.getElementById('btnRefreshTop') || document.getElementById('btnRefreshDash');
    if (topSlot) {
      btn.style.padding = '6px 12px';
      topSlot.appendChild(btn);
    } else if (refreshBtn && refreshBtn.parentElement) {
      refreshBtn.parentElement.appendChild(btn);
    } else if (toolbar) {
      var rightBox = toolbar.querySelector('.toolbar-right');
      if (rightBox) {
        rightBox.appendChild(btn);
      } else {
        var wrap = document.createElement('div');
        wrap.style.cssText = 'display:flex;align-items:center;gap:6px;';
        wrap.appendChild(btn);
        toolbar.appendChild(wrap);
      }
    } else {
      // Portal / Admin page: top-right corner
      btn.style.position = 'fixed';
      btn.style.top = '12px';
      btn.style.right = '14px';
      btn.style.zIndex = '999';
      btn.style.padding = '6px 12px';
      document.body.appendChild(btn);
    }
    applyTheme(getTheme());
  }

  function initMobileDrawer() {
    var shell = document.querySelector('.app-shell');
    var toggleBtn = document.getElementById('btnToggleSidebar');
    if (!shell || !toggleBtn) return;

    var backdrop = document.createElement('div');
    backdrop.className = 'ksp-mobile-backdrop';
    document.body.appendChild(backdrop);

    function closeMobile() {
      shell.classList.remove('mobile-sb-open');
      backdrop.classList.remove('open');
    }

    function updateToggleIcon() {
      if (isMobile()) {
        toggleBtn.textContent = '☰';
      } else {
        closeMobile();
        toggleBtn.textContent = shell.classList.contains('sb-collapsed') ? '▶' : '◀';
      }
    }

    toggleBtn.addEventListener('click', function (e) {
      if (!isMobile()) return;
      e.preventDefault();
      e.stopImmediatePropagation();
      var open = shell.classList.toggle('mobile-sb-open');
      backdrop.classList.toggle('open', open);
    }, true);

    backdrop.addEventListener('click', closeMobile);
    document.addEventListener('keydown', function (e) {
      if (e.key === 'Escape') closeMobile();
    });
    window.addEventListener('resize', updateToggleIcon);
    updateToggleIcon();
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', function () {
      upgradeCountryFlags();
      initThemeButton();
      initMobileDrawer();
    });
  } else {
    upgradeCountryFlags();
    initThemeButton();
    initMobileDrawer();
  }

  window.KSPTheme = { get: getTheme, set: applyTheme, flags: FLAG_SVGS };
})();
