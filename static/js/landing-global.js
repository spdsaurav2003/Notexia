(function () {
  function shouldBrand(el) {
    if (!el || !el.tagName) {
      return false;
    }
    var cls = (el.className || '').toLowerCase();
    var txt = (el.textContent || '').toLowerCase();
    if (/\bnx-brand\b/.test(cls)) {
      return true;
    }
    if (/\bbrand\b|\bnav-brand\b|global-shell-brand/.test(cls)) {
      return true;
    }
    if (txt.indexOf('notexia') !== -1) {
      return true;
    }
    return false;
  }

  function normalizeBrandElement(el) {
    if (!shouldBrand(el) || el.dataset.nxBrandNormalized === '1') {
      return;
    }

    el.classList.add('nx-brand');
    if (!el.getAttribute('aria-label')) {
      el.setAttribute('aria-label', 'Notexia home');
    }

    el.innerHTML =
      '<span class="nx-logo" aria-hidden="true">' +
      '<img src="/static/images/notexia-logo.svg" alt="">' +
      '</span>' +
      '<span class="nx-word">Notexia</span>';

    el.dataset.nxBrandNormalized = '1';
  }

  function normalizeBranding() {
    var selectors = [
      '.brand',
      '.nav-brand',
      '.global-shell-brand',
      'a[aria-label*="Notexia"]',
      'a[href="/"]'
    ];
    document.querySelectorAll(selectors.join(',')).forEach(normalizeBrandElement);
  }

  function applyMasterPageClasses() {
    var p = (window.location && window.location.pathname ? window.location.pathname : '').toLowerCase();
    var body = document.body;
    if (!body) {
      return;
    }

    if (p === '/dashboard' || p === '/tools') {
      body.classList.add('nx-master-page');
    }

    if (p === '/dashboard') {
      body.classList.add('nx-page-dashboard');
    } else if (p === '/tools') {
      body.classList.add('nx-page-tools');
    }
  }

  function createKpiCard(label, value, note) {
    var card = document.createElement('article');
    card.className = 'nx-kpi-card';

    var p1 = document.createElement('p');
    p1.className = 'nx-kpi-label';
    p1.textContent = label;

    var p2 = document.createElement('p');
    p2.className = 'nx-kpi-value';
    p2.textContent = value;

    var p3 = document.createElement('p');
    p3.className = 'nx-kpi-note';
    p3.textContent = note;

    card.appendChild(p1);
    card.appendChild(p2);
    card.appendChild(p3);
    return card;
  }

  function ensureMasterKpiStrip(path, container) {
    var existing = container.querySelector('.nx-kpi-strip');
    if (existing) {
      return existing;
    }

    if (path === '/dashboard') {
      var dashboardStats = container.querySelector('.stats-grid');
      if (dashboardStats) {
        dashboardStats.classList.add('nx-kpi-strip');
        return dashboardStats;
      }
    }

    var strip = document.createElement('section');
    strip.className = 'nx-kpi-strip';

    if (path === '/tools') {
      return null;
    } else {
      return null;
    }

    return strip;
  }

  function enforceMasterSectionOrder() {
    if (!document.body || !document.body.classList.contains('nx-master-page')) {
      return;
    }

    var path = (window.location && window.location.pathname ? window.location.pathname : '').toLowerCase();
    var container =
      document.querySelector('main.container') ||
      document.querySelector('.content-wrapper') ||
      document.querySelector('.container');

    if (!container) {
      return;
    }

    var header = container.querySelector('.page-header') || container.querySelector('.hero');
    var kpi = ensureMasterKpiStrip(path, container);
    var primary =
      container.querySelector('.layout') ||
      container.querySelector('.tools-grid') ||
      container.querySelector('.notes-grid');

    if (!header || !kpi || !primary) {
      return;
    }

    if (kpi.parentElement !== container) {
      container.insertBefore(kpi, primary);
    }

    container.insertBefore(header, container.firstChild);
    container.insertBefore(kpi, header.nextSibling);
    container.insertBefore(primary, kpi.nextSibling);
  }

  function classifyButton(el) {
    var token = ((el.className || '') + ' ' + (el.textContent || '')).toLowerCase();
    if (/delete|remove|danger|trash|discard/.test(token)) {
      return 'danger';
    }
    if (/primary|solid|purple|save|submit|generate|start|open|create|apply|send|export|download/.test(token)) {
      return 'primary';
    }
    return 'secondary';
  }

  function isCompactUtilityBar(container, actions) {
    if (!actions.length) {
      return false;
    }
    var tiny = 0;
    for (var i = 0; i < actions.length; i += 1) {
      var label = (actions[i].textContent || '').trim();
      if (label.length <= 3) {
        tiny += 1;
      }
    }
    var classBlob = (container.className || '').toLowerCase();
    return tiny >= Math.max(3, Math.floor(actions.length * 0.6)) || /popover|format|editor|toolbar-inline/.test(classBlob);
  }

  function normalizeActionContainer(container) {
    if (!container || container.dataset.lgNormalized === '1') {
      return;
    }
    if (container.closest('#global-shell-header')) {
      return;
    }

    var actions = Array.prototype.filter.call(container.children, function (node) {
      if (!node || !node.tagName) {
        return false;
      }
      var tag = node.tagName.toLowerCase();
      if (tag === 'a' || tag === 'button') {
        return true;
      }
      if (tag === 'input') {
        var type = (node.getAttribute('type') || '').toLowerCase();
        return type === 'submit' || type === 'button';
      }
      return false;
    });

    if (actions.length < 2) {
      return;
    }
    if (isCompactUtilityBar(container, actions)) {
      return;
    }

    container.classList.add('lg-action-bar');

    actions.forEach(function (btn) {
      btn.classList.add('lg-btn');
      var kind = classifyButton(btn);
      if (kind === 'primary') {
        btn.classList.add('lg-btn-primary');
      } else if (kind === 'danger') {
        btn.classList.add('lg-btn-danger');
      } else {
        btn.classList.add('lg-btn-secondary');
      }
    });

    if (container.dataset.noAutoorder !== '1') {
      actions.sort(function (a, b) {
        var rankMap = { primary: 0, secondary: 1, danger: 2 };
        var ra = rankMap[classifyButton(a)] || 1;
        var rb = rankMap[classifyButton(b)] || 1;
        return ra - rb;
      });
      actions.forEach(function (btn) {
        container.appendChild(btn);
      });
    }

    container.dataset.lgNormalized = '1';
  }

  function scanKnownContainers() {
    var selectors = [
      '.quick-actions', '.top-actions', '.hero-actions', '.action-buttons', '.actions',
      '.button-group', '.nav-links', '.toolbar-actions', '.form-actions', '.controls',
      '.action-row', '.actions-row', '.btn-row', '.nav-chips', '.cta-row'
    ];
    selectors.forEach(function (selector) {
      document.querySelectorAll(selector).forEach(normalizeActionContainer);
    });
  }

  function scanHeuristicContainers() {
    document.querySelectorAll('div, nav, section, header, form').forEach(function (container) {
      if (container.dataset.lgNormalized === '1') {
        return;
      }
      var nameBlob = (container.className || '').toLowerCase();
      if (!/(action|button|btn|quick|nav|control|tools|links)/.test(nameBlob)) {
        return;
      }
      normalizeActionContainer(container);
    });
  }

  function normalizePageButtons() {
    scanKnownContainers();
    scanHeuristicContainers();
  }

  function normalizePage() {
    applyMasterPageClasses();
    normalizeBranding();
    normalizePageButtons();
    enforceMasterSectionOrder();
  }

  function setupObserver() {
    var observer = new MutationObserver(function () {
      normalizeBranding();
      scanKnownContainers();
    });
    observer.observe(document.documentElement, { childList: true, subtree: true });
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', function () {
      normalizePage();
      setupObserver();
    });
  } else {
    normalizePage();
    setupObserver();
  }
})();
