/* ==========================================================================
   AL-RAHIM AGRI — RESPONSIVE BEHAVIOUR (v2, self-diagnosing)
   Sidebar hamburger toggle + table overflow cue.
   Load AFTER main.js. Works with or without a pre-existing toggle button.
   ========================================================================== */
(function () {
    'use strict';

    window.__responsiveJS = { loaded: true, version: '2.0' };
    console.log('[responsive.js] loaded, version 2.0');

    function init() {
        var sidebar = document.querySelector('.sidebar');
        if (!sidebar) {
            console.warn('[responsive.js] No .sidebar found — hamburger not wired.');
            return;
        }
        console.log('[responsive.js] .sidebar found:', sidebar);

        // Find or inject the toggle button
        var btn = sidebar.querySelector('.sidebar-toggle');
        if (!btn) {
            btn = document.createElement('button');
            btn.type = 'button';
            btn.className = 'sidebar-toggle';
            btn.setAttribute('aria-label', 'Toggle navigation menu');
            btn.setAttribute('aria-expanded', 'false');
            btn.innerHTML =
                '<svg viewBox="0 0 24 24" aria-hidden="true">' +
                '<line x1="3" y1="6" x2="21" y2="6"></line>' +
                '<line x1="3" y1="12" x2="21" y2="12"></line>' +
                '<line x1="3" y1="18" x2="21" y2="18"></line>' +
                '</svg>';
            sidebar.insertBefore(btn, sidebar.firstChild);
            console.log('[responsive.js] Injected .sidebar-toggle (HTML button was missing).');
        } else {
            console.log('[responsive.js] Found existing .sidebar-toggle in HTML.');
        }

        // Idempotent listener: replace any previous handler by cloning
        var fresh = btn.cloneNode(true);
        btn.parentNode.replaceChild(fresh, btn);
        btn = fresh;

        btn.addEventListener('click', function (e) {
            e.preventDefault();
            e.stopPropagation();
            var nowOpen = sidebar.classList.toggle('nav-open');
            btn.setAttribute('aria-expanded', nowOpen ? 'true' : 'false');
            console.log('[responsive.js] toggle click → nav-open =', nowOpen);
        });

        // Close on nav link tap
        sidebar.addEventListener('click', function (e) {
            var link = e.target.closest('.nav-links a');
            if (link && sidebar.classList.contains('nav-open')) {
                sidebar.classList.remove('nav-open');
                btn.setAttribute('aria-expanded', 'false');
            }
        });

        // Close on outside click
        document.addEventListener('click', function (e) {
            if (!sidebar.classList.contains('nav-open')) return;
            if (sidebar.contains(e.target)) return;
            sidebar.classList.remove('nav-open');
            btn.setAttribute('aria-expanded', 'false');
        });

        // Close on Escape
        document.addEventListener('keydown', function (e) {
            if (e.key === 'Escape' && sidebar.classList.contains('nav-open')) {
                sidebar.classList.remove('nav-open');
                btn.setAttribute('aria-expanded', 'false');
                btn.focus();
            }
        });

        // Close when going back to desktop
        try {
            var mq = window.matchMedia('(min-width: 901px)');
            var onMq = function (ev) {
                if (ev.matches && sidebar.classList.contains('nav-open')) {
                    sidebar.classList.remove('nav-open');
                    btn.setAttribute('aria-expanded', 'false');
                }
            };
            if (mq.addEventListener) mq.addEventListener('change', onMq);
            else if (mq.addListener) mq.addListener(onMq);
        } catch (err) { /* older browsers: skip */ }

        // Table overflow cue
        document.querySelectorAll('.table-responsive').forEach(function (wrap) {
            var check = function () {
                wrap.classList.toggle('has-overflow', wrap.scrollWidth > wrap.clientWidth + 1);
            };
            check();
            window.addEventListener('resize', check, { passive: true });
        });
    }

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', init);
    } else {
        init();
    }
})();