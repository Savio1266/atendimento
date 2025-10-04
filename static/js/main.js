// static/js/main.js
// ============================================================================
// CEF 07 - Helpers globais e UX leves (Bootstrap 5)
// ============================================================================

(function () {
  'use strict';

  // ------------------------- Helpers globais -------------------------
  window.qs  = (sel, el = document) => el.querySelector(sel);
  window.qsa = (sel, el = document) => Array.from(el.querySelectorAll(sel));

  window.debounce = function (fn, wait = 250) {
    let t;
    return (...args) => {
      clearTimeout(t);
      t = setTimeout(() => fn.apply(this, args), wait);
    };
  };

  window.fetchJSON = async function (url, opts = {}) {
    const res = await fetch(url, opts);
    if (!res.ok) throw new Error(`HTTP ${res.status}: ${res.statusText}`);
    return res.json();
  };

  // --------------------- Validação Bootstrap ------------------------
  qsa('.needs-validation').forEach(form => {
    form.addEventListener('submit', function (e) {
      if (!form.checkValidity()) {
        e.preventDefault();
        e.stopPropagation();
      }
      form.classList.add('was-validated');
    }, false);
  });

  // --------------------- Tooltips & Popovers ------------------------
  if (window.bootstrap) {
    qsa('[data-bs-toggle="tooltip"]').forEach(el => new bootstrap.Tooltip(el));
    qsa('[data-bs-toggle="popover"]').forEach(el => new bootstrap.Popover(el));
  }

  // -------------------------- Back to Top ---------------------------
  // Adicione no HTML um botão: <button id="backToTop" class="btn btn-primary">↑</button>
  (function backToTop() {
    const btn = qs('#backToTop');
    if (!btn) return;
    const toggle = () => btn.style.display = (window.scrollY > 320 ? 'block' : 'none');
    toggle();
    window.addEventListener('scroll', debounce(toggle, 50));
    btn.addEventListener('click', () => window.scrollTo({ top: 0, behavior: 'smooth' }));
  })();

  // ----------------------- Auto-resize Textareas ---------------------
  // <textarea data-autosize></textarea>
  (function autosize() {
    qsa('textarea[data-autosize]').forEach(ta => {
      const resize = () => {
        ta.style.height = 'auto';
        ta.style.height = (ta.scrollHeight + 2) + 'px';
      };
      ['input', 'change'].forEach(ev => ta.addEventListener(ev, resize));
      resize();
    });
  })();

  // ------------------------- Máscara telefone -----------------------
  // <input data-mask="phone">
  (function maskPhone() {
    const apply = (val) => {
      // Mantém só dígitos
      val = (val || '').replace(/\D/g, '');
      // Formatos BR: (61) 99999-9999 ou (61) 9999-9999
      if (val.length > 11) val = val.slice(0, 11);
      if (val.length >= 11) {
        return val.replace(/^(\d{2})(\d{5})(\d{4})$/, '($1) $2-$3');
      } else if (val.length >= 10) {
        return val.replace(/^(\d{2})(\d{4})(\d{4})$/, '($1) $2-$3');
      } else if (val.length >= 6) {
        return val.replace(/^(\d{2})(\d{4,5})$/, '($1) $2');
      } else if (val.length >= 2) {
        return val.replace(/^(\d{2})/, '($1) ');
      }
      return val;
    };
    qsa('input[data-mask="phone"]').forEach(inp => {
      const handler = (e) => {
        const cur = e.target.selectionStart;
        e.target.value = apply(e.target.value);
        // Cursor simples: joga pro fim (suficiente para MVP)
        e.target.setSelectionRange(e.target.value.length, e.target.value.length);
      };
      inp.addEventListener('input', handler);
      // inicial
      inp.value = apply(inp.value);
    });
  })();

  // ----------------- Datas rápidas (min=agora / hoje) ---------------
  // <input type="datetime-local" data-min-now>
  // <input type="date" data-today>
  (function dateHelpers() {
    const pad = n => String(n).padStart(2, '0');
    const now = new Date();
    const y = now.getFullYear(), m = pad(now.getMonth() + 1), d = pad(now.getDate());
    const hh = pad(now.getHours()), mm = pad(now.getMinutes());
    const today = `${y}-${m}-${d}`;
    const nowLocal = `${y}-${m}-${d}T${hh}:${mm}`;

    qsa('input[type="datetime-local"][data-min-now]').forEach(i => {
      if (!i.min) i.min = nowLocal;
    });
    qsa('input[type="date"][data-today]').forEach(i => {
      if (!i.value) i.value = today;
    });
  })();

  // ------------------------- Métricas Dashboard ---------------------
  // No template dashboard.html, coloque um container com id="metricas-root"
  // e elementos com [data-metric="atendimentos_hoje"] etc.
  (function dashboardMetrics() {
    const root = qs('#metricas-root');
    if (!root) return;

    const drawTopList = (el, items = []) => {
      el.innerHTML = '';
      if (!items.length) { el.innerHTML = '<li class="list-group-item text-secondary small">—</li>'; return; }
      items.forEach(it => {
        const li = document.createElement('li');
        li.className = 'list-group-item d-flex justify-content-between align-items-center';
        li.innerHTML = `<span>${it.nome}</span><span class="badge rounded-pill text-bg-secondary">${it.total}</span>`;
        el.appendChild(li);
      });
    };

    const update = async () => {
      try {
        const data = await fetchJSON('/metricas');
        qsa('[data-metric]').forEach(el => {
          const key = el.getAttribute('data-metric');
          if (key in data) {
            if (Array.isArray(data[key])) {
              // listas (top_alunos/top_familias)
              drawTopList(el, data[key]);
            } else {
              el.textContent = data[key];
            }
          }
        });
      } catch (e) {
        console.error('Falha ao carregar métricas:', e);
      }
    };

    update();
    // Atualiza a cada 60s
    setInterval(update, 60000);
  })();

  // ----------------------- Confirmações rápidas ---------------------
  // Para botões/links perigosos, adicione data-confirm="Tem certeza?"
  (function confirms() {
    qsa('[data-confirm]').forEach(el => {
      el.addEventListener('click', (e) => {
        const msg = el.getAttribute('data-confirm') || 'Confirmar ação?';
        if (!confirm(msg)) {
          e.preventDefault();
          e.stopPropagation();
        }
      });
    });
  })();

  // --------------------- Scroll suave para âncoras -------------------
  (function smoothAnchors() {
    qsa('a[href^="#"]').forEach(a => {
      a.addEventListener('click', (e) => {
        const id = a.getAttribute('href');
        if (!id || id === '#') return;
        const target = qs(id);
        if (target) {
          e.preventDefault();
          target.scrollIntoView({ behavior: 'smooth', block: 'start' });
          history.pushState(null, '', id);
        }
      });
    });
  })();

  // ------------------ Feedback de "carregando" em botões ------------
  // Adicione data-loading="Salvando..." em <button type="submit">
  (function loadingButtons() {
    qsa('button[type="submit"][data-loading]').forEach(btn => {
      const txt = btn.innerHTML;
      btn.closest('form')?.addEventListener('submit', () => {
        btn.disabled = true;
        btn.innerHTML = `<span class="spinner-border spinner-border-sm me-2" role="status" aria-hidden="true"></span>${btn.getAttribute('data-loading')}`;
      });
      // segurança: reabilita após 6s (caso sem redirect)
      btn.addEventListener('click', () => setTimeout(() => {
        btn.disabled = false; btn.innerHTML = txt;
      }, 6000), { once: true });
    });
  })();

})();
