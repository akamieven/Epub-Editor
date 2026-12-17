'use strict';

const UI = (() => {
  const THEME_KEY = 'theme';
  const root = document.documentElement;
  const media = window.matchMedia('(prefers-color-scheme: dark)');

  function readStoredTheme() {
    try {
      const value = localStorage.getItem(THEME_KEY);
      return value === 'light' || value === 'dark' ? value : null;
    } catch {
      return null;
    }
  }

  function storeTheme(value) {
    try {
      localStorage.setItem(THEME_KEY, value);
    } catch {
      /* storage unavailable */
    }
  }

  function applyTheme(value) {
    root.dataset.theme = value;
  }

  applyTheme(readStoredTheme() || (media.matches ? 'dark' : 'light'));
  media.addEventListener('change', (e) => {
    if (!readStoredTheme()) applyTheme(e.matches ? 'dark' : 'light');
  });

  const ICONS = {
    book: '<path d="M4 19.5v-15A2.5 2.5 0 0 1 6.5 2H20v20H6.5a2.5 2.5 0 0 1 0-5H20"/>',
    sun: '<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.93 4.93l1.41 1.41M17.66 17.66l1.41 1.41M2 12h2M20 12h2M6.34 17.66l-1.41 1.41M19.07 4.93l-1.41 1.41"/>',
    moon: '<path d="M12 3a6 6 0 0 0 9 9 9 9 0 1 1-9-9Z"/>',
    upload:
      '<path d="M12 15V3"/><path d="m7 8 5-5 5 5"/><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>',
    image:
      '<rect width="18" height="18" x="3" y="3" rx="2"/><circle cx="9" cy="9" r="2"/><path d="m21 15-3.09-3.09a2 2 0 0 0-2.82 0L6 21"/>',
    type: '<path d="M4 7V4h16v3"/><path d="M9 20h6"/><path d="M12 4v16"/>',
    sparkles:
      '<path d="m12 3 1.9 5.1L19 10l-5.1 1.9L12 17l-1.9-5.1L5 10l5.1-1.9Z"/><path d="M19 3v4M17 5h4"/>',
    check: '<path d="M20 6 9 17l-5-5"/>',
    x: '<path d="M18 6 6 18M6 6l12 12"/>',
    alert: '<circle cx="12" cy="12" r="10"/><path d="M12 8v4M12 16h.01"/>',
  };

  const SVG_NS = 'http://www.w3.org/2000/svg';

  function injectSprite() {
    const symbols = Object.entries(ICONS)
      .map(([name, body]) => `<symbol id="i-${name}" viewBox="0 0 24 24">${body}</symbol>`)
      .join('');
    const sprite = document.createElementNS(SVG_NS, 'svg');
    sprite.setAttribute('aria-hidden', 'true');
    sprite.setAttribute('width', '0');
    sprite.setAttribute('height', '0');
    sprite.style.position = 'absolute';
    sprite.innerHTML = symbols;
    document.body.prepend(sprite);
  }

  function icon(name, className = '') {
    const svg = document.createElementNS(SVG_NS, 'svg');
    svg.setAttribute('class', `icon ${className}`.trim());
    svg.setAttribute('aria-hidden', 'true');
    const use = document.createElementNS(SVG_NS, 'use');
    use.setAttribute('href', `#i-${name}`);
    svg.appendChild(use);
    return svg;
  }

  function setupThemeToggle() {
    document.querySelectorAll('[data-theme-toggle]').forEach((btn) => {
      btn.setAttribute('aria-label', STR.common.themeLabel);
      btn.addEventListener('click', () => {
        const next = root.dataset.theme === 'dark' ? 'light' : 'dark';
        applyTheme(next);
        storeTheme(next);
      });
    });
  }

  let toastStack = null;

  function toast(message, type = 'info', duration = 3600) {
    if (!toastStack) {
      toastStack = document.createElement('div');
      toastStack.className = 'toast-stack';
      toastStack.setAttribute('role', 'status');
      toastStack.setAttribute('aria-live', 'polite');
      document.body.appendChild(toastStack);
    }
    const el = document.createElement('div');
    el.className = `toast glass is-${type}`;
    el.appendChild(icon(type === 'error' ? 'alert' : 'check'));
    const text = document.createElement('span');
    text.textContent = message;
    el.appendChild(text);
    toastStack.appendChild(el);
    requestAnimationFrame(() => el.classList.add('is-in'));
    const dismiss = () => {
      el.classList.remove('is-in');
      setTimeout(() => el.remove(), 300);
    };
    setTimeout(dismiss, type === 'error' ? Math.max(duration, 5200) : duration);
  }

  function setupDropzone(zone, input, onFiles) {
    const stop = (e) => {
      e.preventDefault();
      e.stopPropagation();
    };
    ['dragenter', 'dragover'].forEach((evt) =>
      zone.addEventListener(evt, (e) => {
        stop(e);
        zone.classList.add('is-over');
      })
    );
    ['dragleave', 'dragend'].forEach((evt) =>
      zone.addEventListener(evt, (e) => {
        stop(e);
        zone.classList.remove('is-over');
      })
    );
    zone.addEventListener('drop', (e) => {
      stop(e);
      zone.classList.remove('is-over');
      const files = e.dataTransfer && e.dataTransfer.files;
      if (!files || !files.length) return;
      try {
        const transfer = new DataTransfer();
        Array.from(files)
          .slice(0, input.multiple ? files.length : 1)
          .forEach((f) => transfer.items.add(f));
        input.files = transfer.files;
      } catch {
        /* DataTransfer constructor unsupported */
      }
      onFiles(Array.from(input.files.length ? input.files : files));
    });
    input.addEventListener('change', () => onFiles(Array.from(input.files)));
  }

  function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
  }

  function formatBytes(bytes) {
    if (bytes < 1024) return `${bytes} B`;
    const units = ['KB', 'MB', 'GB'];
    let value = bytes / 1024;
    let i = 0;
    while (value >= 1024 && i < units.length - 1) {
      value /= 1024;
      i += 1;
    }
    return `${value.toFixed(value < 10 ? 1 : 0)} ${units[i]}`;
  }

  document.addEventListener('DOMContentLoaded', () => {
    injectSprite();
    setupThemeToggle();
  });

  return { icon, toast, setupDropzone, downloadBlob, formatBytes };
})();
