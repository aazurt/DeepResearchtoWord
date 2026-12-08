/**
 * DeepResearchtoWord Toast Notification Utility
 * Glassmorphic toast system with light/dark mode and top-layer popover support.
 */

const TOAST_STYLES = `
  .drw-toast-container {
    position: fixed;
    top: 24px;
    left: 50%;
    transform: translateX(-50%);
    z-index: 2147483647;
    display: flex;
    flex-direction: column;
    align-items: center;
    gap: 10px;
    pointer-events: none;
    max-width: 90vw;
  }
  .drw-toast-container[popover] {
    inset: auto;
    top: 24px;
    left: 50%;
    margin: 0;
    padding: 0;
    border: 0;
    background: transparent;
    overflow: visible;
  }
  .drw-toast-container[popover]:not(:popover-open) { display: none; }
  .drw-toast {
    pointer-events: auto;
    display: flex;
    align-items: center;
    padding: 11px 16px;
    background: rgba(255, 255, 255, 0.92);
    backdrop-filter: blur(12px);
    -webkit-backdrop-filter: blur(12px);
    border: 1px solid rgba(26, 115, 232, 0.18);
    border-radius: 12px;
    box-shadow: 0 8px 28px rgba(0, 0, 0, 0.14);
    color: #1f2937;
    font-family: "Google Sans", "Microsoft YaHei", system-ui, -apple-system, sans-serif;
    min-width: 260px;
    max-width: 420px;
    font-size: 14px;
    line-height: 1.45;
    font-weight: 500;
    opacity: 0;
    transform: translateY(-16px) scale(0.96);
    animation: drw-toast-in 0.28s cubic-bezier(0.16, 1, 0.3, 1) forwards;
  }
  @media (prefers-color-scheme: dark) {
    .drw-toast {
      background: rgba(30, 31, 34, 0.92);
      border-color: rgba(255, 255, 255, 0.14);
      color: #f3f4f6;
    }
  }
  body.dark-theme .drw-toast,
  html.dark .drw-toast {
    background: rgba(30, 31, 34, 0.92);
    border-color: rgba(255, 255, 255, 0.14);
    color: #f3f4f6;
  }
  @keyframes drw-toast-in {
    to { opacity: 1; transform: translateY(0) scale(1); }
  }
  @keyframes drw-toast-out {
    to { opacity: 0; transform: translateY(-10px) scale(0.96); }
  }
  .drw-toast.exiting {
    animation: drw-toast-out 0.22s ease forwards;
  }
  .drw-toast__icon {
    display: flex;
    align-items: center;
    justify-content: center;
    width: 22px;
    height: 22px;
    margin-right: 10px;
    flex-shrink: 0;
  }
  .drw-toast__content { flex: 1; }
  .drw-toast__close {
    display: flex;
    align-items: center;
    justify-content: center;
    width: 20px;
    height: 20px;
    margin-left: 10px;
    cursor: pointer;
    opacity: 0.5;
    transition: opacity 0.15s;
    flex-shrink: 0;
  }
  .drw-toast__close:hover { opacity: 1; }
  .drw-toast--success .drw-toast__icon { color: #10b981; }
  .drw-toast--error .drw-toast__icon { color: #ef4444; }
  .drw-toast--info .drw-toast__icon { color: #1a73e8; }
  .drw-toast--loading .drw-toast__icon { color: #1a73e8; }
  @keyframes drw-spin { to { transform: rotate(360deg); } }
  .drw-spinner { animation: drw-spin 0.9s linear infinite; }
`;

const ICONS = {
  success: `<svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"/><polyline points="22 4 12 14.01 9 11.01"/></svg>`,
  error: `<svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"/><line x1="15" y1="9" x2="9" y2="15"/><line x1="9" y1="9" x2="15" y2="15"/></svg>`,
  info: `<svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"/><line x1="12" y1="16" x2="12" y2="12"/><line x1="12" y1="8" x2="12.01" y2="8"/></svg>`,
  loading: `<svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" class="drw-spinner"><path d="M21 12a9 9 0 1 1-6.219-8.56"/></svg>`,
  close: `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>`,
};

const activeToasts = new Map();
let toastCounter = 0;

function ensureToastStyles() {
  if (!document.getElementById('drw-toast-styles')) {
    const style = document.createElement('style');
    style.id = 'drw-toast-styles';
    style.textContent = TOAST_STYLES;
    document.head.appendChild(style);
  }
}

function getToastContainer() {
  let container = document.querySelector('.drw-toast-container');
  if (!container) {
    container = document.createElement('div');
    container.className = 'drw-toast-container';
    if (typeof container.showPopover === 'function') {
      container.setAttribute('popover', 'manual');
    }
  }
  const host = [...document.querySelectorAll('dialog:modal')].at(-1) || document.body;
  if (container.parentElement !== host) host.appendChild(container);
  if (container.hasAttribute('popover') && !container.matches(':popover-open')) {
    try {
      container.showPopover();
    } catch {
      // ignore if popover cannot open
    }
  }
  return container;
}

export function showToast(message, type = 'success', duration = 3000) {
  ensureToastStyles();
  const container = getToastContainer();
  const id = ++toastCounter;

  const toast = document.createElement('div');
  toast.className = `drw-toast drw-toast--${type}`;
  toast.setAttribute('role', 'alert');

  const iconDiv = document.createElement('div');
  iconDiv.className = 'drw-toast__icon';
  iconDiv.innerHTML = ICONS[type] || ICONS.info;

  const contentDiv = document.createElement('div');
  contentDiv.className = 'drw-toast__content';
  contentDiv.textContent = String(message || '');

  const closeDiv = document.createElement('div');
  closeDiv.className = 'drw-toast__close';
  closeDiv.innerHTML = ICONS.close;
  closeDiv.onclick = (e) => {
    e.stopPropagation();
    dismissToast(id);
  };

  toast.append(iconDiv, contentDiv, closeDiv);
  container.appendChild(toast);

  let timeoutId = null;
  if (duration > 0 && type !== 'loading') {
    timeoutId = setTimeout(() => dismissToast(id), duration);
  }

  activeToasts.set(id, { element: toast, timeoutId });
  return id;
}

export function dismissToast(id) {
  const entry = activeToasts.get(id);
  if (!entry) return;
  if (entry.timeoutId) clearTimeout(entry.timeoutId);
  activeToasts.delete(id);

  const { element } = entry;
  element.classList.add('exiting');
  const cleanup = () => {
    element.remove();
    const container = document.querySelector('.drw-toast-container');
    if (container && container.children.length === 0) {
      container.remove();
    }
  };
  element.addEventListener('animationend', cleanup, { once: true });
  setTimeout(cleanup, 350);
}
