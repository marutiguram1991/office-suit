// Exit animations for sheets, dialogs, snackbars and the loading box.
// The real element leaves the page at once, as callers expect (focus, ids and '.scrim' checks
// stay correct); a lifeless copy of it plays the way out and then goes too.
const reduced = () => matchMedia('(prefers-reduced-motion: reduce)').matches;
const MS = 240;

export function leave(el) {
  if (!el?.isConnected) return;
  if (reduced() || document.hidden || el.dataset.gone || el.querySelector('video, iframe') || getComputedStyle(el).opacity === '0') { el.remove(); return; }
  const inner = el.querySelector('.sheet, .dialog'), top = inner?.scrollTop || 0;
  const copy = el.cloneNode(true);
  // what cloneNode leaves behind: typed text, switches and drawings
  const from = el.querySelectorAll('input, textarea, select, canvas'), to = copy.querySelectorAll('input, textarea, select, canvas');
  from.forEach((a, i) => {
    const b = to[i];
    if (a.tagName === 'CANVAS') { if (a.width && a.height) b.getContext('2d')?.drawImage(a, 0, 0); return; }
    if (a.type !== 'file') b.value = a.value;
    if ('checked' in a) b.checked = a.checked;
  });
  copy.querySelectorAll('[id], [name]').forEach((n) => { n.removeAttribute('id'); n.removeAttribute('name'); });
  copy.classList.replace('scrim', 'scrim-out'); copy.classList.replace('toast', 'toast-out'); copy.classList.replace('loading', 'loading-out');
  copy.inert = true; copy.setAttribute('aria-hidden', 'true');
  const kb = el.classList.contains('typing-sheet');
  el.remove();
  document.body.appendChild(copy);
  const body = copy.querySelector('.sheet, .dialog');
  if (body) {
    body.scrollTop = top;
    const cs = getComputedStyle(body), at = cs.transform === 'none' ? 'translateY(0)' : cs.transform; // a dragged sheet leaves from where the finger let go
    const out = body.classList.contains('sheet') || kb ? 'translateY(100%)' : 'translateY(10px) scale(.95)';
    body.animate([{ transform: at, opacity: 1 }, { transform: out, opacity: out === 'translateY(100%)' ? 1 : 0 }], { duration: MS, easing: 'cubic-bezier(.3,0,.8,.15)', fill: 'forwards' });
  }
  const isToast = copy.classList.contains('toast-out');
  // a sheet slides off solid while only the dimming fades; everything else fades as a whole
  const slides = body && (body.classList.contains('sheet') || kb);
  copy.animate(isToast ? [{ opacity: 1, translate: '0 0' }, { opacity: 0, translate: '0 14px' }] : slides ? [{ backgroundColor: getComputedStyle(copy).backgroundColor }, { backgroundColor: 'transparent' }] : [{ opacity: 1 }, { opacity: 0 }], { duration: isToast ? 180 : MS, easing: 'ease-in', fill: 'forwards' });
  setTimeout(() => copy.remove(), MS + 20);
}
