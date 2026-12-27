// Drawn graphics: file icons and the pictures on empty screens.
// Icons are <symbol>s in one hidden sprite, so a long file list only repeats a tiny <use>.
import { h } from './ui.js';

// kind: [light, base, dark] of the page gradient, then the white picture on it (40 × 46 page)
const FILES = {
  word: ['#6FA0FF', '#2F6BFF', '#1B49C9', '<path d="M10 22h20M10 28h20M10 34h13" stroke="#fff" stroke-width="3" stroke-linecap="round"/>'],
  excel: ['#43CE86', '#13A35A', '#0A7440', '<rect x="9.5" y="19.5" width="21" height="18" rx="3" fill="#fff"/><path d="M9.5 25.5h21M9.5 31.5h21M17 19.5v18" stroke="#13A35A" stroke-width="1.8"/>'],
  ppt: ['#FF9A62', '#F2662B', '#C74612', '<circle cx="20" cy="28" r="9.5" fill="#fff" opacity=".45"/><path d="M20 28V18.5A9.5 9.5 0 0 1 29.5 28z" fill="#fff"/><path d="M18 30V20.5A9.5 9.5 0 1 0 27.5 30z" fill="#fff" opacity=".9"/>'],
  pdf: ['#FF7B73', '#E5383B', '#B31D26', '<text x="20" y="33.5" text-anchor="middle" font-family="Inter Variable,system-ui,sans-serif" font-size="12.5" font-weight="800" letter-spacing="-.2" fill="#fff">PDF</text>'],
  image: ['#B596FF', '#8B5CF6', '#6432CF', '<rect x="8.5" y="19" width="23" height="18.5" rx="3.5" fill="#fff"/><circle cx="14.5" cy="25" r="2.3" fill="#8B5CF6"/><path d="M10.5 35l6.5-6.5 4 3.8 4-4.8 4.5 5.5v2a1 1 0 0 1-1 1h-17a1 1 0 0 1-1-1z" fill="#8B5CF6"/>'],
  unknown: ['#9AA5B4', '#6B7787', '#4B5563', '<circle cx="14" cy="29" r="2.4" fill="#fff"/><circle cx="20" cy="29" r="2.4" fill="#fff"/><circle cx="26" cy="29" r="2.4" fill="#fff"/>'],
};
const PAGE = 'M7 0h19.5L40 13.5V39a7 7 0 0 1-7 7H7a7 7 0 0 1-7-7V7a7 7 0 0 1 7-7z';

export function installSprite() {
  if (document.getElementById('om-sprite')) return;
  const defs = Object.entries(FILES).map(([k, [a, b, c]]) => `<linearGradient id="fg-${k}" x1="0" y1="0" x2=".7" y2="1"><stop offset="0" stop-color="${a}"/><stop offset=".55" stop-color="${b}"/><stop offset="1" stop-color="${c}"/></linearGradient>`).join('');
  const syms = Object.entries(FILES).map(([k, [, , c, art]]) => `<symbol id="fi-${k}" viewBox="0 0 40 46"><path d="${PAGE}" fill="url(#fg-${k})"/><path d="M7 .8h19.2" stroke="#fff" stroke-width="1.2" stroke-linecap="round" opacity=".45"/>
    <path d="M26.5 13.5 40 27V13.5z" fill="${c}" opacity=".35"/><path d="M26.5 0 40 13.5h-9.5a4 4 0 0 1-4-4z" fill="#fff" opacity=".72"/><g fill="none">${art}</g></symbol>`).join('');
  // width/height 0 instead of display:none: gradients in a hidden sprite would not paint
  document.body.prepend(h(`<svg id="om-sprite" aria-hidden="true" width="0" height="0" style="position:absolute"><defs>${defs}</defs>${syms}</svg>`));
}

/** File-type icon. size: '' | 'sm' | 'xs' */
export function fileIcon(kind, size = '') {
  const k = FILES[kind] ? kind : 'unknown';
  return `<div class="fticon ${k} ${size}"><svg viewBox="0 0 40 46" aria-hidden="true"><use href="#fi-${k}"/></svg></div>`;
}

const page = (k, x, y, r, s, cls) => `<g transform="translate(${x} ${y}) rotate(${r}) scale(${s})"><g class="${cls}"><use href="#fi-${k}" width="40" height="46"/></g></g>`;
const spark = (x, y, s = 1) => `<path class="art-spark" transform="translate(${x} ${y}) scale(${s})" d="M0-7C.8-1.8 1.8-.8 7 0 1.8.8.8 1.8 0 7-.8 1.8-1.8.8-7 0-1.8-.8-.8-1.8 0-7z"/>`;
const SCENES = {
  files: `${page('word', 42, 34, -13, 1.15, 'art-f1')}${page('pdf', 113, 25, 13, 1.15, 'art-f3')}${page('excel', 72, 16, 0, 1.4, 'art-f2')}
    <path class="art-front" d="M38 74h32l9 9h83a9 9 0 0 1 9 10l-4 25a11 11 0 0 1-11 9H46a11 11 0 0 1-11-9l-6-34a9 9 0 0 1 9-10z"/><path class="art-shine" d="M38 78h30l9 9h83"/>${spark(30, 30)}${spark(176, 44, .8)}`,
  star: `${page('word', 48, 50, -10, 1.3, 'art-f1')}${page('excel', 104, 42, 10, 1.3, 'art-f3')}
    <g class="art-f2"><path class="art-star" d="M100 22l13.3 27 29.7 4.3-21.5 21 5.1 29.7L100 90l-26.6 14 5.1-29.7-21.5-21L86.7 49z"/></g>${spark(38, 34)}${spark(166, 32, 1.1)}`,
  search: `${page('pdf', 50, 34, -10, 1.35, 'art-f1')}${page('word', 92, 26, 7, 1.35, 'art-f3')}
    <g class="art-f2"><path class="art-handle" d="M132 100l19 19"/><circle class="art-lens" cx="114" cy="82" r="26"/><path class="art-shine" d="M97 80a17 17 0 0 1 12-14"/></g>${spark(34, 32)}`,
  phone: `<rect class="art-body" x="66" y="12" width="68" height="118" rx="15"/><rect class="art-screen" x="72" y="19" width="56" height="104" rx="9"/><path class="art-line" d="M92 26h16"/>
    ${page('word', 79, 40, 0, .5, 'art-f1')}${page('excel', 79, 68, 0, .5, 'art-f2')}${page('pdf', 79, 96, 0, .5, 'art-f3')}<path class="art-line" d="M106 48h15M106 56h9M106 76h15M106 84h9M106 104h15M106 112h9"/>${spark(48, 44)}${spark(156, 74, 1.1)}`,
  cloud: `<g class="art-f2"><path class="art-front" d="M62 98a24 24 0 0 1-2-48 36 36 0 0 1 69-9 29 29 0 0 1 9 57z"/><path class="art-shine" d="M66 47a30 30 0 0 1 25-19"/></g>${page('excel', 78, 66, 0, 1.15, 'art-f1')}${spark(34, 34)}${spark(172, 40, .9)}`,
  lock: `${page('word', 44, 28, -12, 1.2, 'art-f1')}${page('pdf', 110, 20, 12, 1.2, 'art-f3')}<g class="art-f2"><path class="art-line" d="M82 72V56a18 18 0 0 1 36 0v16"/><rect class="art-front" x="64" y="70" width="72" height="54" rx="14"/><path class="art-shine" d="M74 80h34"/><path d="M100 92v12" stroke="#fff" stroke-width="7" stroke-linecap="round"/></g>${spark(34, 40)}${spark(168, 52, 1.1)}`,
  trash: `<g class="art-f2"><path class="art-line" d="M84 34v-6a6 6 0 0 1 6-6h20a6 6 0 0 1 6 6v6"/><rect class="art-front" x="58" y="34" width="84" height="13" rx="6.5"/></g><path class="art-front" d="M66 54h68l-6 66a10 10 0 0 1-10 9H82a10 10 0 0 1-10-9z"/><path class="art-shine" d="M88 68l2 46M112 68l-2 46"/>${spark(42, 52)}${spark(160, 66, 1.1)}`,
};
/** Picture for an empty screen: files | star | search | phone | cloud | lock | trash */
export const scene = (name) => `<svg class="art" viewBox="0 0 200 140" aria-hidden="true"><ellipse class="art-ground" cx="100" cy="130" rx="66" ry="7"/><circle class="art-halo" cx="100" cy="68" r="62"/>${SCENES[name] || SCENES.files}</svg>`;
/** Fanned pages for the Create banner on the Apps tab */
export const fan = () => `<svg class="art-fan" viewBox="0 0 96 64" aria-hidden="true">${page('word', 6, 18, -14, .82, 'art-f1')}${page('ppt', 56, 8, 14, .82, 'art-f3')}${page('excel', 29, 6, 0, .98, 'art-f2')}</svg>`;
