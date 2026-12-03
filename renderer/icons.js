// Solarit-Iconset (24er Raster, Konturen in currentColor)
const P = {
  open: '<path d="M3 7.5A2.5 2.5 0 0 1 5.5 5H9l2 2h7.5A2.5 2.5 0 0 1 21 9.5v1"/><path d="M3.6 18.2 5.8 12a2 2 0 0 1 1.9-1.4H21l-2.6 7.6a2 2 0 0 1-1.9 1.3H5.4a2 2 0 0 1-1.8-1.3Z"/>',
  newDoc: '<path d="M6 3h8l5 5v11a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2Z"/><path d="M14 3v5h5M12 11v6M9 14h6"/>',
  save: '<path d="M5 3h11l4 4v12a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V5a2 2 0 0 1 1-2Z"/><path d="M8 3v5h7V3"/><circle cx="12" cy="15" r="2.5"/>',
  saveAs: '<path d="M12 21H6a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h10l4 4v4"/><path d="M8 3v5h7V3"/><path d="m15.5 21 1.2-3.7 3.5-3.5a1.6 1.6 0 0 1 2.3 2.3l-3.5 3.5Z"/>',
  undo: '<path d="M9 14 4 9l5-5"/><path d="M4 9h10.5a5.5 5.5 0 0 1 0 11H11"/>',
  redo: '<path d="m15 14 5-5-5-5"/><path d="M20 9H9.5a5.5 5.5 0 0 0 0 11H13"/>',
  bold: '<path d="M7 4h6a4 4 0 0 1 0 8H7zM7 12h7a4 4 0 0 1 0 8H7z" stroke-width="2.4"/>',
  italic: '<path d="M10 4h8M6 20h8M15 4 9 20" stroke-width="2.2"/>',
  underline: '<path d="M7 4v6a5 5 0 0 0 10 0V4M5 21h14" stroke-width="2.2"/>',
  strike: '<path d="M16 6.5C15 5 13.6 4 11.5 4 8.8 4 7 5.6 7 7.6c0 4.4 10 3.4 10 8.4 0 2.2-2 4-5 4-2.3 0-4-1-5-2.6M4 12h16" stroke-width="2"/>',
  color: '<path d="m6 18 6-14 6 14M8.5 12.5h7" stroke-width="2.2"/>',
  marker: '<path d="m9 11-5 5v3h6l5-5"/><path d="m22 6.5-8.5 8.5-5-5L17 1.5Z"/>',
  alignLeft: '<path d="M4 6h16M4 10h10M4 14h16M4 18h10"/>',
  alignCenter: '<path d="M4 6h16M7 10h10M4 14h16M7 18h10"/>',
  alignRight: '<path d="M4 6h16M10 10h10M4 14h16M10 18h10"/>',
  alignJustify: '<path d="M4 6h16M4 10h16M4 14h16M4 18h16"/>',
  zoomIn: '<circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5M11 8v6M8 11h6"/>',
  zoomOut: '<circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5M8 11h6"/>',
  search: '<circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/>',
  outline: '<path d="M4 5h16M7 10h13M7 15h13M10 20h10"/><circle cx="4" cy="10" r=".6"/><circle cx="4" cy="15" r=".6"/>',
  read: '<path d="M2 6.5C4.5 5 8 5 12 7c4-2 7.5-2 10-.5v12c-2.5-1.5-6-1.5-10 .5-4-2-7.5-2-10-.5Z"/><path d="M12 7v12.5"/>',
  more: '<circle cx="5" cy="12" r="1.6"/><circle cx="12" cy="12" r="1.6"/><circle cx="19" cy="12" r="1.6"/>',
  settings: '<path d="M12 2.5 14 5l3.2-.4.4 3.2L20 9.6l-1.2 3 1.2 3-2.4 1.8-.4 3.2L14 20.2 12 22.5l-2-2.3-3.2.4-.4-3.2L4 15.6l1.2-3L4 9.6l2.4-1.8.4-3.2L10 5Z"/><circle cx="12" cy="12" r="3.2"/>',
  close: '<path d="M6 6l12 12M18 6 6 18"/>',
  up: '<path d="m18 15-6-6-6 6"/>',
  down: '<path d="m6 9 6 6 6-6"/>',
  pdf: '<path d="M6 3h8l5 5v11a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2Z"/><path d="M14 3v5h5"/><path d="M8 13h1.5a1.5 1.5 0 0 1 0 3H8v-3Zm0 3v2M13 13v5h1a2 2 0 0 0 2-2v-1a2 2 0 0 0-2-2Z"/>',
  print: '<path d="M6 9V3h12v6"/><rect x="3" y="9" width="18" height="8" rx="2"/><path d="M6 14h12v7H6z"/>',
  text: '<path d="M5 6V4.5h14V6M12 4.5v15M9 19.5h6"/>',
  info: '<circle cx="12" cy="12" r="9"/><path d="M12 11v6M12 7.5v.5"/>',
  sun: '<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/>',
  moon: '<path d="M20 14.5A8.5 8.5 0 1 1 9.5 4a7 7 0 0 0 10.5 10.5Z"/>',
  sizeUp: '<path d="M4 18 9 6l5 12M6 14h6M18 6v8M14 10h8"/>',
  sizeDown: '<path d="M4 18 9 6l5 12M6 14h6M15 10h7"/>',
};

export function icon(name) {
  return `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">${P[name] || ''}</svg>`;
}

const MAP = { searchPrev: 'up', searchNext: 'down', searchClose: 'close', settingsClose: 'close', updateDismiss: 'close', theme: 'moon', clearSaveDir: 'close' };

export function hydrateIcons(root = document) {
  root.querySelectorAll('[data-cmd], [data-icon]').forEach((el) => {
    if (el.classList.contains('cta') || el.classList.contains('pill-btn') || el.classList.contains('zoom-label') || el.classList.contains('txt')) return;
    const key = el.dataset.icon || MAP[el.dataset.cmd] || el.dataset.cmd;
    if (P[key]) el.innerHTML = icon(key) + (el.dataset.badge ? '<i class="badge"></i>' : '');
  });
}
