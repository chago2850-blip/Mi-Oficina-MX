// Impresiona — complementos (0.24): API para los complementos instalados (texto seleccionado,
// insertar texto en el cuadro que se edita o en uno nuevo, texto de la presentación). GPL-3.0
import * as AD from '../../shared/complementos.js';
import '../../shared/complementos-texto.js';

let C = null; // { shell, isEditing, addTextBox, slides, esc }
let range = null;
export async function init(ctx) {
  C = ctx;
  document.addEventListener('selectionchange', () => {
    const s = document.getSelection(); const n = s?.anchorNode; const el = n?.nodeType === 3 ? n.parentElement : n;
    if (s?.rangeCount && el?.closest?.('[contenteditable="true"]') && el.closest('[data-id]')) range = s.getRangeAt(0).cloneRange();
  });
  await AD.initAddins({
    app: 'impresiona', name: 'Impresiona',
    api: {
      info: () => ({ doc: C.shell.doc.name, slides: C.slides().length }),
      getSelection: () => ({ text: selected() }),
      getSelectedText: () => selected(),
      insertText: (text) => {
        text = String(text ?? '');
        if (C.isEditing() && range && document.contains(range.startContainer)) {
          const host = (range.startContainer.nodeType === 3 ? range.startContainer.parentElement : range.startContainer).closest('[contenteditable="true"]');
          host?.focus(); const s = document.getSelection(); s.removeAllRanges(); s.addRange(range);
          document.execCommand('insertText', false, text); range = s.rangeCount ? s.getRangeAt(0).cloneRange() : null;
        } else C.addTextBox(C.esc(text).replace(/\n/g, '<br>'));
        C.shell.markDirty(); return true;
      },
      getDocumentText: () => C.slides().map((sl, i) => `${i + 1}. ${(sl.objects || []).map((o) => { const d = document.createElement('div'); d.innerHTML = o.html || ''; return d.textContent.trim(); }).filter(Boolean).join('\n')}`).join('\n\n'),
    },
  });
}
function selected() {
  const s = document.getSelection(); const t = s?.toString(); if (t) return t;
  return range && document.contains(range.startContainer) ? range.toString() : '';
}
export { AD };
