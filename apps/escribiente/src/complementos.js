// Escribiente — complementos (0.24): API para los complementos instalados (texto seleccionado,
// insertar texto, texto del documento). Los incluidos están en shared/complementos-texto.js. GPL-3.0
import * as AD from '../../shared/complementos.js';
import '../../shared/complementos-texto.js';

let C = null; // { editor, shell, insertText, saveSelection, restoreSelection }
let selTimer = 0;
export async function init(ctx) {
  C = ctx;
  await AD.initAddins({
    app: 'escribiente', name: 'Escribiente',
    api: {
      info: () => ({ doc: C.shell.doc.name }),
      getSelection: () => ({ text: selectedText() }),
      getSelectedText: () => selectedText(),
      insertText: (text) => { C.insertText(String(text ?? '')); return true; },
      getDocumentText: () => C.editor.innerText,
    },
  });
  document.addEventListener('selectionchange', () => {
    if (!AD.paneOpen() || !C.editor.contains(document.getSelection()?.anchorNode)) return;
    clearTimeout(selTimer); selTimer = setTimeout(() => AD.emit('selectionChanged', { text: selectedText() }), 150);
  });
}
function selectedText() {
  const s = document.getSelection();
  if (s.rangeCount && C.editor.contains(s.anchorNode)) return s.toString();
  C.restoreSelection(); return document.getSelection().toString();
}
export { AD };
