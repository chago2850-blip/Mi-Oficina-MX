// API "MiOficina" para complementos instalados por el usuario. Mi Oficina MX la agrega sola a la
// página del complemento; habla con la app por postMessage (el complemento corre aislado). GPL-3.0
(() => {
  if (window.MiOficina) return;
  let seq = 0; const pending = new Map(); const listeners = {};
  addEventListener('message', (e) => {
    if (e.source !== parent) return;
    const m = e.data || {};
    if (m.__mo === 'res' && pending.has(m.id)) { const p = pending.get(m.id); pending.delete(m.id); if (m.error) p.reject(new Error(m.error)); else p.resolve(m.result); }
    else if (m.__mo === 'event') (listeners[m.type] || []).forEach((f) => { try { f(m.data); } catch (err) { console.error(err); } });
  });
  const call = (method, ...args) => new Promise((resolve, reject) => { const id = ++seq; pending.set(id, { resolve, reject }); parent.postMessage({ __mo: 'call', id, method, args }, '*'); });
  window.MiOficina = {
    info: () => call('info'),
    getSelection: () => call('getSelection'),
    getValues: (range) => call('getValues', range),
    setValues: (range, values) => call('setValues', range, values),
    getSelectedText: () => call('getSelectedText'),
    insertText: (text) => call('insertText', text),
    getDocumentText: () => call('getDocumentText'),
    notify: (msg) => call('notify', msg),
    on: (type, fn) => { (listeners[type] ||= []).push(fn); },
  };
})();
