// node:fs para el corrector en Android: el diccionario se lee de los assets; el del usuario, del almacenamiento local
export function readFileSync(p) {
  if (p === 'user:dict') return localStorage.getItem('of-dict') || '';
  const x = new XMLHttpRequest(); x.open('GET', p, false); x.send();
  if (x.status !== 200) throw new Error(`No se pudo leer ${p}`);
  return x.responseText;
}
export function appendFileSync(p, s) { if (p === 'user:dict') localStorage.setItem('of-dict', (localStorage.getItem('of-dict') || '') + s); }
export default { readFileSync, appendFileSync };
