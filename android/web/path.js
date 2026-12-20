// node:path para el corrector en Android
export function join(...a) { const last = a[a.length - 1]; return last === 'diccionario-usuario.txt' ? 'user:dict' : `/android/dict/${last}`; }
export default { join };
