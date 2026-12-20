// Motor SQLite (sql.js, WebAssembly) que Calcula Datos carga solo cuando hace falta, para leer
// bases de datos .sqlite / .db en "Obtener datos". El .wasm va incrustado en el archivo. GPL-3.0
import initSqlJs from 'sql.js/dist/sql-wasm-browser.js';
import wasmBinary from 'sql.js/dist/sql-wasm-browser.wasm';

let ready = null;
window.__miOficinaSqlite = () => (ready ||= initSqlJs({ wasmBinary }));
