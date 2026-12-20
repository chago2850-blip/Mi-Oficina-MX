// Calcula Datos — funciones del complemento incluido "Funciones para México" (0.24):
// NUMLETRAS (cantidad con letra), VALIDARRFC y VALIDARCURP. Si el complemento está desactivado,
// devuelven #¿NOMBRE? como cualquier función que no existe. GPL-3.0
import { HyperFormula, FunctionPlugin, FunctionArgumentType, CellError, ErrorType, EmptyValue } from 'hyperformula';
import { cantidadConLetra, validarRFC, validarCURP } from '../../shared/addins-lib.js';

let enabled = true;
export function setMxFunctions(on) { enabled = !!on; }
export const mxFunctionsOn = () => enabled;
const plain = (v) => (v === EmptyValue ? null : v && typeof v === 'object' && 'val' in v ? v.val : v);
const NAME = () => new CellError(ErrorType.NAME, 'Complemento desactivado');

class MxPlugin extends FunctionPlugin {
  arg(ast, i, state, d) { return ast.args[i] && ast.args[i].type !== 'EMPTY' ? plain(this.evaluateAst(ast.args[i], state)) : d; }
  numletras(ast, state) {
    if (!enabled) return NAME();
    const v = this.arg(ast, 0, state, 0); if (v instanceof CellError) return v;
    const n = typeof v === 'number' ? v : Number(String(v).replace(/[$,\s]/g, ''));
    if (!Number.isFinite(n)) return new CellError(ErrorType.VALUE);
    const mon = this.arg(ast, 1, state, 'PESOS'); const suf = this.arg(ast, 2, state, 'M.N.');
    return cantidadConLetra(n, mon == null ? 'PESOS' : String(mon), suf == null ? 'M.N.' : String(suf));
  }
  rfc(ast, state) { if (!enabled) return NAME(); const v = this.arg(ast, 0, state, ''); return v instanceof CellError ? v : validarRFC(v); }
  curp(ast, state) { if (!enabled) return NAME(); const v = this.arg(ast, 0, state, ''); return v instanceof CellError ? v : validarCURP(v); }
}
const P = (n, opt = 0) => [...Array.from({ length: n }, () => ({ argumentType: FunctionArgumentType.ANY })), ...Array.from({ length: opt }, () => ({ argumentType: FunctionArgumentType.ANY, optionalArg: true }))];
MxPlugin.implementedFunctions = {
  AMOUNTINWORDS: { method: 'numletras', doesNotNeedArgumentsToBeComputed: true, parameters: P(1, 2) },
  ISVALIDRFC: { method: 'rfc', doesNotNeedArgumentsToBeComputed: true, parameters: P(1) },
  ISVALIDCURP: { method: 'curp', doesNotNeedArgumentsToBeComputed: true, parameters: P(1) },
};
HyperFormula.registerFunctionPlugin(MxPlugin, { enGB: { AMOUNTINWORDS: 'AMOUNTINWORDS', ISVALIDRFC: 'ISVALIDRFC', ISVALIDCURP: 'ISVALIDCURP' } });
export const ES_NAMES5 = { AMOUNTINWORDS: 'NUMLETRAS', ISVALIDRFC: 'VALIDARRFC', ISVALIDCURP: 'VALIDARCURP' };
export const HELP5 = [
  ['Funciones para México', 'AMOUNTINWORDS', 'Escribe una cantidad con letra, como en cheques y facturas (complemento Funciones para México).', 'NUMLETRAS(número; [moneda]; [sufijo])'],
  ['Funciones para México', 'ISVALIDRFC', 'VERDADERO si el RFC tiene formato, fecha y dígito verificador correctos (complemento Funciones para México).', 'VALIDARRFC(texto)'],
  ['Funciones para México', 'ISVALIDCURP', 'VERDADERO si la CURP tiene formato y dígito verificador correctos (complemento Funciones para México).', 'VALIDARCURP(texto)'],
];
