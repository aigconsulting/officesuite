import { getEditorApi } from './agent-plugin/editor-bridge';
import { isDocumentContentReady, getDocumentOpenError } from './onlyoffice/open-state';
import { getReadonlyMode } from './onlyoffice/readonly';

// Internal SDK methods vary across versions. Require explicit worksheet identity
// and address from the live editor; never guess them or navigate on behalf of AI.
type CellInfo = { asc_getText?: () => unknown; asc_getFormula?: () => unknown; asc_getName?: () => unknown };
type CellApi = {
  asc_getCellInfo?: () => CellInfo | null;
  asc_getActiveWorksheetIndex?: () => unknown;
  asc_getWorksheetName?: (index: number) => unknown;
  pluginMethod_PasteText?: (text: string) => unknown;
};
export function validCellAddress(x: unknown): x is string {
  if(typeof x!=='string'||! /^[A-Z]{1,3}[1-9][0-9]{0,6}$/.test(x))return false;
  const m=/^([A-Z]+)([0-9]+)$/.exec(x)!;
  let col=0;for(const c of m[1])col=col*26+c.charCodeAt(0)-64;
  return col<=16384&&Number(m[2])<=1048576;
}
export function readCell(api: CellApi) {
  if(typeof api.asc_getCellInfo!=='function'||typeof api.asc_getActiveWorksheetIndex!=='function'||typeof api.asc_getWorksheetName!=='function')throw Error('Cell identity API unavailable');
  const index=api.asc_getActiveWorksheetIndex();
  if(typeof index!=='number'||!Number.isInteger(index)||index<0)throw Error('Invalid worksheet');
  const sheet=api.asc_getWorksheetName(index),info=api.asc_getCellInfo();
  if(typeof sheet!=='string'||!sheet||sheet.length>31||!info||typeof info.asc_getName!=='function'||typeof info.asc_getText!=='function'||typeof info.asc_getFormula!=='function')throw Error('Cell identity or formula API unavailable');
  const cell=info.asc_getName(),text=info.asc_getText(),formula=info.asc_getFormula();
  if(!validCellAddress(cell)||typeof text!=='string'||text.length>2000||typeof formula!=='string'||formula.length>2000)throw Error('Select one supported cell');
  return {sheet,index,cell,text,formula};
}
// Narrow formula grammar: numeric literals, local A1 references, + - * /,
// parentheses, SUM/AVERAGE/MIN/MAX of one local range. No external references.
export function validCellValue(value: unknown): value is string {
 if(typeof value!=='string'||!value.trim()||value.length>500||/[\x00-\x1f\x7f]/.test(value))return false;
 if(value.startsWith('=')){
  const s=value.slice(1);const range=/^(SUM|AVERAGE|MIN|MAX)\(([A-Z]+[0-9]+):([A-Z]+[0-9]+)\)$/.exec(s);
  if(range)return validCellAddress(range[2])&&validCellAddress(range[3]);
  const tokens=s.match(/[A-Z]+[0-9]+|[0-9]+(?:\.[0-9]+)?|[()+*/-]/g);
  if(!tokens||tokens.join('')!==s||tokens.length>64)return false;
  let pos=0;
  function atom(depth:number):boolean{
   if(depth>12)return false;
   if(tokens![pos]==='-'){pos++;return atom(depth+1)}
   if(tokens![pos]==='('){pos++;if(!expr(depth+1)||tokens![pos]!==')')return false;pos++;return true}
   const t=tokens![pos++];return typeof t==='string'&&(/^[0-9]+(?:\.[0-9]+)?$/.test(t)||validCellAddress(t));
  }
  function expr(depth:number):boolean{if(!atom(depth))return false;while(['+','-','*','/'].includes(tokens![pos])){pos++;if(!atom(depth))return false}return true}
  return expr(0)&&pos===tokens.length;
 }
 // Prevent spreadsheet auto-interpretation of other formula prefixes.
 return !/^\s*[=+@-]/.test(value)||/^-?[0-9]+(?:\.[0-9]+)?$/.test(value);
}
export function replaceCell(api: CellApi,expected: unknown,value: unknown):void {
 if(!validCellValue(value)||typeof api.pluginMethod_PasteText!=='function')throw Error('Unsupported cell value or formula');
 const now=readCell(api);
 if(!expected||typeof expected!=='object'||Object.keys(expected).length!==5||!Object.entries(now).every(([k,v])=>Object.hasOwn(expected,k)&&(expected as Record<string,unknown>)[k]===v))throw Error('Cell or worksheet changed; capture again');
 api.pluginMethod_PasteText(value);
}
export function requireHostCellApi(format:string):CellApi{
 if(format.toUpperCase()!=='XLSX'||!isDocumentContentReady()||getDocumentOpenError()||getReadonlyMode())throw Error('Spreadsheet unavailable or readonly');
 const api=getEditorApi();if(!api)throw Error('Editor unavailable');
 return api as unknown as CellApi;
}


/** Accept only local A1 references, with optional absolute markers.
 * A degenerate range (B6:B6) is one cell; distinct endpoints are not.
 */
export function normalizeSingleCellReference(value: unknown): string | null {
 if(typeof value!=='string')return null;
 const parts=value.split(':');
 if(parts.length>2)return null;
 const normalized=parts.map(part=>{
  const match=/^\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})$/.exec(part);
  if(!match)return null;
  const address=match[1].toUpperCase()+match[2];
  return validCellAddress(address)?address:null;
 });
 return normalized[0]&&normalized.every(address=>address===normalized[0])?normalized[0]:null;
}
