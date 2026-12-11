import { getEditorContext } from './agent-plugin/editor-bridge';
import { isDocumentContentReady, getDocumentOpenError } from './onlyoffice/open-state';
import { getReadonlyMode } from './onlyoffice/readonly';

// Internal SDK methods vary across versions. Require explicit worksheet identity
// and address from the live editor; never guess them or navigate on behalf of AI.
type CellInfo = { text?: unknown; asc_getSelectionType?:()=>unknown; asc_getUserProtected?:()=>unknown; asc_getLocked?:()=>unknown; asc_getLockedTable?:()=>unknown; asc_getLockedPivotTable?:()=>unknown };
type CellApi = {
 asc_getCellInfo?:()=>CellInfo|null;
 asc_getCellEditMode?:()=>unknown;
 asc_getActiveRangeStr?:(reference:number,active:boolean,forceA1:boolean)=>unknown;
 asc_getActiveWorksheetIndex?:()=>unknown;
 asc_getActiveWorksheetId?:()=>unknown;
 asc_getWorksheetName?:(index:number)=>unknown;
 wbModel?:{getActiveWs?:()=>{selectionRange?:{ranges?:unknown[]}}};
 canEdit?:()=>unknown;
 asc_PasteData?:(format:number,value:string)=>unknown;
};
type LiveCellApi = {api:CellApi;reference:number;cells:number;clipboard:number};
export function validCellAddress(x: unknown): x is string {
  if(typeof x!=='string'||! /^[A-Z]{1,3}[1-9][0-9]{0,6}$/.test(x))return false;
  const m=/^([A-Z]+)([0-9]+)$/.exec(x)!;
  let col=0;for(const c of m[1])col=col*26+c.charCodeAt(0)-64;
  return col<=16384&&Number(m[2])<=1048576;
}
export function readCell(ctx:LiveCellApi) {
 const {api,reference,cells}=ctx;
 if(api.canEdit?.()!==true||api.asc_getCellEditMode?.()!==false||api.wbModel?.getActiveWs?.()?.selectionRange?.ranges?.length!==1)throw Error('Select one editable cell');
 const info=api.asc_getCellInfo?.();
 if(!info||info.asc_getSelectionType?.()!==cells||typeof info.asc_getUserProtected!=='function'||info.asc_getUserProtected()||typeof info.asc_getLocked!=='function'||info.asc_getLocked()||info.asc_getLockedTable?.()||info.asc_getLockedPivotTable?.())throw Error('Unsupported or protected cell');
 const cell=normalizeSingleCellReference(api.asc_getActiveRangeStr?.(reference,false,true));
 const active=normalizeSingleCellReference(api.asc_getActiveRangeStr?.(reference,true,true));
 const index=api.asc_getActiveWorksheetIndex?.(),id=api.asc_getActiveWorksheetId?.();
 if(!cell||cell!==active||typeof index!=='number'||!Number.isInteger(index)||index<0||!(typeof id==='string'&&id||typeof id==='number'&&Number.isFinite(id)))throw Error('Invalid cell identity');
 const sheet=api.asc_getWorksheetName?.(index),raw=info.text;
 if(typeof sheet!=='string'||!sheet||sheet.length>31||typeof raw!=='string'||raw.length>2000)throw Error('Cell content unavailable');
 return {sheet,index,id,cell,text:raw,formula:raw.startsWith('=')?raw:''};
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
export function replaceCell(ctx:LiveCellApi,expected:unknown,value:unknown):void {
 if(!validCellValue(value)||typeof ctx.api.asc_PasteData!=='function')throw Error('Unsupported cell value or formula');
 const now=readCell(ctx);
 if(!expected||typeof expected!=='object'||Array.isArray(expected)||Object.keys(expected).length!==6||!Object.entries(now).every(([k,v])=>Object.hasOwn(expected,k)&&(expected as Record<string,unknown>)[k]===v))throw Error('Cell or worksheet changed; capture again');
 // Native clipboard path; dispatch only, not a confirmed save.
 ctx.api.asc_PasteData(ctx.clipboard,value);
}
export function requireHostCellApi(format:string):CellApi{
 if(format.toUpperCase()!=='XLSX'||!isDocumentContentReady()||getDocumentOpenError()||getReadonlyMode())throw Error('Spreadsheet unavailable or readonly');
 const ctx=getEditorContext();if(!ctx)throw Error('Editor unavailable');
 return ctx.api as unknown as CellApi;
}
export function requireLiveCellApi(format:string):LiveCellApi{
 const api=requireHostCellApi(format),ctx=getEditorContext();
 if(!ctx||ctx.api!==api)throw Error('Editor changed');
 const asc=ctx.Asc as {referenceType?:{A?:number};c_oAscSelectionType?:{RangeCells?:number}};
 const reference=asc.referenceType?.A,cells=asc.c_oAscSelectionType?.RangeCells;
 // Text clipboard constant is resolved from the actual editor frame.
 const frame=Array.from(document.querySelectorAll('iframe')).find(f=>{try{const w=f.contentWindow as unknown as {Asc?:unknown};return w?.Asc===ctx.Asc}catch{return false}});
 const clipboard=(frame?.contentWindow as unknown as {AscCommon?:{c_oAscClipboardDataFormat?:{Text?:number}}}|null)?.AscCommon?.c_oAscClipboardDataFormat?.Text;
 if(typeof reference!=='number'||typeof cells!=='number'||typeof clipboard!=='number')throw Error('Cell SDK unavailable');
 return {api,reference,cells,clipboard};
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
