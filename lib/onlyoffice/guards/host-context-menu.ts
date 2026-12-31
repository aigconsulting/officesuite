import { hostSaveOrigin } from '../../host-save';
import { readSelection, requireHostSelectionApi } from '../../host-selection';
import { requireHostCellApi, normalizeSingleCellReference } from '../../host-cell';
import { getReadonlyMode } from '../readonly';
import { getDocmentObj } from '@ranuts/shared/store';

type Item = { on: (event:string, handler:()=>void)=>unknown };
type Menu = { addItem:(item:Item)=>void; removeItem:(item:Item)=>void; alignPosition:()=>void; hide:()=>void; items:Item[] };
type Controller = { showPopupMenu:(...args:unknown[])=>unknown; currentMenu?:Menu; documentHolder?:{copyPasteMenu?:Menu;fillMenu?:Menu}; getView:()=>{currentMenu?:Menu;hdrMenu?:Menu;slideMenu?:Menu;viewModeMenuSlide?:Menu;animEffectMenu?:Menu;slideMasterMenu?:Menu} };
type Frame = { DE?: {getController:(name:string)=>Controller}; PE?: {getController:(name:string)=>Controller}; SSE?: {getController:(name:string)=>Controller}; Asc?: {referenceType?:{A?:number};c_oAscSelectionType?:{RangeCells?:number}}; Common?: {UI?: {MenuItem?: new (options:{caption:string})=>Item}} };
type ExcelReadApi = {
 asc_getCellEditMode:()=>boolean;
 asc_getCellInfo:()=>{asc_getSelectionType:()=>number;asc_getUserProtected:()=>unknown; text?:unknown}|null;
 asc_getActiveRangeStr:(reference:number,active:boolean,forceA1:boolean)=>unknown;
 asc_getActiveWorksheetIndex:()=>number;
 asc_getActiveWorksheetId:()=>unknown;
 asc_getWorksheetName:(index:number)=>unknown;
 pluginMethod_GetSelectedContent:(options:{type:string})=>unknown;
};
// Diagnostic only. Do not infer the original formula from displayed text.
function probeExcelFormula(api:ExcelReadApi):void {
 try {
  const internal=api as unknown as {
   wbModel?:{getActiveWs?:()=>{selectionRange?:{ranges?:unknown[];activeCell?:{row:number;col:number}};_getCellNoEmpty?:(row:number,col:number,callback:(cell:unknown)=>void)=>void}};
   asc_getActiveCell?:()=>unknown;
  };
  const ws=internal.wbModel?.getActiveWs?.();
  const selection=ws?.selectionRange;
  const active=selection?.activeCell;
  if(!ws||!active||!Array.isArray(selection?.ranges)||selection.ranges.length!==1||!Number.isInteger(active.row)||!Number.isInteger(active.col)||typeof ws._getCellNoEmpty!=='function'){
   console.info('[OfficeSuite Excel formula] model unavailable or multiple ranges');return;
  }
  let reported=false;
  ws._getCellNoEmpty(active.row,active.col,cell=>{
   reported=true;
   const model=cell as {isFormula?:()=>unknown;getFormula?:()=>unknown;getFormulaParsed?:()=>unknown}|null;
   const isFormula=typeof model?.isFormula==='function'?model.isFormula():null;
   const raw=typeof model?.getFormula==='function'?model.getFormula():null;
   console.info('[OfficeSuite Excel formula]',{
    formulaFlag:typeof isFormula==='boolean'?isFormula:null,
    formulaReader:typeof model?.getFormula==='function',
    formulaRead:typeof raw==='string'&&raw.length>0,
    parsedReader:typeof model?.getFormulaParsed==='function'
   });
  });
  if(!reported)console.info('[OfficeSuite Excel formula] model callback unavailable');
 }catch{console.info('[OfficeSuite Excel formula] probe unavailable')}
}
function captureExcel(frame:Frame):string {
 const api=requireHostCellApi('XLSX') as unknown as ExcelReadApi;
 const reference=frame.Asc?.referenceType?.A, cells=frame.Asc?.c_oAscSelectionType?.RangeCells;
 if(typeof reference!=='number'||typeof cells!=='number'||api.asc_getCellEditMode()!==false)throw Error('Unsupported selection');
 const info=api.asc_getCellInfo();
 if(!info||info.asc_getSelectionType()!==cells||Boolean(info.asc_getUserProtected()))throw Error('Unsupported cell');
 const address=normalizeSingleCellReference(api.asc_getActiveRangeStr(reference,false,true));
 const active=normalizeSingleCellReference(api.asc_getActiveRangeStr(reference,true,true));
 if(!address||active!==address)throw Error('Select one cell');
 const index=api.asc_getActiveWorksheetIndex(),id=api.asc_getActiveWorksheetId();
 if(!Number.isInteger(index)||index<0||!(typeof id==='string'&&id||typeof id==='number'&&Number.isFinite(id)))throw Error('Invalid sheet');
 const sheet=api.asc_getWorksheetName(index);
 const value=typeof info.text==='string'?info.text:api.pluginMethod_GetSelectedContent({type:'text'});
 if(typeof sheet!=='string'||!sheet||typeof value!=='string'||!value.trim()||value.length>2000)throw Error('Unsupported cell content');
 return JSON.stringify({sheet,index,id,address,value});
}
/** `hostGantt=1` next to `hostSave=1`: the Word menu offers to insert one of the host's Gantt charts. */
export const hostGanttEnabled=():boolean=>Boolean(hostSaveOrigin())&&new URLSearchParams(window.location.search).get('hostGantt')==='1';
const patched=new WeakSet<Controller>();
// Native Word menu seam observed in public/web-apps/apps/documenteditor/main/app.js
// at 3cee3589: DE.getController("DocumentHolder"), showPopupMenu, Common.UI.MenuItem,
// Menu.addItem/removeItem/alignPosition. Presentation bundle at c3a2dcc5 exposes
// PE DocumentHolder with the same seam; thumbnail/master/animation menus excluded.
// These are internal, version-specific APIs.
export function installHostContextMenu(win:Window):boolean {
 if(!hostSaveOrigin()||new URLSearchParams(window.location.search).get('hostContextMenu')!=='1')return false;
 const frame=win as unknown as Frame;
 let ctrl:Controller|undefined;
 try{ctrl=(frame.DE||frame.PE||frame.SSE)?.getController('DocumentHolder')}catch{return false}
 const Item=frame.Common?.UI?.MenuItem;
 if(!ctrl||typeof ctrl.showPopupMenu!=='function'||(!frame.SSE&&typeof ctrl.getView!=='function')||!Item)return false;
 if(patched.has(ctrl))return true;
 const original=ctrl.showPopupMenu;
 let previous:{menu:Menu;items:Item[]}|undefined;
 const add=(menu:Menu,item:Item)=>{menu.addItem(item);if(previous)previous.items.push(item);else previous={menu,items:[item]};menu.alignPosition()};
 ctrl.showPopupMenu=function(this:Controller,...args:unknown[]){
  // Remove only our own item; never interfere with vendor entries.
  if(previous){for(const item of previous.items)try{if(previous.menu.items.includes(item))previous.menu.removeItem(item)}catch{/* preserve vendor menu */}previous=undefined}
  const result=original.apply(this,args);
  try{
   const origin=hostSaveOrigin();
   if(!origin)return result;
   const format=(getDocmentObj()?.fileName||'').split('.').pop()||'';
   const kind=format.toUpperCase();
   if(kind!=='DOCX'&&kind!=='PPTX'&&kind!=='XLSX')return result;
   if(kind==='DOCX'&&!frame.DE||kind==='PPTX'&&!frame.PE||kind==='XLSX'&&!frame.SSE)return result;
   const view=kind==='XLSX'?{}:this.getView(),menu=kind==='XLSX'?this.currentMenu:(view as ReturnType<Controller['getView']>).currentMenu;
   if(kind==='XLSX'&&(!this.documentHolder||menu===this.documentHolder.copyPasteMenu||menu===this.documentHolder.fillMenu)){console.info('[OfficeSuite Excel AI] excluded native menu');return result;}
   if(!menu||(kind!=='XLSX'&&[this.getView().hdrMenu,this.getView().slideMenu,this.getView().viewModeMenuSlide,this.getView().animEffectMenu,this.getView().slideMasterMenu].includes(menu))||menu!==args[0]||!Array.isArray(menu.items)||typeof menu.addItem!=='function'||typeof menu.removeItem!=='function'||typeof menu.alignPosition!=='function'){if(kind==='XLSX')console.info('[OfficeSuite Excel AI] menu contract unavailable');return result;}
   // The host shows its own list of charts and answers with document:picture-insert at this cursor.
   if(kind==='DOCX'&&hostGanttEnabled()&&menu===(view as {textMenu?:Menu}).textMenu&&!getReadonlyMode()){
    const gantt=new Item({caption:'Inserisci Gantt…'});
    gantt.on('click',()=>{if(hostSaveOrigin()===origin)window.parent.postMessage({type:'document:gantt-request'},origin)});
    add(menu,gantt);
   }
   const capture=()=>kind==='XLSX'?captureExcel(frame):readSelection(requireHostSelectionApi(format),format);
   let captured:string;
   try{captured=capture()}catch(error){if(kind==='XLSX')console.info('[OfficeSuite Excel AI] capture unavailable', error instanceof Error&&['Unsupported selection','Unsupported cell','Select one cell','Invalid sheet','Unsupported cell content'].includes(error.message)?error.message:'SDK unavailable');return result;}
   const item=new Item({caption:'Allega all’assistente AI'});
   item.on('click',()=>{
    try{
     if(hostSaveOrigin()!==origin||(kind==='XLSX'?this.currentMenu:this.getView().currentMenu)!==menu||!menu.items.includes(item))return;
     if((getDocmentObj()?.fileName||'').split('.').pop()?.toUpperCase()!==kind)return;
     if(capture()!==captured)return;
     if(kind==='XLSX'){try{probeExcelFormula(requireHostCellApi('XLSX') as unknown as ExcelReadApi)}catch{/* diagnostics must not block attachment */}}
     const cell=kind==='XLSX'?JSON.parse(captured):null;
     const text=cell?`Foglio: ${cell.sheet}\nCella: ${cell.address}\nContenuto selezionato: ${cell.value}`:captured;
     // Local host attachment only; no provider request or document mutation.
     window.parent.postMessage({type:'document:selection-attach',payload:{text}},origin);
    }catch{/* stale selection or unavailable editor */}
   });
   add(menu,item);
  }catch{if(frame.SSE)console.info('[OfficeSuite Excel AI] native menu integration unavailable');}
  return result;
 };
 patched.add(ctrl);
 if(frame.SSE)console.info('[OfficeSuite Excel AI] interceptor installed');
 return true;
}
