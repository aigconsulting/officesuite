import { hostSaveOrigin } from '../../host-save';
import { readSelection, requireHostSelectionApi } from '../../host-selection';
import { getDocmentObj } from '@ranuts/shared/store';

type Item = { on: (event:string, handler:()=>void)=>unknown };
type Menu = { addItem:(item:Item)=>void; removeItem:(item:Item)=>void; alignPosition:()=>void; hide:()=>void; items:Item[] };
type Controller = { showPopupMenu:(...args:unknown[])=>unknown; getView:()=>{currentMenu?:Menu;hdrMenu?:Menu;slideMenu?:Menu;viewModeMenuSlide?:Menu;animEffectMenu?:Menu;slideMasterMenu?:Menu} };
type Frame = { DE?: {getController:(name:string)=>Controller}; PE?: {getController:(name:string)=>Controller}; Common?: {UI?: {MenuItem?: new (options:{caption:string})=>Item}} };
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
 try{ctrl=(frame.DE||frame.PE)?.getController('DocumentHolder')}catch{return false}
 const Item=frame.Common?.UI?.MenuItem;
 if(!ctrl||typeof ctrl.showPopupMenu!=='function'||typeof ctrl.getView!=='function'||!Item)return false;
 if(patched.has(ctrl))return true;
 const original=ctrl.showPopupMenu;
 let previous:{menu:Menu;item:Item}|undefined;
 ctrl.showPopupMenu=function(this:Controller,...args:unknown[]){
  // Remove only our own item; never interfere with vendor entries.
  if(previous){try{if(previous.menu.items.includes(previous.item))previous.menu.removeItem(previous.item)}catch{/* preserve vendor menu */}previous=undefined}
  const result=original.apply(this,args);
  try{
   const origin=hostSaveOrigin();
   if(!origin)return result;
   const format=(getDocmentObj()?.fileName||'').split('.').pop()||'';
   const kind=format.toUpperCase();
   if(kind!=='DOCX'&&kind!=='PPTX')return result;
   if(kind==='DOCX'&&!frame.DE||kind==='PPTX'&&!frame.PE)return result;
   const view=this.getView(),menu=view.currentMenu;
   if(!menu||[view.hdrMenu,view.slideMenu,view.viewModeMenuSlide,view.animEffectMenu,view.slideMasterMenu].includes(menu)||menu!==args[0]||!Array.isArray(menu.items)||typeof menu.addItem!=='function'||typeof menu.removeItem!=='function'||typeof menu.alignPosition!=='function')return result;
   const captured=readSelection(requireHostSelectionApi(format));
   const item=new Item({caption:'Allega all’assistente AI'});
   item.on('click',()=>{
    try{
     if(hostSaveOrigin()!==origin||this.getView().currentMenu!==menu||!menu.items.includes(item))return;
     if((getDocmentObj()?.fileName||'').split('.').pop()?.toUpperCase()!==kind)return;
     if(readSelection(requireHostSelectionApi(kind))!==captured)return;
     // Local host attachment only; no provider request or document mutation.
     window.parent.postMessage({type:'document:selection-attach',payload:{text:captured}},origin);
    }catch{/* stale selection or unavailable editor */}
   });
   menu.addItem(item);previous={menu,item};menu.alignPosition();
  }catch{/* absent selection or unsupported native API: leave menu unchanged */}
  return result;
 };
 patched.add(ctrl);return true;
}
