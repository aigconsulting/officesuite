import { describe,it,expect,vi } from 'vitest';
import {readCell,replaceCell,validCellValue,validCellAddress,normalizeSingleCellReference} from '../../lib/host-cell';
function mock(){
 const api={canEdit:()=>true,asc_getCellEditMode:()=>false,asc_getActiveWorksheetIndex:()=>0,asc_getActiveWorksheetId:()=> 'sheet1',asc_getWorksheetName:()=> 'Budget',asc_getActiveRangeStr:()=> '$B$2',asc_getCellInfo:()=>({text:'=A1+23',asc_getSelectionType:()=>1,asc_getUserProtected:()=>false,asc_getLocked:()=>false,asc_getLockedTable:()=>false,asc_getLockedPivotTable:()=>false}),wbModel:{getActiveWs:()=>({selectionRange:{ranges:[{}] as unknown[]}})},asc_PasteData:vi.fn()};
 return {api,reference:1,cells:1,clipboard:1};
}
describe('host cell adapter',()=>{
 it('requires exact live cell, worksheet identity and old content',()=>{const a=mock(),before=readCell(a);expect(before.formula).toBe('=A1+23');replaceCell(a,before,'=B3*0.5');expect(a.api.asc_PasteData).toHaveBeenCalledWith(1,'=B3*0.5');for(const changed of [{sheet:'Altro'},{id:'sheet2'},{formula:'=50+50'},{text:'=50+50'}])expect(()=>replaceCell(a,{...before,...changed},'100')).toThrow();expect(a.api.asc_PasteData).toHaveBeenCalledTimes(1)});
 it('rejects range, multiple ranges and protected cell',()=>{const a=mock();a.api.asc_getActiveRangeStr=()=> 'B2:B3';expect(()=>readCell(a)).toThrow();const b=mock();b.api.wbModel.getActiveWs=()=>({selectionRange:{ranges:[{},{}]}});expect(()=>readCell(b)).toThrow();const c=mock();const info=c.api.asc_getCellInfo();c.api.asc_getCellInfo=()=>({...info,asc_getUserProtected:()=>true});expect(()=>readCell(c)).toThrow()});
 it('bounds local arithmetic and refuses external or executable formulas',()=>{for(const x of ['=SUM(A1:A5)','=B2*0.5','=-(A1+2)/3','-150','Ricavi'])expect(validCellValue(x)).toBe(true);for(const x of ['=WEBSERVICE("https://example.com")','=Sheet2!A1','=A1+','=A1 A2',' =1','@SUM(A1)','A\tB','=XFE1','=A1048577'])expect(validCellValue(x)).toBe(false);expect(validCellAddress('XFD1048576')).toBe(true)});
});

describe('single-cell A1 normalization',()=>{
 it('normalizes absolute, mixed, lowercase and degenerate local references',()=>{for(const value of ['B6','$B$6','B$6','$b6','B6:B6','$B$6:b6'])expect(normalizeSingleCellReference(value)).toBe('B6');expect(normalizeSingleCellReference('$XFD$1048576')).toBe('XFD1048576')});
 it('rejects ranges, unions, invalid bounds, sheet-qualified and malformed references',()=>{for(const value of ['B6:C6','B6,B7','B:B','6:6','Sheet1!B6','[book]Sheet1!B6','XFE1','A1048577','A0','B06','B6:','B6:B6:B6',' B6','B6\n','B$$6',null,42])expect(normalizeSingleCellReference(value)).toBeNull()});
});
