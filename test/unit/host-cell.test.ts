import { describe,it,expect,vi } from 'vitest';
import {readCell,replaceCell,validCellValue,validCellAddress,normalizeSingleCellReference} from '../../lib/host-cell';
function mock(){return {asc_getActiveWorksheetIndex:()=>0,asc_getWorksheetName:()=> 'Budget',asc_getCellInfo:()=>({asc_getName:()=> 'B2',asc_getText:()=> '100',asc_getFormula:()=> ''}),pluginMethod_PasteText:vi.fn()}}
describe('host cell adapter',()=>{
 it('requires exact live cell, worksheet and old formula',()=>{const a=mock(),before=readCell(a);replaceCell(a,before,'=B3*0.5');expect(a.pluginMethod_PasteText).toHaveBeenCalledWith('=B3*0.5');expect(()=>replaceCell(a,{...before,sheet:'Altro'},'100')).toThrow();expect(()=>replaceCell(a,{...before,formula:'=50+50'},'100')).toThrow();expect(a.pluginMethod_PasteText).toHaveBeenCalledTimes(1)});
 it('rejects unavailable identity and range selection',()=>{expect(()=>readCell({})).toThrow();const a=mock();a.asc_getCellInfo=()=>({asc_getName:()=> 'B2:B3',asc_getText:()=> '100',asc_getFormula:()=> ''});expect(()=>readCell(a)).toThrow()});
 it('bounds local arithmetic and refuses external or executable formulas',()=>{for(const x of ['=SUM(A1:A5)','=B2*0.5','=-(A1+2)/3','-150','Ricavi'])expect(validCellValue(x)).toBe(true);for(const x of ['=WEBSERVICE("https://example.com")','=Sheet2!A1','=A1+','=A1 A2',' =1','@SUM(A1)','A\tB','=XFE1','=A1048577'])expect(validCellValue(x)).toBe(false);expect(validCellAddress('XFD1048576')).toBe(true)});
});

describe('single-cell A1 normalization',()=>{
 it('normalizes absolute, mixed, lowercase and degenerate local references',()=>{for(const value of ['B6','$B$6','B$6','$b6','B6:B6','$B$6:b6'])expect(normalizeSingleCellReference(value)).toBe('B6');expect(normalizeSingleCellReference('$XFD$1048576')).toBe('XFD1048576')});
 it('rejects ranges, unions, invalid bounds, sheet-qualified and malformed references',()=>{for(const value of ['B6:C6','B6,B7','B:B','6:6','Sheet1!B6','[book]Sheet1!B6','XFE1','A1048577','A0','B06','B6:','B6:B6:B6',' B6','B6\n','B$$6',null,42])expect(normalizeSingleCellReference(value)).toBeNull()});
});
