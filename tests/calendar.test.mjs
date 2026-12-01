import {test} from 'node:test';
import assert from 'node:assert/strict';
import {g2j,j2g,dimensions} from '../scripts/calendar.mjs';
test('Nowruz and leap-year boundaries',()=>{
  assert.equal(g2j('2024-03-20'),'1403/01/01');
  assert.equal(g2j('2025-03-20'),'1403/12/30');
  assert.equal(g2j('2025-03-21'),'1404/01/01');
  assert.equal(g2j('2026-03-21'),'1405/01/01');
  assert.equal(j2g('۱۴۰۳/۱۲/۳۰'),'2025-03-20');
  assert.throws(()=>j2g('1404/12/30'));
});
test('reject bad and ambiguous dates',()=>{
  for (const s of ['2025-02-29','2024-04-31','1899-01-01','2101-01-01','03/04/05','2026-13-01','2026-1/02']) assert.throws(()=>g2j(s));
  for (const s of ['1405/07/31','1405/13/01','1300/01/00','9999/01/01']) assert.throws(()=>j2g(s));
});
test('round trips across full supported interval and month starts',()=>{
  for(let y=1900;y<=2100;y++) for(let m=1;m<=12;m++) {
    const d=`${y}-${String(m).padStart(2,'0')}-01`;
    assert.equal(j2g(g2j(d)),d);
  }
  assert.equal(j2g(g2j('2100-12-31')),'2100-12-31');
});
test('digits, quarters and date key',()=>{
  assert.equal(g2j('٢٠٢٦-١٢-٠١'),'1405/09/10');
  assert.deepEqual(dimensions('2026-12-01'),{gregorian:'2026-12-01',jalali:'1405/09/10',year:1405,month:9,day:10,quarter:3,key:14050910});
});
import {execFileSync} from 'node:child_process';
import {fileURLToPath} from 'node:url';
test('date dimension CSV spans Nowruz with bilingual month labels',()=>{
  const p=fileURLToPath(new URL('../scripts/date_dimension.mjs',import.meta.url));
  const output=execFileSync(process.execPath,[p,'2025-03-20','2025-03-21'],{encoding:'utf8'}).trim().split('\n');
  assert.equal(output.length,3);
  assert.equal(output[1],'2025-03-20,1403/12/30,1403,12,30,4,14031230,اسفند,Esfand');
  assert.equal(output[2],'2025-03-21,1404/01/01,1404,1,1,1,14040101,فروردین,Farvardin');
});
