import {test} from 'node:test';
import assert from 'node:assert/strict';
import {literalRecords, csvRows} from '../sheets/csv.mjs';
test('literal CSV preserves identifiers, quoted commas, newlines and formulas as text',()=>{
  assert.deepEqual(literalRecords('\uFEFFstop_id,stop_name\r\n0004,"a, ""b""\nc"\r\n05,=SUM(A1)\r\n'),
    [{stop_id:'0004',stop_name:'a, "b"\nc'},{stop_id:'05',stop_name:'=SUM(A1)'}]);
  assert.deepEqual(csvRows('""'),[['']]);
  for(const bad of ['a,a\n1,2','a\n1,2','a\n"a','a\nx"','a\n"x"bad','a\n\0','a'.repeat(500000)])
    assert.throws(()=>literalRecords(bad));
});
