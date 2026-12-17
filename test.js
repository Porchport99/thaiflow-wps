const test = require('node:test');
const assert = require('node:assert/strict');
const {run} = require('./flow');
function paragraph(Text, Alignment = 0, OutlineLevel = 10) {
  return {OutlineLevel, Format:{Alignment}, Range:{Text, Tables:{Count:0}, ListFormat:{ListType:0}}};
}
function host(...items) {
  const Paragraphs = {Count:items.length,Item:i=>items[i-1]};
  return {Selection:{Paragraphs},ActiveDocument:{Paragraphs}};
}
const ignore = () => {};
test('only selected Thai paragraphs change, without replacing text', () => {
  const text = 'น้ำขึ้น  ให้รีบตัก WPS ๑๒๓';
  const a = paragraph(text), b = paragraph('English'), c = paragraph('ไทย');
  const h = host(a,b,paragraph(' '));
  h.ActiveDocument = host(c).ActiveDocument;
  run(h,'tfApply',ignore);
  assert.deepEqual(a,paragraph(text,9));
  assert.equal(b.Format.Alignment,0);
  assert.equal(c.Format.Alignment,0);
  run(h,'tfLeft',ignore);
  assert.deepEqual(a,paragraph(text));
});
test('preview counts double spaces without edits', () => {
  const a = paragraph('ภาษา  ไทย');
  let msg;
  run(host(a),'tfCheck',s=>msg=s);
  assert.match(msg,/ช่องว่างซ้ำใน 1/);
  assert.equal(a.Format.Alignment,0);
});
test('whole document skips headings, lists, tables and aligned titles', () => {
  const rows = [paragraph('หัว',0,1),paragraph('กลาง',1),paragraph('ขวา',2),
    paragraph('ตาราง'),paragraph('รายการ'),paragraph('เนื้อหา',3)];
  rows[3].Range.Tables.Count=1;
  rows[4].Range.ListFormat.ListType=2;
  const align=()=>rows.map(x=>x.Format.Alignment);
  run(host(...rows),'tfReport',ignore,()=>false);
  assert.deepEqual(align(),[0,1,2,0,0,3]);
  run(host(...rows),'tfReport',ignore,()=>true);
  assert.deepEqual(align(),[0,1,2,0,0,9]);
});
test('read only document', () => {
  const a=paragraph('ไทย'), h=host(a);
  h.ActiveDocument.ReadOnly=true;
  run(h,'tfApply',ignore);
  assert.equal(a.Format.Alignment,0);
});
test('unsupported format reported, undo closed and next paragraph processed', () => {
  const a=paragraph('ไทย'), b=paragraph('ไทย');
  Object.freeze(a.Format);
  const h=host(a,b);
  let ended=false, message;
  h.UndoRecord={StartCustomRecord(){},EndCustomRecord(){ended=true;}};
  run(h,'tfApply',s=>message=s);
  assert.match(message,/ผิดพลาด 1/);
  assert.equal(b.Format.Alignment,9);
  assert.ok(ended);
});
test('already distributed stays unchanged', () => {
  const a=paragraph('ไทย',9);
  let message;
  run(host(a),'tfApply',s=>message=s);
  assert.match(message,/ตรงตามรูปแบบแล้ว 1/);
});
