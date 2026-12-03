const test = require('node:test');
const assert = require('node:assert/strict');
const Core = require('../src/core.js');

test('CSV reader respects quoted delimiters, escaped quotes, and newlines', () => {
  assert.deepEqual(Core.parseCSV('name,note\r\nAri,"hello,""world""\nagain"'), [
    ['name', 'note'], ['Ari', 'hello,"world"\nagain']
  ]);
  assert.deepEqual(Core.parseCSV('a\tb\n1\t2'), [['a', 'b'], ['1', '2']]);
});

test('Word paragraphs extract text and decode XML entities', () => {
  const xml = '<w:document><w:p><w:r><w:t>STILL &amp; quiet</w:t></w:r></w:p><w:p><w:r><w:t>Second line</w:t></w:r></w:p></w:document>';
  assert.equal(Core.extractWord(xml), 'STILL & quiet\n\nSecond line');
});

test('XLSX values preserve sparse columns and resolve shared strings', () => {
  const xml = '<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1"><v>42</v></c></row></sheetData></worksheet>';
  assert.deepEqual(Core.parseSpreadsheet(xml, ['Label']), [['Label', '', '42']]);
  assert.equal(Core.columnIndex('AA22'), 26);
});

test('PowerPoint picture coordinates and crop remain proportional', () => {
  const xml = '<p:sld><p:spTree><p:pic><p:blipFill><a:blip r:embed="rId1"/><a:srcRect l="10000" r="5000"/></p:blipFill><p:spPr><a:xfrm><a:off x="200" y="100"/><a:ext cx="400" cy="200"/></a:xfrm></p:spPr></p:pic></p:spTree></p:sld>';
  const slide = Core.parseSlide(xml, { rId1: '../media/image.png' }, 1000, 500, { 'ppt/media/image.png': 'data:image/png;base64,AA==' });
  assert.equal(slide.length, 1);
  assert.equal(slide[0].type, 'image');
  assert.equal(slide[0].x, 0.2);
  assert.equal(slide[0].width, 0.4);
  assert.equal(slide[0].crop.left, 0.1);
  assert.equal(slide[0].crop.right, 0.05);
  assert.equal(slide[0].src, 'data:image/png;base64,AA==');
});
