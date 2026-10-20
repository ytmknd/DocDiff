import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import { writeFileSync } from 'node:fs';

const book = (rows2, extra) => {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(rows2);
  ws['D2'] = { t: 'n', v: 30, f: 'B2+C2' };
  ws['!ref'] = 'A1:D5';
  XLSX.utils.book_append_sheet(wb, ws, '売上');
  if (extra) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['x']]), extra);
  return wb;
};
const base = [['品名', '単価', '数量'], ['りんご', 10, 20], ['みかん', 5, 8], ['ぶどう', 30, 2]];
writeFileSync('test/a.xlsx', XLSX.write(book(base), { type: 'buffer', bookType: 'xlsx' }));
const next = [['品名', '単価', '数量'], ['りんご', 10, 25], ['もも', 40, 1], ['みかん', 5, 8], ['ぶどう', 30, 2]];
writeFileSync('test/b.xlsx', XLSX.write(book(next, '新規'), { type: 'buffer', bookType: 'xlsx' }));

const docx = async (paras, file) => {
  const z = new JSZip();
  z.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  z.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  z.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${paras.map((p) => `<w:p><w:r><w:t xml:space="preserve">${p}</w:t></w:r></w:p>`).join('')}</w:body></w:document>`);
  writeFileSync(file, await z.generateAsync({ type: 'nodebuffer' }));
};
await docx(['契約書', '第1条 甲は乙に対し、商品を引き渡す。', '第2条 代金は月末までに支払う。', '以上'], 'test/a.docx');
await docx(['契約書', '第1条 甲は乙に対し、商品を速やかに引き渡す。', '第2条 代金は翌月末までに支払う。', '第3条 本契約の有効期間は1年とする。', '以上'], 'test/b.docx');

const pdf = (lines, file) => {
  const content = 'BT /F1 14 Tf 72 720 Td 20 TL ' + lines.map((l) => `(${l}) Tj T*`).join(' ') + ' ET';
  const objs = ['<</Type/Catalog/Pages 2 0 R>>', '<</Type/Pages/Kids[3 0 R]/Count 1>>', '<</Type/Page/Parent 2 0 R/MediaBox[0 0 612 792]/Contents 4 0 R/Resources<</Font<</F1 5 0 R>>>>>>', `<</Length ${content.length}>>\nstream\n${content}\nendstream`, '<</Type/Font/Subtype/Type1/BaseFont/Helvetica>>'];
  let out = '%PDF-1.4\n'; const off = [];
  objs.forEach((o, i) => { off.push(out.length); out += `${i + 1} 0 obj\n${o}\nendobj\n`; });
  const x = out.length;
  out += `xref\n0 ${objs.length + 1}\n0000000000 65535 f \n` + off.map((o) => String(o).padStart(10, '0') + ' 00000 n \n').join('') + `trailer\n<</Size ${objs.length + 1}/Root 1 0 R>>\nstartxref\n${x}\n%%EOF`;
  writeFileSync(file, out, 'latin1');
};
pdf(['Report 2025', 'Total sales were 100 units.', 'Prepared by Sales Dept.'], 'test/a.pdf');
pdf(['Report 2025', 'Total sales were 120 units in Q3.', 'Prepared by Sales Dept.', 'Approved.'], 'test/b.pdf');
console.log('ok');
