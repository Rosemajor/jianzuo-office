import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import XLSX from '@e965/xlsx';
import CFB from 'cfb';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const artifacts = path.join(root, 'test-artifacts');

function referenceToken(row, column) {
  return [0x24, row & 0xff, row >>> 8, column & 0xff, column >>> 8];
}

function multiplyTokens(left, right) {
  return [...referenceToken(left.row, left.column), ...referenceToken(right.row, right.column), 0x05];
}

function formulaRecord(row, column, styleIndex, cachedValue, tokens) {
  const payload = Buffer.alloc(22 + tokens.length);
  payload.writeUInt16LE(row, 0);
  payload.writeUInt16LE(column, 2);
  payload.writeUInt16LE(styleIndex, 4);
  payload.writeDoubleLE(cachedValue, 6);
  payload.writeUInt16LE(0x21, 14);
  payload.writeUInt32LE(0, 16);
  payload.writeUInt16LE(tokens.length, 20);
  Buffer.from(tokens).copy(payload, 22);
  const record = Buffer.alloc(4 + payload.length);
  record.writeUInt16LE(0x0006, 0);
  record.writeUInt16LE(payload.length, 2);
  payload.copy(record, 4);
  return record;
}

function findNumberRecord(data, row, column) {
  for (let offset = 0; offset + 18 <= data.length;) {
    const type = data.readUInt16LE(offset);
    const length = data.readUInt16LE(offset + 2);
    if (type === 0x0203 && length === 14 && data.readUInt16LE(offset + 4) === row && data.readUInt16LE(offset + 6) === column) {
      return { offset, styleIndex: data.readUInt16LE(offset + 8) };
    }
    offset += 4 + length;
  }
  throw new Error(`未找到 BIFF 数值记录：${row},${column}`);
}

function readBoundsheets(data) {
  const sheets = [];
  for (let offset = 0; offset + 4 <= data.length;) {
    const type = data.readUInt16LE(offset);
    const length = data.readUInt16LE(offset + 2);
    if (type === 0x0085 && length >= 8) sheets.push({ recordOffset: offset, sheetOffset: data.readUInt32LE(offset + 4) });
    offset += 4 + length;
  }
  return sheets.sort((left, right) => left.sheetOffset - right.sheetOffset);
}

function injectFormulas(buffer, formulas) {
  const container = CFB.read(buffer, { type: 'buffer' });
  const workbook = container.FileIndex.find((entry) => entry.name === 'Workbook');
  if (!workbook) throw new Error('BIFF 工作簿流不存在');
  let data = Buffer.from(workbook.content);
  const boundsheets = readBoundsheets(data);
  const replacements = formulas.map((formula) => {
    const target = findNumberRecord(data, formula.row, formula.column);
    return { ...target, record: formulaRecord(formula.row, formula.column, target.styleIndex, formula.cachedValue, formula.tokens) };
  }).sort((left, right) => right.offset - left.offset);
  let delta = 0;
  for (const replacement of replacements) {
    data = Buffer.concat([data.subarray(0, replacement.offset), replacement.record, data.subarray(replacement.offset + 18)]);
    delta += replacement.record.length - 18;
  }
  for (let index = 1; index < boundsheets.length; index += 1) {
    data.writeUInt32LE(boundsheets[index].sheetOffset + delta, boundsheets[index].recordOffset + 4);
  }
  workbook.content = data;
  workbook.size = data.length;
  return Buffer.from(CFB.write(container, { type: 'buffer' }));
}

function injectDateMode(buffer) {
  const container = CFB.read(buffer, { type: 'buffer' });
  const workbook = container.FileIndex.find((entry) => entry.name === 'Workbook');
  if (!workbook) throw new Error('BIFF 工作簿流不存在');
  const data = Buffer.from(workbook.content);
  const firstLength = data.readUInt16LE(2);
  const insertAt = 4 + firstLength;
  const record = Buffer.from([0x22, 0x00, 0x02, 0x00, 0x01, 0x00]);
  let updated = Buffer.concat([data.subarray(0, insertAt), record, data.subarray(insertAt)]);
  for (const sheet of readBoundsheets(data)) updated.writeUInt32LE(sheet.sheetOffset + record.length, sheet.recordOffset + record.length + 4);
  workbook.content = updated;
  workbook.size = updated.length;
  return Buffer.from(CFB.write(container, { type: 'buffer' }));
}

function baseWorkbook(date1904 = false) {
  const customers = XLSX.utils.aoa_to_sheet([
    ['项目', '数量', '单价', '金额', '备注', '链接', '状态', '日期', '时间', '错误'],
    ['苹果', 2, 12.5, 25, '新鲜, 当日', '示例链接', true, date1904 ? 43830 : new Date(2024, 0, 1), 0.5, 0x07],
    ['香蕉', 3, 8, 24, '含"引号"\n换行', '邮件链接', false, date1904 ? 43831 : new Date(2024, 0, 2), 0.75, 0x2a]
  ]);
  customers.H2.z = 'yyyy-mm-dd';
  customers.H3.z = 'yyyy-mm-dd';
  customers.I2.z = 'hh:mm';
  customers.I3.z = 'hh:mm';
  customers.J2 = { t: 'e', v: 0x07 };
  customers.J3 = { t: 'e', v: 0x2a };
  customers.F2.l = { Target: 'https://example.com/?a=1&b=2' };
  customers.F3.l = { Target: 'mailto:test@example.com' };
  customers.A5 = '合并备注';
  customers['!merges'] = [XLSX.utils.decode_range('A5:B5')];
  const summary = XLSX.utils.aoa_to_sheet([['指标', '值'], ['订单数', 2], ['总数量', 5], ['总收入', 49]]);
  return { SheetNames: ['客户表', '汇总'], Sheets: { 客户表: customers, 汇总: summary }, Workbook: { WBProps: { date1904 } } };
}

export async function createXlsFixtures(directory = artifacts) {
  await fs.mkdir(directory, { recursive: true });
  const normal = injectFormulas(XLSX.write(baseWorkbook(false), { bookType: 'biff8', type: 'buffer' }), [
    { row: 1, column: 3, cachedValue: 25, tokens: multiplyTokens({ row: 1, column: 1 }, { row: 1, column: 2 }) },
    { row: 2, column: 3, cachedValue: 24, tokens: multiplyTokens({ row: 2, column: 1 }, { row: 2, column: 2 }) }
  ]);
  const date1904 = injectDateMode(XLSX.write(baseWorkbook(true), { bookType: 'biff8', type: 'buffer' }));
  const oversizedRows = Array.from({ length: 205 }, (_, row) => Array.from({ length: 22 }, (_, column) => row === 0 && column === 0 ? '边界测试' : `${row + 1}-${column + 1}`));
  const oversized = XLSX.write({ SheetNames: ['超范围'], Sheets: { 超范围: XLSX.utils.aoa_to_sheet(oversizedRows) } }, { bookType: 'biff8', type: 'buffer' });
  const files = {
    normal: path.join(directory, 'xls-compat-fixture.xls'),
    date1904: path.join(directory, 'xls-date1904-fixture.xls'),
    oversized: path.join(directory, 'xls-oversized-fixture.xls')
  };
  await Promise.all([
    fs.writeFile(files.normal, normal),
    fs.writeFile(files.date1904, date1904),
    fs.writeFile(files.oversized, oversized)
  ]);
  const parsed = XLSX.read(normal, { type: 'buffer', cellFormula: true, cellDates: false, cellNF: true, cellStyles: true, sheetStubs: true });
  if (parsed.Sheets['客户表'].D2?.f !== '$B$2*$C$2' || parsed.Sheets['客户表'].D3?.f !== '$B$3*$C$3') throw new Error('BIFF 公式夹具验证失败');
  return { files, sheets: parsed.SheetNames, formulaD2: parsed.Sheets['客户表'].D2.f, formulaD3: parsed.Sheets['客户表'].D3.f };
}

if (process.argv[1] && pathToFileURL(path.resolve(process.argv[1])).href === import.meta.url) {
  console.log(JSON.stringify(await createXlsFixtures(), null, 2));
}
